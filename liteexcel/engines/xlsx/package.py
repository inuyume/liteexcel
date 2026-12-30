# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import posixpath
import struct
import tempfile
import zipfile
import zlib
from contextlib import contextmanager

from ...compat import as_text, PY2
from ...errors import LiteExcelError, check
from .xmlio import events, CT, PKG, REL, R

if PY2:
    from urllib import unquote as _unquote
else:
    from urllib.parse import unquote as _unquote

TYPES = '[Content_Types].xml'
PREFIX = 'application/vnd.openxmlformats-officedocument.'
CONTENT = dict(officeDocument=PREFIX + 'spreadsheetml.sheet.main+xml',
               worksheet=PREFIX + 'spreadsheetml.worksheet+xml',
               styles=PREFIX + 'spreadsheetml.styles+xml',
               sharedStrings=PREFIX + 'spreadsheetml.sharedStrings+xml',
               theme=PREFIX + 'theme+xml', drawing=PREFIX + 'drawing+xml',
               calcChain=PREFIX + 'spreadsheetml.calcChain+xml')
RELS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml'
ZIP_ERRORS = (zipfile.BadZipfile, zlib.error, EOFError, struct.error, RuntimeError, NotImplementedError)


@contextmanager
def parsing(part=None):
    try:
        yield
    except LiteExcelError as exc:
        exc.format = 'xlsx'
        exc.part = exc.part or part
        raise
    except ZIP_ERRORS + (KeyError, TypeError, ValueError, OverflowError, IndexError, AttributeError):
        raise LiteExcelError('E_CORRUPT', '工作簿部件、索引或数据无效。', format='xlsx', part=part)


def rels_name(owner):
    return posixpath.join(posixpath.dirname(owner), '_rels', posixpath.basename(owner) + '.rels')


def _decoded(name):
    if '%' not in name:
        return name
    return as_text(_unquote(name.encode('utf-8') if PY2 else name))


def _check_path(name):
    check(name and not any(ch in name for ch in ('\\', '\x00', ':', '?', '#')) and
          all(p not in ('', '.', '..') for p in name.split('/')), 'E_CORRUPT', '非法 ZIP 部件路径。')


def resolve(owner, target):
    name = _decoded(target)
    parts = [] if name.startswith('/') else owner.split('/')[:-1]
    for item in name.split('/'):
        if item == '..':
            check(parts, 'E_CORRUPT', '内部关系越出包根目录。', part=owner)
            parts.pop()
        elif item not in ('.', ''):
            parts.append(item)
    path = '/'.join(parts)
    _check_path(path)
    return path


class Package(object):
    """Private seekable snapshot and validated, part-local relationship graph."""
    def __init__(self, source, limits):
        self.limits = limits
        self.file = tempfile.TemporaryFile('w+b')
        self.zip = None
        self.parts, self.types, self.relations = {}, {}, {}
        self.sheets, self.drawings, self.pictures = {}, {}, {}
        self.images = {}
        self.protected = set()
        self.rebuild_risks = set()
        self.checked = set()
        self.strings = None
        self.style_count = 0
        try:
            with source.open() as raw:
                while True:
                    block = raw.read(65536)
                    if not block:
                        break
                    self.file.write(block)
            source.check_version()
            source.close()
            self.file.seek(0)
            with parsing():
                self._index()
        except BaseException:
            self.close()
            raise

    def close(self):
        if self.zip is not None:
            self.zip.close()
        if self.strings is not None:
            self.strings.close()
        self.file.close()

    def _index(self):
        check(self.file.read(4) in (b'PK\x03\x04', b'PK\x05\x06'), 'E_FORMAT', 'XLSX 需要 ZIP 容器。')
        self.zip = zipfile.ZipFile(self.file, 'r')
        infos = self.zip.infolist()
        check(len(infos) <= self.limits.max_parts, 'E_LIMIT', 'ZIP 部件过多。')
        seen, total = set(), 0
        for info in infos:
            name = as_text(info.filename)
            check(info.orig_filename == info.filename, 'E_CORRUPT', 'ZIP 路径含非法字符。')
            check(not name.endswith('/') or info.file_size == 0, 'E_CORRUPT', 'ZIP 目录不能包含数据。')
            path = _decoded(name[:-1] if name.endswith('/') else name)
            _check_path(path)
            check(path.lower() not in seen, 'E_CORRUPT', '重复的 ZIP 部件。', part=path)
            seen.add(path.lower())
            check(not info.flag_bits & 1 and info.compress_type in (0, 8), 'E_UNSUPPORTED',
                  '不支持加密或特殊压缩的 ZIP 部件。', part=path)
            total += info.file_size
            check(0 <= info.file_size <= self.limits.max_part_bytes and
                  total <= self.limits.max_uncompressed_bytes, 'E_LIMIT', 'ZIP 展开大小超限。', part=path)
            if not name.endswith('/'):
                self.parts[path] = info
        check(TYPES in self.parts and '_rels/.rels' in self.parts, 'E_FORMAT', 'ZIP 缺少 OPC 入口。')
        root, _ = self.xml(TYPES)
        check(root.tag == '{' + CT + '}Types', 'E_FORMAT', '内容类型清单无效。')
        defaults = {}
        for item in root:
            content = item.attrib['ContentType']
            check(not any(word in content.lower() for word in
                          ('macroenabled', 'vbaproject', 'activex', 'oleobject', 'macrosheet',
                           'digital-signature', 'encryptedpackage', 'vbasignature')),
                  'E_UNSUPPORTED', '不支持含宏、嵌入对象或数字签名的工作簿。', part=TYPES)
            if item.tag == '{' + CT + '}Default':
                key = item.attrib['Extension'].lower()
                check(key not in defaults, 'E_CORRUPT', '重复的默认内容类型。')
                defaults[key] = content
            elif item.tag == '{' + CT + '}Override':
                key = resolve('', item.attrib['PartName'])
                check(key in self.parts and key not in self.types, 'E_CORRUPT', '内容类型目标无效。', part=key)
                self.types[key] = content
        media_size = 0
        for name in self.parts:
            if name == TYPES:
                continue
            lower = '/' + name.lower()
            check(not any(word in lower for word in ('/vbaproject', '/activex/', '/embeddings/',
                                                       '/_xmlsignatures/', '/macrosheets/')),
                  'E_UNSUPPORTED', '拒绝处理活动或嵌入对象。', part=name)
            self.types.setdefault(name, defaults.get(name.rsplit('.', 1)[-1].lower()))
            check(self.types[name], 'E_CORRUPT', '缺少部件内容类型。', part=name)
            if self.types[name].startswith('image/'):
                size = self.parts[name].file_size
                media_size += size
                check(size <= self.limits.max_image_bytes and media_size <= self.limits.max_media_bytes,
                      'E_LIMIT', '图片资源超过限额。', part=name)
        for name in self.parts:
            if name.endswith('.rels'):
                self._relationships(name)
        self.workbook = self.find('', 'officeDocument')
        check(self.workbook, 'E_FORMAT', '根关系未指向电子表格。')
        self.styles = self.find(self.workbook, 'styles')
        self.theme = self.find(self.workbook, 'theme')
        self.shared = self.find(self.workbook, 'sharedStrings')
        self.chain = self.find(self.workbook, 'calcChain')
        referenced = {target for rels in self.relations.values() for _, target in rels.values()}
        for name in self.parts:
            if name != TYPES and not name.endswith('.rels') and name not in referenced:
                self.rebuild_risks.add(name)

    def check_remaining(self):
        # Uninterpreted template parts are still subject to XML, CRC and size checks.
        for name in set(self.parts) - self.checked:
            if self.types.get(name, '').endswith('xml') or name.lower().endswith(('.xml', '.vml')):
                for node, parent in self.events(name):
                    if parent is not None:
                        parent.remove(node)
            else:
                with self.open(name) as raw:
                    while raw.read(65536):
                        pass

    def _relationships(self, name):
        check(self.types[name] == RELS_TYPE, 'E_CORRUPT', '关系类型不匹配。', part=name)
        folder, leaf = posixpath.split(name)
        owner = posixpath.join(posixpath.dirname(folder), leaf[:-5])
        check(rels_name(owner) == name and (not owner or owner in self.parts),
              'E_CORRUPT', '关系部件没有来源。', part=name)
        rels = self.relations[owner] = {}
        root, _ = self.xml(name)
        check(root.tag == '{' + PKG + '}Relationships', 'E_CORRUPT', '关系 XML 无效。', part=name)
        for item in root:
            check(item.tag == '{' + PKG + '}Relationship', 'E_CORRUPT', '关系元素无效。', part=name)
            ident, uri = item.attrib['Id'], item.attrib['Type']
            kind = uri.rsplit('/', 1)[-1]
            check(ident and ident not in rels, 'E_CORRUPT', '重复的关系 ID。', part=name)
            check('purl.oclc.org/ooxml' not in uri, 'E_UNSUPPORTED', '暂不支持严格 OOXML。', part=name)
            check(kind.lower() not in ('vbaproject', 'oleobject', 'control', 'package', 'activexcontrol'),
                  'E_UNSUPPORTED', '不支持活动部件。', part=name)
            mode = item.get('TargetMode', 'Internal')
            check(mode in ('Internal', 'External'), 'E_CORRUPT', '关系目标模式无效。', part=name)
            if mode == 'External':
                self.protected.add(name)
                target = None  # never dereference an external URL
            else:
                target = resolve(owner, item.attrib['Target'])
                check(target in self.parts, 'E_CORRUPT', '关系引用了缺失的部件。', part=name)
                if kind in CONTENT:
                    check(uri == REL + '/' + kind and self.types[target] == CONTENT[kind],
                          'E_CORRUPT', '关系和部件类型不匹配。', part=target)
                elif kind == 'custom-properties':
                    self.rebuild_risks.add(target)
                elif kind not in ('image', 'core-properties', 'extended-properties'):
                    self.protected.add(target)
            rels[ident] = (kind, target)

    def find(self, owner, kind):
        matches = [target for role, target in self.relations.get(owner, {}).values() if role == kind]
        check(len(matches) <= 1 and None not in matches, 'E_CORRUPT', '关系不是唯一的内部目标。', part=owner)
        return matches[0] if matches else None

    def target(self, owner, rid, kind):
        role, target = self.relations.get(owner, {}).get(rid, (None, None))
        check(role == kind and target is not None, 'E_CORRUPT', '部件关系 ID 缺失或类型不符。', part=owner)
        return target

    @contextmanager
    def open(self, name):
        with parsing(name):
            info = self.parts[name]
            with self.zip.open(info) as stream:
                yield _Limited(stream, info.file_size, name)

    def data(self, name):
        with self.open(name) as stream:
            data = stream.read(self.parts[name].file_size + 1)
            check(not stream.remaining, 'E_CORRUPT', '部件长度不符。', part=name)
            self.checked.add(name)
            return data

    def events(self, name, namespaces=None):
        with self.open(name) as stream:
            for node, parent in events(stream, name, self.limits, namespaces):
                if name != TYPES and not name.endswith('.rels'):
                    for key, rid in node.attrib.items():
                        if key.startswith(R):
                            check(rid in self.relations.get(name, {}), 'E_CORRUPT', '关系 ID 未定义。', part=name)
                yield node, parent
            self.checked.add(name)

    def xml(self, name):
        ns = {}
        root = None
        for node, parent in self.events(name, ns):
            if parent is None:
                root = node
        check(root is not None, 'E_CORRUPT', '缺少 XML 根节点。', part=name)
        return root, ns


class _Limited(object):
    def __init__(self, stream, size, part):
        self.stream, self.remaining, self.part = stream, size, part

    def read(self, size):
        data = self.stream.read(min(size, self.remaining + 1))
        self.remaining -= len(data)
        check(self.remaining >= 0 and (data or not self.remaining), 'E_CORRUPT',
              'ZIP 实际展开大小与声明不符。', part=self.part)
        return data
