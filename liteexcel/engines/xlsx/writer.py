# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import io
import os
import posixpath
import tempfile
import zipfile
from contextlib import contextmanager
from xml.etree import ElementTree as ET

from ...compat import text_type
from ...core.model import Workbook
from ...errors import check
from ...storage import Source
from ...storage.transaction import write_all
from ...styles import StylePool
from .drawings import write_images
from .package import CONTENT, RELS_TYPE, TYPES, rels_name, resolve, parsing
from .reader import read
from .sheets import write_sheet
from .styles import write_styles
from .xmlio import S, R, REL, CT, PKG, ordered, serialize, encode_text

BOOK_ORDER = [S + k for k in ('fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection',
                              'bookViews', 'sheets', 'functionGroups', 'externalReferences',
                              'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews',
                              'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
                              'fileRecoveryPr', 'webPublishObjects', 'extLst')]
T = '{' + CT + '}'
P = '{' + PKG + '}'


def _copy(source, target, maximum):
    total = 0
    while True:
        block = source.read(65536)
        if not block:
            return total
        total += len(block)
        check(total <= maximum, 'E_LIMIT', '输出超过字节限额。')
        write_all(target, block)


class Output(object):
    def __init__(self, archive, book, source):
        self.archive = archive
        self.source = source
        self.book = book
        self.row_counts = {sheet.id: sheet.max_row or 0 for sheet in book.sheets}
        self.limits = book.limits
        self.pool = StylePool(book.styles._values)
        self.pool._base = list(book.styles._base)
        self.pool._index = book.styles._index.copy()
        self.names = set(source.parts if source else ())
        self.written, self.removed = set(), set()
        self.total = 0
        self.unused_media = set()
        self.media = {}
        self.changed_rels = {}
        self.type_updates = {}
        if source:
            for sheet in book.sheets:
                for pic in sheet.images:
                    if pic._index is not None:
                        self.media[pic.data] = source.pictures[sheet.id][pic._index][1]

    def allocate(self, pattern):
        n = 1
        while pattern.format(n) in self.names:
            n += 1
        path = pattern.format(n)
        self.names.add(path)
        return path

    def _account(self, name, length):
        check(name not in self.written, 'E_CONFLICT', '尝试重复写入同一部件。', part=name)
        self.written.add(name)
        self.total += length
        check(len(self.written) <= self.limits.max_parts and length <= self.limits.max_part_bytes and
              self.total <= self.limits.max_uncompressed_bytes, 'E_LIMIT', 'XLSX 部件数量或大小超限。', part=name)

    def put(self, name, data):
        self._account(name, len(data))
        self.archive.writestr(name, data)
        check(self.archive.fp.tell() <= self.limits.max_output_bytes, 'E_LIMIT', 'XLSX 输出超过字节限额。')

    @contextmanager
    def staged(self, name):
        handle = tempfile.NamedTemporaryFile(mode='w+b', delete=False)
        path = handle.name
        try:
            with handle:
                yield _PartWriter(handle, self.limits.max_part_bytes, name)
                self._account(name, handle.tell())
            self.archive.write(path, name)
            check(self.archive.fp.tell() <= self.limits.max_output_bytes, 'E_LIMIT', 'XLSX 输出超过字节限额。')
        finally:
            os.unlink(path)

    def _rels(self, owner):
        if owner not in self.changed_rels:
            name = rels_name(owner)
            if self.source and name in self.source.parts:
                self.changed_rels[owner] = self.source.xml(name)
            else:
                self.changed_rels[owner] = (ET.Element(P + 'Relationships'), {})
                self.type_updates[name] = RELS_TYPE
        return self.changed_rels[owner][0]

    def relate(self, owner, role, path):
        root = self._rels(owner)
        ids = {child.get('Id') for child in root}
        n = len(ids) + 1
        while 'rId' + text_type(n) in ids:
            n += 1
        rid = 'rId' + text_type(n)
        target = posixpath.relpath(path, posixpath.dirname(owner) or '.')
        ET.SubElement(root, P + 'Relationship', Id=rid, Type=REL + '/' + role, Target=target)
        if role in CONTENT:
            self.type_updates[path] = CONTENT[role]
        return rid

    def remove_rel(self, owner, ident):
        root = self._rels(owner)
        for child in list(root):
            if child.get('Id') == ident:
                root.remove(child)

    def media_path(self, picture):
        if picture.data not in self.media:
            path = self.allocate('xl/media/image{0}.' + picture.format)
            self.media[picture.data] = path
            self.put(path, picture.data)
            self.type_updates[path] = 'image/' + picture.format
        return self.media[picture.data]

    def _workbook(self):
        book, source = self.book, self.source
        if source:
            path = source.workbook
            root, ns = source.xml(path)
        else:
            path = 'xl/workbook.xml'
            self.relate('', 'officeDocument', path)
            root, ns = ET.Element(S + 'workbook'), {}
            if book._package and book._package.theme:
                theme = 'xl/theme/theme1.xml'
                self.relate(path, 'theme', theme)
                self.put(theme, book._package.data(book._package.theme))
        props = ordered(root, S + 'workbookPr', BOOK_ORDER)
        props.set('date1904', '1' if book.date_system == 1904 else '0')
        views = ordered(root, S + 'bookViews', BOOK_ORDER)
        view = views.find(S + 'workbookView')
        if view is None:
            view = ET.SubElement(views, S + 'workbookView')
        view.set('activeTab', text_type(book.sheets.index(book.active)))
        sheets = ordered(root, S + 'sheets', BOOK_ORDER)
        existing = {int(node.get('sheetId')): node for node in sheets}
        for sheet in book.sheets:
            if sheet.id in existing:
                target = source.sheets[sheet.id]
                existing[sheet.id].set('name', encode_text(sheet.title))
            else:
                target = self.allocate('xl/worksheets/sheet{0}.xml')
                ident = self.relate(path, 'worksheet', target)
                ET.SubElement(sheets, S + 'sheet', {R + 'id': ident, 'name': encode_text(sheet.title),
                                                    'sheetId': text_type(sheet.id), 'state': sheet._state})
            drawing_id = None
            if not source or 'images' in sheet._dirty:
                drawing = source.drawings.get(sheet.id) if source else None
                if not drawing and sheet.images:
                    drawing = self.allocate('xl/drawings/drawing{0}.xml')
                    drawing_id = self.relate(target, 'drawing', drawing)
                if drawing:
                    write_images(self, sheet, drawing)
                    if not sheet.images:
                        self.removed.update((drawing, rels_name(drawing)))
                        self.changed_rels.pop(drawing, None)
                        for rid, (_, linked) in source.relations[target].items():
                            if linked == drawing:
                                self.remove_rel(target, rid)
            write_sheet(self, sheet, target, drawing_id)
        if book._names:
            names = ordered(root, S + 'definedNames', BOOK_ORDER)
            for i, (name, owner, text) in enumerate(book._names):
                node = names[i] if i < len(names) else ET.SubElement(names, S + 'definedName', name=name)
                if owner is not None:
                    node.set('localSheetId', text_type(book.sheet_names.index(owner)))
                node.text = text
        if book._invalidate or not source:
            calc = ordered(root, S + 'calcPr', BOOK_ORDER)
            calc.attrib.update(calcId='0', fullCalcOnLoad='1', forceFullCalc='1', calcMode='auto')
            if source and source.chain:
                self.removed.add(source.chain)
                for rid, (_, target) in source.relations[path].items():
                    if target == source.chain:
                        self.remove_rel(path, rid)
        if not source or book._book_dirty or book._invalidate:
            self.put(path, serialize(root, ns, path))
        if not source or not source.styles or len(self.pool) > source.style_count:
            styles = source.styles if source else None
            if not styles:
                styles = self.allocate('xl/styles{0}.xml') if 'xl/styles.xml' in self.names else 'xl/styles.xml'
                self.relate(path, 'styles', styles)
            self.put(styles, write_styles(self.pool, source))

    def _finish(self):
        if self.unused_media:
            for owner, relations in self.source.relations.items():
                if owner not in self.changed_rels and owner not in self.removed:
                    self.unused_media.difference_update(target for _, target in relations.values())
            for owner, (root, _) in self.changed_rels.items():
                self.unused_media.difference_update(resolve(owner, item.get('Target')) for item in root
                                                    if item.get('TargetMode') != 'External')
            self.removed.update(self.unused_media)
        for owner, (root, ns) in self.changed_rels.items():
            name = rels_name(owner)
            if len(root):
                self.put(name, serialize(root, ns, name))
            else:
                self.removed.add(name)
        if self.type_updates or self.removed:
            if self.source:
                types, ns = self.source.xml(TYPES)
            else:
                types, ns = ET.Element(T + 'Types'), {}
                for ext, content in [('rels', RELS_TYPE), ('xml', 'application/xml')]:
                    ET.SubElement(types, T + 'Default', Extension=ext, ContentType=content)
            for node in list(types):
                if node.tag == T + 'Override' and resolve('', node.get('PartName')) in self.removed:
                    types.remove(node)
            defaults = {n.get('Extension'): n.get('ContentType') for n in types.findall(T + 'Default')}
            for name, value in sorted(self.type_updates.items()):
                if defaults.get(name.rsplit('.', 1)[-1]) != value:
                    ET.SubElement(types, T + 'Override', PartName='/' + name, ContentType=value)
            self.put(TYPES, serialize(types, ns, TYPES))
        if self.source:
            for path in sorted(set(self.source.parts) - self.written - self.removed):
                with self.source.open(path) as raw, self.staged(self.source.parts[path].filename) as dst:
                    _copy(raw, dst, self.limits.max_part_bytes)

    def build(self):
        self._workbook()
        self._finish()


class _PartWriter(object):
    def __init__(self, handle, limit, name):
        self.handle, self.remaining, self.name = handle, limit, name

    def write(self, data):
        self.remaining -= len(data)
        check(self.remaining >= 0, 'E_LIMIT', '展开后部件超过限额。', part=self.name)
        self.handle.write(data)
        return len(data)


def prepare(book, plan, strict):
    source = book._package if plan.mode == 'preserve' else None
    if not source and book._package:
        risks = book._package.protected | book._package.rebuild_risks
        check(not any(ws._groups for ws in book.sheets), 'E_UNSUPPORTED',
              '共享或数组公式须使用保留模式保存。')
        check(not risks or not strict, 'E_LOSS', '重建可能丢失模板中的图表、富文本或扩展。',
              part=next(iter(risks), None))
        if risks:
            plan.record('dropped_template_parts', len(risks))
            plan.actions.append('drop')
            plan.warn('W_TEMPLATE_LOSS', '重建仅输出公共模型中可表示的对象。')
    plan.sheet_count = len(book.sheets)
    plan.row_count = sum(s.max_row or 0 for s in book.sheets)
    for sheet in book.sheets:
        check((sheet.max_row or 0) <= 1048576 and (sheet.max_column or 0) <= 16384,
              'E_LIMIT', '超出 XLSX 工作表范围。', sheet=sheet.title)
        if sheet._formulas and book._invalidate:
            plan.record('recalculate', sheet._formulas)
    if book._ref_errors:
        plan.record('ref_errors', book._ref_errors)
        plan.warn('W_REF', '删除操作造成公式引用失效。')
    archive = tempfile.TemporaryFile(mode='w+b')
    try:
        if source and not book.revision:
            source.file.seek(0)
            _copy(source.file, archive, book.limits.max_output_bytes)
            plan.actions.append('copy')
        else:
            with parsing(), zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as z:
                output = Output(z, book, source)
                output.build()
                plan.row_count = sum(output.row_counts.values())
            plan.actions.append('rewrite')
            if source:
                plan.actions.append('copy')
        plan.byte_count = archive.tell()
        check(plan.byte_count <= book.limits.max_output_bytes, 'E_LIMIT', '输出超过字节限额。')
        return archive
    except BaseException:
        archive.close()
        raise


def write(archive, handle, plan):
    archive.seek(0)
    return plan.row_count, _copy(archive, handle, plan.byte_count)


def validate(path, book, archive):
    limits = book.limits
    if path is not None:
        archive.seek(0)
        with io.open(path, 'rb') as saved:
            while True:
                block = archive.read(65536)
                check(block == saved.read(65536), 'E_CORRUPT', '临时输出与保存计划不一致。')
                if not block:
                    break
    else:
        archive.seek(0)
    with Workbook(limits=limits) as check_book:
        check_book._source_format = 'xlsx'
        check_book._read_only = True
        source = Source(archive if path is None else path, path, limits.max_output_bytes)
        check_book._source = source
        read(check_book, source, None, True)
        check(check_book.sheet_names == book.sheet_names and check_book.date_system == book.date_system and
              check_book.active.title == book.active.title,
              'E_CORRUPT', '工作簿清单校验失败。')
        for actual, expected in zip(check_book.sheets, book.sheets):
            check(actual._formulas == expected._formulas and actual.merged_cells == expected.merged_cells and
                  len(actual.images) == len(expected.images) and
                  all(x.data == y.data and x.anchor == y.anchor for x, y in zip(actual.images, expected.images)),
                  'E_CORRUPT', '工作表资源校验失败。', sheet=expected.title)
        return source.version, source.digest
