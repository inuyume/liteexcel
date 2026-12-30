# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import re
from xml.etree import ElementTree as ET
from xml.parsers import expat

from ...compat import as_text, text_type, PY2
from ...errors import LiteExcelError, check

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
DRAW = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
ART = 'http://schemas.openxmlformats.org/drawingml/2006/main'
XML = 'http://www.w3.org/XML/1998/namespace'
S, R, X, A = ('{' + uri + '}' for uri in (MAIN, REL, DRAW, ART))
DECLARATION = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def boolean(value):
    check(value in ('true', 'false', '0', '1'), 'E_CORRUPT', 'XML 布尔值无效。')
    return value in ('true', '1')


def number(n):
    return text_type(int(n)) if n == int(n) else text_type(repr(n))


def _expanded(name):
    return '{' + name if '}' in name else name


def events(stream, part, limits, namespaces=None):
    """Incrementally build XML nodes. Consumers may remove completed rows/items."""
    parser = expat.ParserCreate(namespace_separator='}')
    parser.buffer_text = True
    stack, ready = [], []

    def forbidden(*args):
        raise LiteExcelError('E_CORRUPT', '禁止 DTD、实体声明和外部实体。', part=part)

    def register(prefix, uri):
        if namespaces is not None:
            key = prefix or ''
            if key in namespaces and namespaces[key] != uri:
                namespaces[key] = None  # rebinding must be checked before rewriting
            else:
                namespaces[key] = uri

    def start(name, attrs):
        check(len(stack) < limits.max_xml_depth, 'E_LIMIT', 'XML 嵌套超过限额。', part=part)
        node = ET.Element(_expanded(name), {_expanded(k): v for k, v in attrs.items()})
        if stack:
            stack[-1].append(node)
        stack.append(node)

    def text(data):
        if stack:
            parent = stack[-1]
            if len(parent):
                last = parent[-1]
                last.tail = (last.tail or '') + data
            else:
                parent.text = (parent.text or '') + data

    def end(name):
        node = stack.pop()
        ready.append((node, stack[-1] if stack else None))

    parser.StartDoctypeDeclHandler = parser.EntityDeclHandler = forbidden
    parser.ExternalEntityRefHandler = forbidden
    parser.StartNamespaceDeclHandler = register
    parser.StartElementHandler, parser.CharacterDataHandler, parser.EndElementHandler = start, text, end
    try:
        while True:
            block = stream.read(32768)
            parser.Parse(block, not block)
            for event in ready:
                yield event
            del ready[:]
            if not block:
                break
    except (expat.ExpatError, UnicodeError, LookupError, ValueError):
        raise LiteExcelError('E_CORRUPT', 'XML 部件损坏。', part=part, offset=parser.CurrentByteIndex)
    finally:
        parser.StartElementHandler = parser.EndElementHandler = parser.CharacterDataHandler = None


def serialize(root, namespaces=None, part=None):
    """Use a per-document namespace table, including prefixes only used in mc:Ignorable."""
    declarations = dict(namespaces or {})
    check(None not in declarations.values(), 'E_UNSUPPORTED', '命名空间前缀重绑定，不能安全改写。', part=part)
    if not declarations and root.tag.startswith('{'):
        declarations[''] = root.tag[1:].split('}', 1)[0]
    prefixes = {v: k for k, v in declarations.items()}
    prefixes[XML] = 'xml'

    def lexical(name, attribute=False):
        if not name.startswith('{'):
            return name
        uri, local = name[1:].split('}', 1)
        if uri not in prefixes or (attribute and not prefixes[uri]):
            prefix = {REL: 'r', ART: 'a', DRAW: 'xdr'}.get(uri, 'p')
            while prefix in declarations:
                prefix += '_'
            declarations[prefix] = uri
            prefixes[uri] = prefix
        prefix = prefixes[uri]
        return (prefix + ':' if prefix else '') + local

    def convert(node):
        for value in node.attrib.values():
            check(not _ILLEGAL.search(value), 'E_FORMAT', 'XML 属性含非法控制字符。', part=part)
        result = ET.Element(lexical(node.tag), {lexical(k, True): v for k, v in node.attrib.items()})
        result.text, result.tail = node.text, node.tail
        for item in node:
            result.append(convert(item))
        return result

    tree = convert(root)
    for prefix, uri in declarations.items():
        tree.set('xmlns:' + prefix if prefix else 'xmlns', uri)
    return DECLARATION + ET.tostring(tree, encoding='utf-8')


def ordered(parent, tag, order):
    node = parent.find(tag)
    if node is None:
        node = ET.Element(tag)
        after = order[order.index(tag) + 1:]
        index = next((i for i, child in enumerate(parent) if child.tag in after), len(parent))
        parent.insert(index, node)
    return node


_ESCAPE = re.compile(r'_x([0-9a-fA-F]{4})_')
_LITERAL_PREFIX = re.compile(r'_(?=x[0-9a-fA-F]{4}_)')
_ILLEGAL = re.compile('[\x00-\x08\x0b-\x0d\x0e-\x1f\ufffe\uffff]')


def encode_text(text):
    # A trailing underscore may also start the next literal escape sequence.
    text = _LITERAL_PREFIX.sub('_x005F_', text)
    return _ILLEGAL.sub(lambda m: '_x{0:04X}_'.format(ord(m.group())), text)


def decode_text(text):
    char = unichr if PY2 else chr
    value = _ESCAPE.sub(lambda m: char(int(m.group(1), 16)), as_text(text or ''))
    if re.search('[\ud800-\udfff]', value):
        # OOXML may escape a supplementary character as two UTF-16 code units.
        if PY2:
            value = value.encode('utf-16-le').decode('utf-16-le')
        else:
            value = value.encode('utf-16-le', 'surrogatepass').decode('utf-16-le')
    return value


def string_value(node):
    # Phonetic annotations (rPh/t) are separate from the displayed rich text.
    chunks = []
    for child in node:
        if child.tag == S + 't':
            chunks.append(decode_text(child.text))
        elif child.tag == S + 'r':
            chunks.append(decode_text(child.findtext(S + 't')))
    return ''.join(chunks)
