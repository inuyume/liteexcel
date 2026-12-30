# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from copy import deepcopy
from xml.etree import ElementTree as ET

from ...compat import text_type
from ...errors import check
from ...styles import Font, Color, PatternFill, Side, Border, Alignment, Style, StylePool, DEFAULT
from .xmlio import S, boolean, number, ordered, serialize

BUILTIN = {
    0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%',
    11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'mm-dd-yy', 15: 'd-mmm-yy',
    16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm',
    21: 'h:mm:ss', 22: 'm/d/yy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
    39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss',
    46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
}
ORDER = [S + tag for tag in ('numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs',
                              'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst')]


def _color(node):
    if node is None or not node.attrib:
        return None
    args = {}
    for name, cast in (('rgb', text_type), ('theme', int), ('indexed', int),
                       ('auto', boolean), ('tint', float)):
        if node.get(name) is not None:
            args[name] = cast(node.get(name))
    return Color(**args)


def _font(node):
    args = {'color': _color(node.find(S + 'color'))}
    for tag, key, cast, default in [('name', 'name', text_type, 'Calibri'), ('sz', 'size', float, '11'),
                                    ('b', 'bold', boolean, '1'), ('i', 'italic', boolean, '1'),
                                    ('u', 'underline', text_type, 'single'), ('strike', 'strike', boolean, '1')]:
        child = node.find(S + tag)
        if child is not None:
            args[key] = cast(child.get('val', default))
    return Font(**args)


def _fill(node):
    pattern = node.find(S + 'patternFill')
    if pattern is None:
        return PatternFill()
    return PatternFill(pattern.get('patternType', 'none'), _color(pattern.find(S + 'fgColor')),
                       _color(pattern.find(S + 'bgColor')))


def _border(node):
    args = {}
    for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
        edge = node.find(S + side)
        if edge is not None:
            args[side] = Side(edge.get('style'), _color(edge.find(S + 'color')))
    return Border(diagonal_up=boolean(node.get('diagonalUp', '0')),
                  diagonal_down=boolean(node.get('diagonalDown', '0')), **args)


def _alignment(node):
    if node is None:
        return Alignment()
    wrap = node.get('wrapText')
    return Alignment(node.get('horizontal'), node.get('vertical'),
                     boolean(wrap) if wrap is not None else None,
                     int(node.get('textRotation', 0)), int(node.get('indent', 0)))


def load_styles(package):
    root, _ = package.xml(package.styles)
    check(root.tag == S + 'styleSheet', 'E_CORRUPT', '样式表根节点无效。')
    fonts = [_font(n) for n in root.findall(S + 'fonts/' + S + 'font')] or [Font()]
    fills = [_fill(n) for n in root.findall(S + 'fills/' + S + 'fill')] or [PatternFill()]
    borders = [_border(n) for n in root.findall(S + 'borders/' + S + 'border')] or [Border()]
    codes = BUILTIN.copy()
    for n in root.findall(S + 'numFmts/' + S + 'numFmt'):
        codes[int(n.attrib['numFmtId'])] = n.attrib['formatCode']
    for key in list(range(27, 37)) + list(range(50, 59)):
        codes.setdefault(key, 'yyyy-mm-dd')
    styles = []
    for xf in root.findall(S + 'cellXfs/' + S + 'xf'):
        f, p, b, num = (int(xf.get(tag + 'Id', 0)) for tag in ('font', 'fill', 'border', 'numFmt'))
        check(min(f, p, b, num) >= 0 and (num < 164 or num in codes), 'E_CORRUPT', '样式索引无效。')
        styles.append(Style(fonts[f], fills[p], borders[b], _alignment(xf.find(S + 'alignment')),
                            codes.get(num, 'General')))
    check(0 < len(styles) <= 65490, 'E_LIMIT', '单元格样式数量无效。')
    package.style_count = len(styles)
    if root.find('.//' + S + 'gradientFill') is not None:
        package.protected.add(package.styles)
    return StylePool(styles)


def _add_color(node, key, color):
    if color is not None:
        attrs = {}
        for name, value in color._asdict().items():
            if value is not None and (name != 'tint' or value):
                attrs[name] = number(value) if name != 'rgb' else value
        ET.SubElement(node, S + key, attrs)


def _write_font(node, font):
    ET.SubElement(node, S + 'name', val=font.name)
    for tag, value in [('b', font.bold), ('i', font.italic), ('strike', font.strike)]:
        if value is not None:
            ET.SubElement(node, S + tag, val=number(value))
    _add_color(node, 'color', font.color)
    ET.SubElement(node, S + 'sz', val=number(font.size))
    if font.underline is not None:
        ET.SubElement(node, S + 'u', val=font.underline)


def _write_fill(node, fill):
    pattern = ET.SubElement(node, S + 'patternFill', patternType=fill.pattern_type)
    _add_color(pattern, 'fgColor', fill.fg_color)
    _add_color(pattern, 'bgColor', fill.bg_color)


def _write_border(node, border):
    if border.diagonal_up:
        node.set('diagonalUp', '1')
    if border.diagonal_down:
        node.set('diagonalDown', '1')
    for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
        obj = getattr(border, side)
        edge = ET.SubElement(node, S + side)
        if obj.style:
            edge.set('style', obj.style)
        _add_color(edge, 'color', obj.color)


def _write_alignment(xf, align):
    old = xf.find(S + 'alignment')
    if old is not None:
        xf.remove(old)
    if align != Alignment():
        node = ET.Element(S + 'alignment')
        xf.insert(0, node)
        xf.set('applyAlignment', '1')
        for key, value in [('horizontal', align.horizontal), ('vertical', align.vertical),
                           ('wrapText', align.wrap_text), ('textRotation', align.text_rotation),
                           ('indent', align.indent)]:
            if value is not None:
                node.set(key, value if key in ('horizontal', 'vertical') else number(value))


def write_styles(pool, package):
    keep = package and package.styles
    if keep:
        root, ns = package.xml(package.styles)
    else:
        root, ns = ET.Element(S + 'styleSheet'), {}
        ET.SubElement(ET.SubElement(root, S + 'cellStyleXfs', count='1'), S + 'xf',
                      numFmtId='0', fontId='0', fillId='0', borderId='0')
        ET.SubElement(ET.SubElement(root, S + 'cellStyles', count='1'), S + 'cellStyle',
                      name='Normal', xfId='0', builtinId='0')
    xfs = ordered(root, S + 'cellXfs', ORDER)
    tables = {}
    for key, writer in [('font', _write_font), ('fill', _write_fill), ('border', _write_border)]:
        table = ordered(root, S + key + 's', ORDER)
        tables[key] = table, writer, {}
        if not keep:
            writer(ET.SubElement(table, S + key), getattr(DEFAULT, key))
            tables[key][2][getattr(DEFAULT, key)] = 0
            if key == 'fill':
                writer(ET.SubElement(table, S + key), PatternFill('gray125'))
                tables[key][2][PatternFill('gray125')] = 1
    codes = {code: n for n, code in BUILTIN.items()}
    for num in root.findall(S + 'numFmts/' + S + 'numFmt'):
        codes[num.get('formatCode')] = int(num.get('numFmtId'))
    used = [int(n.attrib['numFmtId']) for n in root.findall(S + 'numFmts/' + S + 'numFmt')]
    next_code = max([163] + used) + 1
    for index in range(len(xfs), len(pool)):
        style = pool[index]
        base = pool._base[index]
        original = pool[base] if keep else None
        xf = deepcopy(xfs[base]) if keep else ET.Element(S + 'xf', xfId='0')
        for key, (table, writer, ids) in tables.items():
            component = getattr(style, key)
            if original and component == getattr(original, key):
                continue
            if component not in ids:
                ids[component] = len(table)
                writer(ET.SubElement(table, S + key), component)
            xf.set(key + 'Id', text_type(ids[component]))
            if ids[component]:
                xf.set('apply' + key.title(), '1')
        if not original or original.number_format != style.number_format:
            if style.number_format not in codes:
                table = ordered(root, S + 'numFmts', ORDER)
                ET.SubElement(table, S + 'numFmt', numFmtId=text_type(next_code), formatCode=style.number_format)
                codes[style.number_format] = next_code
                next_code += 1
                table.set('count', text_type(len(table)))
            xf.set('numFmtId', text_type(codes[style.number_format]))
            xf.set('applyNumberFormat', '1')
        if not original or original.alignment != style.alignment:
            _write_alignment(xf, style.alignment)
        xfs.append(xf)
    for table, _, _ in tables.values():
        table.set('count', text_type(len(table)))
    xfs.set('count', text_type(len(xfs)))
    return serialize(root, ns, package.styles if keep else None)
