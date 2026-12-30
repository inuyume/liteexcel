# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import re

from ..core.coordinates import Range, parse_cell, column_name
from ..core.layout import shifted_region
from ..core.values import Formula
from ..errors import LiteExcelError, check

# Match complete tokens. Quoted literals, function identifiers (including LOG10)
# and sheet names are consumed before looking for A1 references inside them.
_CELL = r'\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}'
_LEX = re.compile(
    r'(?P<literal>"(?:[^"]|"")*"|#[A-Za-z0-9/?!._]+|\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?)'
    r'|(?P<function>[\w.]+(?=\s*\())'
    r"|(?:(?P<sheet>'(?:[^']|'')+'|[\w.]+)!)?"
    r'(?P<first>' + _CELL + r')(?::(?P<last>' + _CELL + r'))?(?![\w.])'
    r'|(?P<op>TRUE\b|FALSE\b|[\s+*/^&%=<>,();{}\-])', re.I | re.U)


def quoted(title):
    return "'" + title.replace("'", "''") + "'"


def _render(original, row, col):
    if not (1 <= col <= 16384 and 1 <= row <= 1048576):
        return '#REF!'
    return ('$' if original.startswith('$') else '') + column_name(col) + (
        '$' if '$' in original[1:] else '') + str(row)


def translate(text, owner=None, target=None, shift=None, rename=None, copy=None):
    """Structural moves follow referenced positions; copying respects $ markers."""
    result = []
    pos = 0
    while pos < len(text):
        token = _LEX.match(text, pos)
        if token is None:
            raise LiteExcelError('E_UNSUPPORTED', '公式含名称、外部引用或不支持的引用，无法安全更新。')
        pos = token.end()
        first, last, sheet = token.group('first', 'last', 'sheet')
        name = sheet.strip("'").replace("''", "'") if sheet else owner
        if sheet:
            check(not any(ch in sheet for ch in '[]:'), 'E_UNSUPPORTED', '无法安全修改外部或三维引用。')
        if first and not name and copy is None:
            raise LiteExcelError('E_UNSUPPORTED', '定义名称中的引用缺少工作表上下文。')
        if not first or (copy is None and (not name or name.lower() != target.lower())):
            result.append(token.group())
            continue
        if rename is not None:
            result.append((quoted(rename) + '!' + token.group().rsplit('!', 1)[1])
                          if sheet else token.group())
            continue
        start = parse_cell(first.replace('$', ''))
        end = parse_cell(last.replace('$', '')) if last else start
        if copy is not None:
            def relative(cell, point):
                return (point[0] + (0 if '$' in cell[1:] else copy[0]),
                        point[1] + (0 if cell.startswith('$') else copy[1]))
            start = relative(first, start)
            if last:
                end = relative(last, end)
        else:
            region = shifted_region(Range(*(start + end)), *shift)
            if region is None:
                result.append('#REF!')
                continue
            check(region.r2 <= 1048576 and region.c2 <= 16384, 'E_LIMIT', '移动后公式引用越界。')
            start, end = region[:2], region[2:]
        value = _render(first, *start)
        if last:
            value += ':' + _render(last, *end)
        result.append((sheet + '!' if sheet else '') + value)
    return ''.join(result)


def edit_references(book, sheet, shift=None, rename=None):
    """Build an edit set without mutating the workbook or invalidating caches."""
    check(not book._structural_risks, 'E_UNSUPPORTED',
          '模板含不能安全移动的图表、扩展或其他引用。',
          part=next(iter(book._structural_risks), None))
    updates = []
    for ws in book.sheets:
        check(not ws._groups, 'E_UNSUPPORTED', '无法对共享或数组公式区域进行结构编辑。', sheet=ws.title)
        if not ws._formulas:
            continue
        for r, cells in ws._rows.items():
            for c, value in cells.items():
                if isinstance(value, Formula):
                    text = translate(value.text, ws.title, sheet.title, shift, rename)
                    if text != value.text:
                        updates.append((ws, r, c, Formula(text, value.cached, value.state)))
    names = []
    for name, owner, text in book._names:
        updated = translate(text, owner, sheet.title, shift, rename)
        names.append((name, rename if rename and owner == sheet.title else owner, updated))
    return updates, names
