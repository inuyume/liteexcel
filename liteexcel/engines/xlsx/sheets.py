# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime
from xml.etree import ElementTree as ET

from ...compat import text_type, utf16_length, integer_types
from ...core.coordinates import coordinate, parse_cell
from ...core.dates import to_serial, date_format, date_kind, parse_iso, ExcelLeapDay
from ...core.layout import shifted_index
from ...core.values import Formula, ErrorValue, field_text, kind
from ...errors import LiteExcelError, check
from .xmlio import S, R, MAIN, REL, XML, ordered, number, serialize, encode_text

ORDER = [S + name for name in (
    'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr',
    'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate',
    'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
    'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks',
    'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
    'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems',
    'tableParts', 'extLst')]


def _unpack(field):
    name, text = field
    if name == 'blank':
        return None
    if name == 'boolean':
        return text == 'TRUE'
    if name == 'error':
        return ErrorValue(text)
    if name == 'formula':
        return Formula(text)
    if name == 'number':
        return float(text) if any(ch in text for ch in '.Ee') else int(text)
    if name == 'date':
        if text.startswith('1900-02-29'):
            return ExcelLeapDay(60 + (to_serial(parse_iso(text[11:]), 1900) if len(text) > 10 else 0))
        return parse_iso(text)
    return text


def _rows(sheet):
    if sheet._spool is not None:
        for row, fields in enumerate(sheet._spool, 1):
            yield row, {c: _unpack(field) for c, field in enumerate(fields, 1)}, {}
    elif sheet._stream_rows is not None:
        for row, values in enumerate(sheet._stream_rows(), 1):
            yield row, {c: value for c, value in enumerate(values, 1) if value is not None}, getattr(values, 'styles', {})
    else:
        by_row = {}
        for (row, col), index in sheet._styles.items():
            by_row.setdefault(row, {})[col] = index
        for row in sorted(set(sheet._widths) | set(sheet.row_dimensions.data) | set(by_row)):
            yield row, sheet._rows.get(row, {}), by_row.get(row, {})


def _type_and_text(value, cached, sheet, point, original):
    name = kind(value)
    if name == 'blank':
        return None, None
    if name == 'text':
        check(utf16_length(value) <= 32767, 'E_LIMIT', 'XLSX 文本超过 32767 个 UTF-16 码元。')
        return ('str' if cached else 'inlineStr'), encode_text(value)
    if name == 'boolean':
        return 'b', '1' if value else '0'
    if name == 'error':
        return 'e', value.code
    if name == 'date':
        serial = sheet._serials.get(point)
        return 'n', serial if serial is not None else number(to_serial(value, sheet._book.date_system))
    if not original and isinstance(value, integer_types):
        check(abs(value) <= 999999999999999, 'E_LOSS', '超过 Excel 可靠精度的整数请保存为文本。')
    return 'n', field_text(value)


def _cell(output, sheet, point, value, style, old=None, restyle=False):
    node = old if old is not None else ET.Element(S + 'c')
    address = coordinate(*point)
    node.set('r', address)
    formula = value if isinstance(value, Formula) else None
    if formula:
        value = formula.cached if formula.state == 'source' and not sheet._book._invalidate else None
    try:
        if isinstance(value, (datetime.date, datetime.time, ExcelLeapDay)):
            if point not in sheet._explicit_formats and not date_kind(output.pool[style].number_format):
                style = output.pool.derive(style, 'number_format', date_format(value))
        if style:
            node.set('s', text_type(style))
        else:
            node.attrib.pop('s', None)
        if restyle:
            return node
        for child in list(node):
            if child.tag in (S + 'f', S + 'v', S + 'is'):
                node.remove(child)
        node.attrib.pop('t', None)
        if formula:
            check(utf16_length(formula.text[1:]) <= 8192, 'E_LIMIT', '公式长度超限。')
            f = ET.Element(S + 'f')
            f.text = formula.text[1:]
            node.insert(0, f)
        original = sheet._book._source_format == 'xlsx' and point not in sheet._edited
        tag, text = _type_and_text(value, formula is not None, sheet, point, original)
        if tag is not None:
            node.set('t', tag)
            if tag == 'inlineStr':
                data = ET.Element(S + 'is')
                ET.SubElement(data, S + 't', {'{' + XML + '}space': 'preserve'}).text = text
            else:
                data = ET.Element(S + 'v')
                data.text = text
            node.insert(1 if formula else 0, data)
        return node
    except LiteExcelError as error:
        error.sheet, error.cell = sheet.title, address
        raise


def _dimensions(node, attrs, rows):
    attr, key = ('ht', 'height') if rows else ('width', 'width')
    flag = 'customHeight' if rows else 'customWidth'
    if key in attrs:
        node.set(attr, number(attrs[key]))
        node.set(flag, '1')
    else:
        node.attrib.pop(attr, None)
        node.attrib.pop(flag, None)
    if 'hidden' in attrs:
        node.set('hidden', number(attrs['hidden']))


def _moved(sheet, n, rows):
    for axis, idx, amount, delete in sheet._shifts:
        if axis == rows:
            n = shifted_index(n, idx, amount, delete)
            if n is None:
                return None
    return n


def _layout(root, sheet, drawing_id, fresh):
    dirty = sheet._dirty
    if fresh or 'active' in dirty:
        views = ordered(root, S + 'sheetViews', ORDER)
        view = views.find(S + 'sheetView')
        if view is None:
            view = ET.SubElement(views, S + 'sheetView', workbookViewId='0')
        view.set('tabSelected', '1' if sheet is sheet._book.active else '0')
    if fresh or 'cols' in dirty or 'structure' in dirty:
        attrs = {}
        old = root.find(S + 'cols')
        if old is not None:
            for item in old:
                for c in range(int(item.get('min')), int(item.get('max')) + 1):
                    attrs[_moved(sheet, c, False)] = item.attrib.copy()
            root.remove(old)
        if sheet.column_dimensions.data:
            cols = ordered(root, S + 'cols', ORDER)
            for c, props in sorted(sheet.column_dimensions.data.items()):
                node = ET.SubElement(cols, S + 'col', attrs.get(c, {}))
                node.set('min', text_type(c))
                node.set('max', text_type(c))
                _dimensions(node, props, False)
    if fresh or 'merges' in dirty or 'structure' in dirty:
        old = root.find(S + 'mergeCells')
        if old is not None:
            root.remove(old)
        if sheet._merges:
            container = ordered(root, S + 'mergeCells', ORDER)
            container.set('count', text_type(len(sheet._merges)))
            for ref in sheet.merged_cells:
                ET.SubElement(container, S + 'mergeCell', ref=ref)
    if drawing_id:
        ordered(root, S + 'drawing', ORDER).set(R + 'id', drawing_id)
    elif 'images' in dirty and not sheet.images:
        drawing = root.find(S + 'drawing')
        if drawing is not None:
            root.remove(drawing)
    if not fresh:
        dimension = root.find(S + 'dimension')
        if dimension is not None:
            dimension.set('ref', 'A1:' + coordinate(max(1, sheet.max_row), max(1, sheet.max_column)))


def _row(output, sheet, r, values, styles):
    node = ET.Element(S + 'row', r=text_type(r))
    _dimensions(node, sheet.row_dimensions.data.get(r, {}), True)
    for c in sorted(set(values) | set(styles)):
        node.append(_cell(output, sheet, (r, c), values.get(c), styles.get(c, 0)))
    return node


def _fresh(output, sheet, path, drawing_id):
    # Stage the large part on disk. zipfile.write works on both Python 2.7 and 3.x.
    root = ET.Element(S + 'worksheet')
    if sheet.max_row and sheet.max_column:
        ET.SubElement(root, S + 'dimension', ref='A1:' + coordinate(sheet.max_row, sheet.max_column))
    ET.SubElement(root, S + 'sheetFormatPr', defaultRowHeight='15')
    ET.SubElement(root, S + 'sheetData')
    _layout(root, sheet, drawing_id, True)
    xml = serialize(root, {'': MAIN, 'r': REL})
    start, marker, end = xml.partition(b'<sheetData />')
    check(marker, 'E_IO', '无法创建 sheetData。')
    with output.staged(path) as stream:
        stream.write(start + b'<sheetData>')
        for r, values, styles in _rows(sheet):
            output.row_counts[sheet.id] = max(r, output.row_counts[sheet.id])
            check(r <= 1048576 and (not values or max(values) <= 16384), 'E_LIMIT', 'XLSX 行列越界。',
                  sheet=sheet.title)
            node = _row(output, sheet, r, values, styles)
            for child in node.iter():
                child.tag = child.tag[len(S):]
                if child.attrib.pop('{' + XML + '}space', None):
                    child.set('xml:space', 'preserve')
            data = ET.tostring(node, encoding='utf-8')
            check(len(data) <= output.limits.max_row_bytes, 'E_LIMIT', '工作表行超过限额。', sheet=sheet.title)
            stream.write(data)
        stream.write(b'</sheetData>' + end)


def _template_rows(sheet, body, changed):
    # Move the original nodes rather than rebuilding them: retain rich text,
    # shared-string IDs, native row attributes and per-cell extension markup.
    rows, cells = {}, {}
    last = 0
    for row in body:
        check(row.tag == S + 'row', 'E_UNSUPPORTED', '工作表数据含未知节点，无法安全改写。')
        last = int(row.get('r', last + 1))
        r = _moved(sheet, last, True)
        if r is None:
            continue
        row.set('r', text_type(r))
        if sheet._shifts:
            row.attrib.pop('spans', None)
        rows[r] = row
        old_col = 0
        for node in row.findall(S + 'c'):
            old_col = parse_cell(node.get('r'))[1] if node.get('r') else old_col + 1
            c = _moved(sheet, old_col, False)
            if c is None:
                row.remove(node)
                continue
            node.set('r', coordinate(r, c))
            if (r, c) in changed:
                cells[r, c] = node
            if sheet._book._invalidate and (node.find(S + 'f') is not None or
                                           sheet._stale_array_result(r, c)):
                for child in list(node):
                    if child.tag in (S + 'v', S + 'is'):
                        node.remove(child)
                node.attrib.pop('t', None)
    return rows, cells


def _patch(output, sheet, path, drawing_id):
    root, ns = output.source.xml(path)
    body = root.find(S + 'sheetData')
    edited = set(sheet._edited)
    if 'dates' in sheet._dirty:
        for row, data in sheet._rows.items():
            edited.update((row, c) for c, value in data.items() if kind(value) == 'date')
    rows, cells = _template_rows(sheet, body, edited | sheet._restyled)
    changed_rows = set()
    for r in set(sheet._widths) - set(rows):
        rows[r] = ET.Element(S + 'row', r=text_type(r))
    for point in sorted(edited | sheet._restyled):
        r, c = point
        old = cells.get(point)
        new = _cell(output, sheet, point, sheet._rows.get(r, {}).get(c), sheet._styles.get(point, 0),
                    old, restyle=old is not None and point not in edited)
        if old is None:
            rows[r].append(new)
            changed_rows.add(r)
    if 'rows' in sheet._dirty:
        for r in set(sheet.row_dimensions.data) | set(rows):
            if r not in rows:
                rows[r] = ET.Element(S + 'row', r=text_type(r))
            _dimensions(rows[r], sheet.row_dimensions.data.get(r, {}), True)
    for r in changed_rows:
        row = rows[r]
        row.attrib.pop('spans', None)
        row[:] = sorted(row, key=lambda n: parse_cell(n.get('r'))[1] if n.tag == S + 'c' else 16385)
    body[:] = [rows[i] for i in sorted(rows)]
    _layout(root, sheet, drawing_id, False)
    output.put(path, serialize(root, ns, path))


def write_sheet(output, sheet, path, drawing_id):
    if output.source and sheet.id in output.source.sheets:
        if sheet._dirty or (sheet._book._invalidate and sheet._formulas):
            _patch(output, sheet, path, drawing_id)
    else:
        _fresh(output, sheet, path, drawing_id)
