# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import math
import re
import tempfile
from array import array

from ...compat import range_iter, utf16_length, utf8, text_type
from ...core.coordinates import Range, parse_cell, coordinate
from ...core.dates import parse_iso, date_kind, from_serial
from ...core.layout import contains
from ...core.model import Worksheet
from ...core.values import ErrorValue, Formula
from ...errors import LiteExcelError, check
from ...formulas import translate
from ..excel import StreamRow, validate_merges
from .drawings import load_images
from .package import Package, parsing
from .styles import load_styles
from .xmlio import S, R, A, boolean, string_value, decode_text


class Strings(object):
    """A seekable shared-string index. Only offsets are held for large tables."""
    def __init__(self):
        self.offsets = array(str('L'), [0])
        self.file = tempfile.SpooledTemporaryFile(max_size=4 * 1024 * 1024, mode='w+b')

    def load(self, package):
        for node, parent in package.events(package.shared):
            if parent is None:
                check(node.tag == S + 'sst', 'E_CORRUPT', '共享字符串根节点无效。')
            elif node.tag == S + 'si' and parent.tag == S + 'sst':
                check(len(self.offsets) <= package.limits.max_shared_strings, 'E_LIMIT', '共享字符串数量过多。')
                if node.find(S + 'r') is not None:
                    package.protected.add(package.shared)
                value = string_value(node)
                data = utf8(value)
                check(len(data) <= package.limits.max_field_bytes and utf16_length(value) <= 32767,
                      'E_LIMIT', '共享字符串过长。')
                self.file.write(data)
                self.offsets.append(self.file.tell())
                parent.remove(node)

    def __getitem__(self, index):
        check(0 <= index < len(self.offsets) - 1, 'E_CORRUPT', '共享字符串索引越界。')
        begin, end = self.offsets[index:index + 2]
        self.file.seek(begin)
        return self.file.read(end - begin).decode('utf-8')

    def close(self):
        self.file.close()


def _value(node, style, book, point, sheet, metadata):
    raw = node.findtext(S + 'v')
    t = node.get('t', 'n')
    check(t in ('inlineStr', 'n', 's', 'b', 'e', 'str', 'd'), 'E_CORRUPT', '单元格类型无效。')
    if t == 'inlineStr':
        inline = node.find(S + 'is')
        if inline is None:
            return ''
        if metadata and inline.find(S + 'r') is not None:
            book._package.rebuild_risks.add(book._package.sheets[sheet.id])
        return string_value(inline)
    if t == 's':
        check(raw and book._package.strings is not None, 'E_CORRUPT', '缺失共享字符串或索引。')
        return book._package.strings[int(raw)]
    if raw is None or (not raw and t != 'str'):
        return None
    if t == 'b':
        return boolean(raw)
    if t == 'e':
        return ErrorValue(raw)
    if t == 'str':
        return decode_text(raw)
    if t == 'd':
        return parse_iso(raw)
    check(t == 'n' and len(raw) < 100 and re.match(r'^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$', raw.strip()),
          'E_CORRUPT', '数值型单元格内容无效。')
    number = float(raw) if any(c in raw for c in '.Ee') else int(raw)
    check(not math.isinf(number) and not math.isnan(number), 'E_CORRUPT', '需要有限数值。')
    mode = date_kind(book.styles[style].number_format)
    if mode and metadata and not book.read_only:
        sheet._serials[point] = raw
    return from_serial(number, book.date_system, mode)


def _formula(node, value, point, sheet, masters, metadata):
    t = node.get('t', 'normal')
    body = node.text
    if t == 'shared':
        key = int(node.attrib['si'])
        if body:
            region = Range.from_a1(node.attrib['ref'])
            check(key not in masters and key >= 0 and contains(region, *point),
                  'E_CORRUPT', '共享公式主格无效或重复。')
            masters[key] = (point, body, region)
            if metadata:
                sheet._bounds(region.r2, region.c2)
                sheet._groups.append(region)
        else:
            master, expr, region = masters[key]
            check(region.r1 <= point[0] <= region.r2 and region.c1 <= point[1] <= region.c2,
                  'E_CORRUPT', '共享公式从格超出范围。')
            body = translate(expr, copy=(point[0] - master[0], point[1] - master[1]))
    elif t == 'array':
        if metadata:
            region = Range.from_a1(node.attrib['ref'])
            sheet._bounds(region.r2, region.c2)
            check(region[:2] == point, 'E_CORRUPT', '数组公式主格必须在区域左上角。')
            sheet._groups.append(region)
            sheet._arrays.append(region)
    else:
        check(t == 'normal', 'E_UNSUPPORTED', '暂不支持此类公式。')
    check(body and utf16_length(body) <= 8192, 'E_CORRUPT', '缺少公式文本或公式过长。')
    if metadata:
        sheet._formulas += 1
    return Formula('=' + body, value, 'absent' if value is None else 'source')


def _dimension(node, field):
    result = {}
    name = 'ht' if field == 'height' else 'width'
    if node.get(name) is not None:
        size = float(node.get(name))
        check(0 <= size <= (409.5 if field == 'height' else 255), 'E_CORRUPT', '无效行列尺寸。')
        result[field] = size
    if node.get('hidden') is not None:
        result['hidden'] = boolean(node.get('hidden'))
    return result


def _rows(sheet, metadata):
    book = sheet._book
    pkg = book._package
    part = pkg.sheets[sheet.id]
    previous = count = 0
    masters = {}
    has_data = False
    with parsing(part):
        for node, parent in pkg.events(part):
            if parent is None:
                check(node.tag == S + 'worksheet' and has_data, 'E_CORRUPT', '缺失工作表数据。')
                continue
            if node.tag == S + 'row' and parent.tag == S + 'sheetData':
                row = int(node.get('r', previous + 1))
                check(row > previous, 'E_CORRUPT', '工作表行号重复或乱序。')
                sheet._bounds(row, 1)
                check(row <= 1048576, 'E_LIMIT', '超出 XLSX 行数限制。')
                if metadata:
                    dim = _dimension(node, 'height')
                    if node.get('s') is not None:
                        check(0 <= int(node.get('s')) < len(book.styles), 'E_CORRUPT', '行样式索引越界。')
                    if any(node.get(k) not in (None, '0', 'false') for k in ('s', 'outlineLevel', 'collapsed')):
                        pkg.rebuild_risks.add(part)
                    if dim:
                        sheet.row_dimensions.data[row] = dim
                cells, styles = {}, {}
                col = row_bytes = 0
                for item in node.findall(S + 'c'):
                    ref = item.get('r')
                    r, c = parse_cell(ref) if ref else (row, col + 1)
                    check(r == row and c > col and c <= 16384, 'E_CORRUPT', '单元格坐标无效。',
                          sheet=sheet.title, cell=ref)
                    sheet._bounds(r, c)
                    col = c
                    style = int(item.get('s', 0))
                    check(0 <= style < len(book.styles), 'E_CORRUPT', '样式索引越界。', sheet=sheet.title, cell=ref)
                    if style:
                        styles[c] = style
                    try:
                        value = _value(item, style, book, (r, c), sheet, metadata)
                        if isinstance(value, text_type):
                            size = len(utf8(value))
                            check(size <= book.limits.max_field_bytes and utf16_length(value) <= 32767,
                                  'E_LIMIT', '单元格文本过长。')
                            row_bytes += size
                        formula = item.find(S + 'f')
                        if formula is not None:
                            value = _formula(formula, value, (r, c), sheet, masters, metadata)
                            size = len(utf8(value.text))
                            check(size <= book.limits.max_field_bytes, 'E_LIMIT', '公式文本过长。')
                            row_bytes += size
                        check(row_bytes <= book.limits.max_row_bytes, 'E_LIMIT', '工作表行文本超过限额。')
                        if value is not None:
                            cells[c] = value
                    except LiteExcelError as exc:
                        exc.sheet, exc.cell = sheet.title, coordinate(r, c)
                        raise
                parent.remove(node)
                count += col
                sheet._check_count(count)
                if metadata:
                    sheet._height = row
                    sheet._styled_count += len(styles)
                    sheet._stream_width = max(sheet._stream_width, col)
                    if not book.read_only:
                        sheet._widths[row] = col
                        sheet._count = count
                        if cells:
                            sheet._rows[row] = cells
                        for key, index in styles.items():
                            sheet._styles[row, key] = index
                else:
                    for _ in range_iter(previous + 1, row):
                        yield []
                    values = StreamRow(cells.get(i) for i in range_iter(1, col + 1))
                    values.styles = styles
                    yield values
                previous = row
            elif node.tag == S + 'sheetData':
                check(not has_data, 'E_CORRUPT', '重复的 sheetData。')
                has_data = True
            elif metadata and node.tag == S + 'sheetFormatPr' and node.get('defaultColWidth') is not None:
                width = float(node.get('defaultColWidth'))
                check(0 <= width <= 255, 'E_CORRUPT', '默认列宽无效。')
                if width:
                    sheet.column_dimensions.defaults['width'] = width
            elif metadata and node.tag == S + 'col' and parent.tag == S + 'cols':
                first, end = int(node.attrib['min']), int(node.attrib['max'])
                check(1 <= first <= end <= 16384, 'E_CORRUPT', '列范围无效。')
                sheet._bounds(1, end)
                if node.get('style') is not None:
                    check(0 <= int(node.get('style')) < len(book.styles), 'E_CORRUPT', '列样式索引越界。')
                if any(node.get(k) not in (None, '0', 'false') for k in ('style', 'outlineLevel', 'collapsed')):
                    pkg.rebuild_risks.add(part)
                attrs = _dimension(node, 'width')
                for i in range_iter(first, end + 1):
                    sheet.column_dimensions.data[i] = attrs.copy()
            elif metadata and node.tag == S + 'mergeCell':
                region = Range.from_a1(node.attrib['ref'])
                sheet._bounds(region.r2, region.c2)
                sheet._merges.append(region)
            elif metadata and node.tag == S + 'drawing':
                path = pkg.target(part, node.attrib[R + 'id'], 'drawing')
                check(sheet.id not in pkg.drawings and path not in pkg.drawings.values(),
                      'E_CORRUPT', '工作表绘图关系重复。')
                pkg.drawings[sheet.id] = path
                load_images(sheet, pkg, path)
            elif metadata and node.tag in (S + 'pane', S + 'extLst'):
                pkg.protected.add(part)
            elif metadata and node.tag == S + 'headerFooter' and any(child.text for child in node):
                pkg.rebuild_risks.add(part)
            elif metadata and parent.tag == S + 'worksheet' and node.tag not in (
                    S + 'sheetPr', S + 'dimension', S + 'sheetViews', S + 'sheetFormatPr',
                    S + 'cols', S + 'mergeCells', S + 'pageMargins', S + 'pageSetup', S + 'printOptions',
                    S + 'headerFooter'):
                pkg.protected.add(part)
    if metadata and sheet._merges:
        validate_merges(sheet, 1048576, 16384)
    if not metadata:
        for _ in range_iter(previous + 1, sheet.max_row + 1):
            yield []


def read(book, source, options, read_only):
    pkg = book._package = Package(source, book.limits)
    with parsing(pkg.workbook):
        root, _ = pkg.xml(pkg.workbook)
        check(root.tag == S + 'workbook', 'E_FORMAT', '需要 Transitional 工作簿。')
        props = root.find(S + 'workbookPr')
        if props is not None and boolean(props.get('date1904', '0')):
            book._date_system = 1904
        if pkg.theme:
            theme, _ = pkg.xml(pkg.theme)
            scheme = theme.find(A + 'themeElements/' + A + 'clrScheme')
            if scheme is not None:
                names = ('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3',
                         'accent4', 'accent5', 'accent6', 'hlink', 'folHlink')
                for i, name in enumerate(names):
                    entry = scheme.find(A + name)
                    if entry is not None and len(entry):
                        node = entry[0]
                        rgb = node.get('val') if node.tag == A + 'srgbClr' else node.get('lastClr')
                        if rgb and re.match(r'^[a-fA-F0-9]{6}\Z', rgb):
                            book._theme_colors[i] = rgb.upper()
        if pkg.styles:
            with parsing(pkg.styles):
                book.styles = load_styles(pkg)
        if pkg.shared:
            pkg.strings = Strings()
            pkg.strings.load(pkg)
        book._sheets = []
        for node in root.findall(S + 'sheets/' + S + 'sheet'):
            title = book._validated_title(decode_text(node.attrib['name']))
            key = int(node.attrib['sheetId'])
            path = pkg.target(pkg.workbook, node.attrib[R + 'id'], 'worksheet')
            check(0 < key <= 0xffffffff and key not in pkg.sheets and path not in pkg.sheets.values(),
                  'E_CORRUPT', '工作表 ID 或路径冲突。')
            pkg.sheets[key] = path
            sheet = Worksheet(book, title, key)
            sheet._state = node.get('state', 'visible')
            check(sheet._state in ('visible', 'hidden', 'veryHidden'), 'E_CORRUPT', '工作表状态无效。')
            book._sheets.append(sheet)
        check(any(s._state == 'visible' for s in book.sheets), 'E_CORRUPT', '缺少可见工作表。')
        view = root.find(S + 'bookViews/' + S + 'workbookView')
        index = int(view.get('activeTab', 0)) if view is not None else 0
        check(0 <= index < len(book.sheets), 'E_CORRUPT', '活动工作表索引无效。')
        active = book.sheets[index]
        if active._state != 'visible':
            active = next(ws for ws in book.sheets if ws._state == 'visible')
        book._active_id = active.id
        for item in root.findall(S + 'definedNames/' + S + 'definedName'):
            local = item.get('localSheetId')
            check(local is None or 0 <= int(local) < len(book.sheets), 'E_CORRUPT', '定义名称的工作表越界。')
            owner = None if local is None else book.sheets[int(local)].title
            book._names.append((item.attrib['name'], owner, item.text or ''))
        for ws in book.sheets:
            for _ in _rows(ws, True):
                pass
            if read_only:
                ws._stream_rows = lambda ws=ws: _rows(ws, False)
        pkg.check_remaining()
        pkg.images.clear()
        book._structural_risks.update(pkg.protected - {pkg.shared, pkg.styles})
