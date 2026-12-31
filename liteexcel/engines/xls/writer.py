# -*- coding: utf-8 -*-
"""Two-pass BIFF8 writer: stage row blocks, finalize globals, then fix absolute offsets."""
from __future__ import absolute_import, division, print_function, unicode_literals

import struct
import tempfile
from contextlib import closing

from ...compat import integer_types, range_iter, text_type, utf8
from ...core.coordinates import coordinate
from ...core.dates import date_format, date_kind, to_serial
from ...core.layout import shifted_index
from ...core.model import Workbook
from ...core.values import kind
from ...errors import LiteExcelError, check
from ...storage import Source
from ..excel import iter_sheet_rows, copy_stream, verify_output
from .ole import write_compound
from .reader import read
from .records import (Records, BOUNDSHEET, INDEX, DBCELL, ROW, COLINFO, MERGES, DIMENSIONS, EOF,
                      NUMBER, BOOLERR, LABELSST, BLANK, STATES, ERRORS, bof, record, packed,
                      string, u16, u32)
from .strings import StringWriter
from .styles import StyleWriter

_ERR = {name: code for code, name in ERRORS.items()}
_EXCEL_CLSID = b'\x10\x08\x02\x00\x00\x00\x00\x00\xc0\x00\x00\x00\x00\x00\x00\x46'


def _settings(saved, defaults):
    for code, default in defaults:
        value = saved.get(code, default)
        if value is not None:
            yield record(code, struct.pack('<H', value) if isinstance(value, int) else value)


def _limit(row, col, ws):
    if row > 65536 or col > 256:
        raise LiteExcelError('E_LIMIT', 'XLS 每表最多 65536 行、256 列。',
                             sheet=ws.title, cell=coordinate(row, col))


def _preflight(book, source, plan, strict):
    check(len(book.sheets) <= min(4112, book.limits.max_parts), 'E_LIMIT', 'XLS 工作表数量超限。')
    for ws in book.sheets:
        if ws.max_row and ws.max_row > 65536:
            rows = [r for r in ws._widths if r > 65536]
            if rows:
                row = min(rows)
                cols = [c for r, c in ws._styles if r == row]
                _limit(row, min(ws._rows.get(row) or cols or [1]), ws)
        if ws.max_column and ws.max_column > 256:
            for row, width in sorted(ws._widths.items()):
                if width > 256:
                    cols = [c for c in ws._rows.get(row, {}) if c > 256]
                    cols.extend(c for r, c in ws._styles if r == row and c > 256)
                    _limit(row, min(cols) if cols else 257, ws)
        for region in ws._merges:
            _limit(region.r2, region.c2, ws)
        for row in ws.row_dimensions.data:
            _limit(row, 1, ws)
        for col in ws.column_dimensions.data:
            _limit(1, col, ws)
        if ws._formulas:
            address = next((coordinate(r, c) for r, row in ws._rows.items()
                            for c, v in row.items() if kind(v) == 'formula'), None)
            raise LiteExcelError('E_UNSUPPORTED', 'XLS 公式写入暂未支持。', sheet=ws.title, cell=address)
        if ws.images:
            raise LiteExcelError('E_UNSUPPORTED', 'XLS 图片写入暂未支持。',
                                 sheet=ws.title, cell=ws.images[0].anchor)
    check(not book.defined_names, 'E_LOSS', 'XLS 暂不能重建定义名称。')
    if source and source.unknown:
        label, offset, sheet = source.unknown
        raise LiteExcelError('E_UNSUPPORTED', '无法安全更新该 BIFF 记录的依赖。',
                             part=label, offset=offset, sheet=sheet)
    if book._package and not source:
        risks = book._package.protected | book._package.rebuild_risks
        check(not risks or not strict, 'E_LOSS', 'XLS 无法无损重建源文件中的扩展或格式。',
              part=next(iter(risks), None))
        if risks:
            plan.actions.append('drop')
            plan.record('dropped_template_parts', len(risks))
            plan.warn('W_TEMPLATE_LOSS', '重建仅保留公共模型可表示的对象。')


def _rich_strings(ws, source):
    """Remap source formatting runs across successful structural edits."""
    if source is None:
        return {}
    result = {}
    for (r, c), index in source.rich_cells.get(ws.id, {}).items():
        for rows, start, count, delete in ws._shifts:
            if rows:
                r = shifted_index(r, start, count, delete)
            else:
                c = shifted_index(c, start, count, delete)
            if r is None or c is None:
                break
        else:
            if (r, c) not in ws._edited:
                result[r, c] = source.strings.rich[index]
    return result


def _cell(ws, row, col, value, style, styles, strings, rich):
    name = kind(value)
    point = (row, col)
    try:
        date_code = None
        if name == 'date' and point not in ws._explicit_formats:
            if not date_kind(ws._book.styles[style].number_format):
                date_code = date_format(value)
        xf = styles.index(style, date_code)
        head = struct.pack('<3H', row - 1, col - 1, xf)
        if name == 'blank':
            return record(BLANK, head)
        if name == 'text':
            return record(LABELSST, head + struct.pack('<I', strings.intern(value, rich.get(point))))
        if name == 'boolean':
            return record(BOOLERR, head + struct.pack('<BB', int(value), 0))
        if name == 'error':
            check(value.code in _ERR, 'E_UNSUPPORTED', 'BIFF8 不支持该错误值。')
            return record(BOOLERR, head + struct.pack('<BB', _ERR[value.code], 1))
        if name == 'date':
            original = ws._serials.get(point)
            value = float(original) if original is not None else to_serial(value, ws._book.date_system)
        else:
            check(name == 'number', 'E_UNSUPPORTED', '不支持该 XLS 单元格类型。')
            if isinstance(value, integer_types):
                check(abs(value) <= 999999999999999, 'E_LOSS', '超过 Excel 可靠精度的整数请保存为文本。')
        return record(NUMBER, head + struct.pack('<d', value))
    except LiteExcelError as error:
        error.sheet, error.cell = ws.title, coordinate(row, col)
        raise


def _columns(ws, plan, default):
    result = []
    table = ws.column_dimensions
    keys = range_iter(1, 258) if table.defaults else sorted(table.data)
    for col in keys:
        dims = dict(table.defaults)
        dims.update(table.data.get(col, {}))
        width = dims.get('width', default)
        units = int(round(width * 256))
        check(0 <= units <= 65535, 'E_LIMIT', 'XLS 列宽超限。', sheet=ws.title, cell=coordinate(1, col))
        if units / 256 != width:
            plan.record('rounded_column_width', cell=coordinate(1, col))
        flags = int(dims.get('hidden', False)) | (2 if 'width' in dims else 0)
        if result and result[-1][1] == col - 2 and result[-1][2:] == [units, flags]:
            result[-1][1] += 1
        else:
            result.append([col - 1, col - 1, units, flags])
    return b''.join(packed(COLINFO, '6H', lo, hi, width, 15, flags, 0) for lo, hi, width, flags in result)


def _row(ws, row, cols, plan):
    attributes = ws.row_dimensions.data.get(row, {})
    flags = 0x100 | (32 if attributes.get('hidden') else 0)
    height = 300
    if 'height' in attributes:
        flags |= 64
        height = int(round(attributes['height'] * 20))
        check(2 <= height <= 8192, 'E_LIMIT', 'XLS 行高超出可表示范围。',
              sheet=ws.title, cell=coordinate(row, 1))
        if height / 20 != attributes['height']:
            plan.record('rounded_row_height', cell=coordinate(row, 1))
    return packed(ROW, '8H', row - 1, cols[0] - 1 if cols else 0, cols[-1] if cols else 0,
                  height, 0, 0, flags, 15)


class SheetBlock(object):
    """Pass one writes at most 32 rows of cells at a time into a common scratch stream."""
    def __init__(self, sheet, stage, styles, strings, plan, source):
        self.sheet = sheet
        self.saved = source.sheet_settings.get(sheet.id, {}) if source else {}
        self.begin = stage.tell()
        self.dbcells = []
        self.first = self.last = self.left = self.right = 0
        block = []
        rich = _rich_strings(sheet, source)
        for row, values, style_ids in iter_sheet_rows(sheet):
            columns = set(values) | set(style_ids)
            width = sheet._widths.get(row, 0)
            if width:
                columns.add(width)  # Retain an explicitly blank last field, even without an XF.
            cols = sorted(columns)
            _limit(row, cols[-1] if cols else 1, sheet)
            if not self.last:
                self.first = row - 1
            self.last = row
            if cols:
                self.left = min(self.left, cols[0] - 1) if self.right else cols[0] - 1
                self.right = max(self.right, cols[-1])
            while row - 1 >= self.first + 32 * (len(self.dbcells) + 1):
                self._flush(stage, block)
                block = []
            cells, text_size = [], 0
            for c in cols:
                value = values.get(c)
                if isinstance(value, text_type):
                    text_size += len(utf8(value))
                    check(text_size <= sheet._book.limits.max_row_bytes, 'E_LIMIT', 'XLS 行文本超过限额。',
                          sheet=sheet.title, cell=coordinate(row, c))
                cells.append(_cell(sheet, row, c, value, style_ids.get(c, 0), styles, strings, rich))
            block.append((_row(sheet, row, cols, plan), b''.join(cells)))
        if block:
            self._flush(stage, block)
        self.end = stage.tell()
        plan.row_count += max(self.last, sheet.max_row or 0)
        self.columns = _columns(sheet, plan, u16(self.saved.get(0x55, b'\x08\x00')))

    def _flush(self, stage, rows):
        start = stage.tell()
        for header, _ in rows:
            stage.write(header)
        origin = start + 20  # rgdb[0] is relative to the end of the first ROW.
        offsets = []
        for _, cells in rows:
            if cells:
                offsets.append(stage.tell() - origin)
                origin = stage.tell()
                stage.write(cells)
        self.dbcells.append(stage.tell() - self.begin)
        stage.write(packed(DBCELL, 'I%dH' % len(offsets), stage.tell() - start if offsets else 0, *offsets))
        check(stage.tell() <= self.sheet._book.limits.max_part_bytes, 'E_LIMIT', 'BIFF 工作表暂存超过限额。')

    def write(self, target, stage):
        saved, sheet = self.saved, self.sheet
        target.write(bof(0x10))
        settings = b''.join(_settings(saved, [
            (0x0d, 1), (0x0c, 100), (0x0f, 1), (0x11, 0), (0x10, struct.pack('<d', 0.001)),
            (0x5f, 1), (0x2a, 0), (0x2b, 0), (0x82, 1), (0x80, b'\x00' * 8),
            (0x225, struct.pack('<HH', 0, 300)), (0x81, 0x04c1), (0x1b, None), (0x1a, None),
            (0x14, b''), (0x15, b''), (0x83, 0), (0x84, 0), (0x26, None), (0x27, None),
            (0x28, None), (0x29, None), (0x4d, None), (0xa1, struct.pack('<8HddH', 9, 100, 1, 1, 1, 0x83,
                                                        300, 300, 0.3, 0.3, 1)),
            (0x12, None), (0xdd, None), (0x63, None), (0x13, None), (0x19, None)]))
        columns = record(0x55, saved.get(0x55, struct.pack('<H', 8))) + self.columns
        dims = packed(DIMENSIONS, 'IIHHH', self.first, self.last, self.left, self.right or int(bool(self.last)), 0)
        defcol = target.tell() + 20 + 4 * len(self.dbcells) + len(settings)
        row_start = defcol + len(columns) + len(dims)
        index = struct.pack('<4I', 0, self.first, self.last, defcol)
        index += b''.join(struct.pack('<I', row_start + off) for off in self.dbcells)
        target.write(record(INDEX, index) + settings + columns + dims)
        stage.seek(self.begin)
        while stage.tell() < self.end:
            data = stage.read(min(65536, self.end - stage.tell()))
            check(data, 'E_IO', '工作表暂存已截断。')
            target.write(data)
        if 0xec in saved:
            target.write(record(0xec, saved[0xec]))
        window = saved.get(0x23e, struct.pack('<9H', 0xb6, 0, 0, 64, 0, 0, 0, 0, 0))
        flags = u16(window) & ~0x600
        if sheet is sheet._book.active:
            flags |= 0x600
        target.write(record(0x23e, struct.pack('<H', flags) + window[2:]))
        for raw in _settings(saved, [(0xa0, None), (0x1d, struct.pack('<B6HBB', 3, 0, 0, 0, 1, 0, 0, 0, 0)),
                                     (0x99, None)]):
            target.write(raw)
        for i in range_iter(0, len(sheet._merges), 1026):
            group = sheet._merges[i:i + 1026]
            refs = b''.join(struct.pack('<4H', a - 1, b - 1, c - 1, d - 1) for a, c, b, d in group)
            target.write(record(MERGES, struct.pack('<H', len(group)) + refs))
        for raw in _settings(saved, [(0xef, None), (0x862, None), (0x867, None)]):
            target.write(raw)
        target.write(record(EOF))


class PreservedSheet(object):
    """Keep untouched BIFF records, remapping only SST and absolute stream pointers."""
    def __init__(self, sheet, source, strings, plan):
        self.sheet, self.source = sheet, source
        self.start = source.bounds[sheet.id][0]
        self.end = source.ends[sheet.id]
        self.strings = {}
        plan.row_count += sheet.max_row
        for code, data in self._records():
            if code == LABELSST:
                old = u32(data, 6)
                if old not in self.strings:
                    self.strings[old] = strings.intern(source.strings[old], source.strings.rich.get(old))
                else:
                    strings.repeat(self.strings[old])

    def _records(self):
        cursor = Records(self.source, self.start, self.end, self.sheet.title, count=False)
        while cursor.pos < self.end:
            yield cursor.next()

    def write(self, target, stage):
        delta = target.tell() - self.start
        for code, data in self._records():
            if code == LABELSST:
                data = data[:6] + struct.pack('<I', self.strings[u32(data, 6)])
            elif code == INDEX and delta:
                locations = [u32(data, i) for i in range_iter(12, len(data), 4)]
                data = data[:12] + b''.join(struct.pack('<I', pos + delta if pos else 0) for pos in locations)
            target.write(record(code, data))


def _globals(book, target, styles, strings, saved):
    target.write(bof(5))
    count = len(book.sheets)
    tabs = saved.get(0x13d, b'')
    if len(tabs) != count * 2:
        previous = set(struct.unpack('<%dH' % (len(tabs) // 2), tabs))
        new = (n for n in range_iter(1, 65536) if n not in previous)
        tabs += b''.join(struct.pack('<H', next(new)) for _ in range_iter(count - len(previous)))
    window = saved.get(0x3d, struct.pack('<9H', 0, 0, 16000, 9000, 0x38, 0, 0, 1, 600))
    window = window[:10] + struct.pack('<3H', book.sheets.index(book.active), 0, 1) + window[16:]
    settings = dict(saved)
    settings.update({0x13d: tabs, 0x3d: window})
    for raw in _settings(settings, [
            (0xe1, 1200), (0xc1, 0), (0xe2, b''), (0x5c, string('').ljust(112, b' ')),
            (0x42, 1200), (0x161, 0), (0x1c0, None), (0x13d, tabs), (0x9c, None),
            (0x19, 0), (0x12, 0), (0x63, None), (0x13, 0), (0x1af, 0), (0x1bc, 0), (0x3d, window),
            (0x40, 0), (0x8d, 0), (0x22, int(book.date_system == 1904)), (0x0e, 1), (0x1b7, 0), (0xda, 0)]):
        target.write(raw)
    styles.write(target)
    target.write(record(0x160, settings.get(0x160, b'\x01\x00')))
    offsets = []
    for sheet in book.sheets:
        offsets.append(target.tell() + 4)
        target.write(record(BOUNDSHEET, struct.pack('<IBB', 0, STATES.index(sheet._state), 0)
                            + string(sheet.title, short=True)))
    for raw in _settings(saved, [(0x8c, struct.pack('<HH', 1, 1)), (0x1c1, None), (0xeb, None)]):
        target.write(raw)
    strings.write(target)
    if 0x863 in saved:
        target.write(record(0x863, saved[0x863]))
    target.write(record(EOF))
    return offsets


def _build(book, plan, source, target):
    styles = StyleWriter(book, source.styles if source else None, plan)
    with tempfile.TemporaryFile(mode='w+b') as stage, closing(StringWriter(book.limits)) as strings:
        blocks = []
        for ws in book.sheets:
            if source and ws.id in source.bounds and not ws._dirty:
                blocks.append(PreservedSheet(ws, source, strings, plan))
                plan.record('preserved_sheets')
            else:
                blocks.append(SheetBlock(ws, stage, styles, strings, plan, source))
        offsets = _globals(book, target, styles, strings, source.settings if source else {})
        for offset, block in zip(offsets, blocks):
            position = target.tell()
            target.seek(offset)
            target.write(struct.pack('<I', position))
            target.seek(position)
            block.write(target, stage)
            check(target.tell() <= book.limits.max_part_bytes, 'E_LIMIT', 'Workbook 流超过限额。')
    # Four bytes per header gives a cheap upper bound in the common case. With
    # tight budgets, count the exact records after all CONTINUE splits and fixups.
    size = target.tell()
    if size // 4 > book.limits.max_biff_records:
        position = count = 0
        while position < size:
            target.seek(position)
            header = target.read(4)
            check(len(header) == 4, 'E_IO', '工作簿暂存记录截断。')
            position += 4 + u16(header, 2)
            count += 1
            check(count <= book.limits.max_biff_records, 'E_LIMIT', 'BIFF8 记录数超过限额。')


def prepare(book, plan, strict):
    source = book._package if plan.mode == 'preserve' else None
    plan.sheet_count = len(book.sheets)
    archive = tempfile.TemporaryFile(mode='w+b')
    streams = {}
    try:
        if source and not book.revision:
            source.file.seek(0)
            copy_stream(source.file, archive, book.limits.max_output_bytes)
            plan.row_count = sum(s.max_row for s in book.sheets)
            plan.actions.append('copy')
        else:
            _preflight(book, source, plan, strict)
            name = source.name if source else 'Workbook'
            streams[name] = tempfile.TemporaryFile(mode='w+b')
            _build(book, plan, source, streams[name])
            plan.actions.append('rewrite')
            if source:
                for other in source.container.streams:
                    if other != name:
                        streams[other] = tempfile.TemporaryFile(mode='w+b')
                        source.container.extract(other, streams[other])
                if len(streams) > 1 or plan.changes.get('preserved_sheets'):
                    plan.actions.append('copy')
            write_compound(archive, streams, book.limits, source.container.clsid if source else _EXCEL_CLSID)
        plan.byte_count = archive.tell()
        return archive
    except BaseException:
        archive.close()
        raise
    finally:
        for item in streams.values():
            item.close()


def validate(path, book, archive):
    verify_output(path, archive)
    with Workbook(limits=book.limits) as other:
        other._source_format = 'xls'
        other._read_only = True
        source = Source(archive if path is None else path, path, book.limits.max_output_bytes)
        other._source = source
        read(other, source, None, True)
        check(other.sheet_names == book.sheet_names and other.active.title == book.active.title
              and other.date_system == book.date_system, 'E_CORRUPT', 'XLS 工作簿清单校验失败。')
        for actual, expected in zip(other.sheets, book.sheets):
            check(actual.merged_cells == expected.merged_cells and actual._state == expected._state,
                  'E_CORRUPT', 'XLS 合并区或工作表状态校验失败。', sheet=expected.title)
        return source.version, source.digest
