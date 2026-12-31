# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import math
import struct
import tempfile

from ...compat import range_iter, utf8
from ...core.coordinates import Range, coordinate
from ...core.dates import from_serial
from ...core.model import Worksheet
from ...core.values import ErrorValue, field_text
from ...errors import LiteExcelError, check
from ..excel import StreamRow, copy_stream, validate_merges
from .ole import CompoundFile
from .records import (Records, BOUNDSHEET, SST, CONTINUE, EXTSST, FONT, FORMAT, XF, STYLE, PALETTE,
                      ROW, INDEX, DBCELL, COLINFO, DIMENSIONS, MERGES, CELLS, NUMBER, RK,
                      MULRK, BOOLERR, MULBLANK, LABELSST, LABEL, ERRORS, STATES, u16, u32, parse_string)
from .strings import SharedStrings
from .styles import StyleTable


# Settings with no stream offsets or cell dependencies can be carried through a rewrite.
_GLOBAL = frozenset((0xe1, 0xc1, 0xe2, 0x5c, 0x42, 0x161, 0x1c0, 0x13d, 0x9c,
                     0x19, 0x12, 0x13, 0x63, 0x1af, 0x1bc, 0x40, 0x8d, 0x0e,
                     0x1b7, 0xda, 0x160, 0x8c, 0x1c1, 0x863))
_SHEET = frozenset((0x0d, 0x0c, 0x0f, 0x11, 0x10, 0x5f, 0x2a, 0x2b, 0x82, 0x80, 0x225, 0x1a, 0x1b,
                    0x81, 0x14, 0x15, 0x83, 0x84, 0x26, 0x27, 0x28, 0x29, 0xa1, 0x12,
                    0xdd, 0x19, 0x63, 0x13, 0x55, 0x99, 0x23e, 0x1d, 0x867, 0x862, 0xa0, 0x4d, 0xef))
_STREAMS = ('\x01CompObj', '\x01Ole', '\x05SummaryInformation', '\x05DocumentSummaryInformation')


class Package(object):
    def __init__(self, source, limits):
        self.limits = limits
        self.file = tempfile.TemporaryFile(mode='w+b')
        self.stream = self.strings = None
        self.settings, self.sheet_settings, self.bounds = {}, {}, {}
        self.ends = {}
        self.row_ranges = {}
        self.rich_cells = {}
        self.styles = StyleTable()
        self.record_count = self.label_count = 0
        self.text_bytes = 0
        self.protected, self.rebuild_risks = set(), set()
        self.unknown = None
        try:
            with source.open() as raw:
                copy_stream(raw, self.file, source.maximum)
            source.check_version()
            source.close()
            self.container = CompoundFile(self.file, limits)
            names = self.container.streams
            check(not any(n.lower() in ('encryptedpackage', 'encryptioninfo', '_vba_project', 'vba') for n in names),
                  'E_UNSUPPORTED', '不支持加密或宏工作簿。')
            candidates = [n for n in names if n.lower() in ('workbook', 'book')]
            check(len(candidates) == 1, 'E_FORMAT', 'OLE2 文件没有唯一的 Workbook 或 Book 流。')
            self.name = candidates[0]
            for name in names:
                check(name == self.name or name in _STREAMS, 'E_UNSUPPORTED', '不支持未知的 OLE2 附加流。', part=name)
            self.stream = tempfile.TemporaryFile(mode='w+b')
            self.container.extract(self.name, self.stream)
            self.length = names[self.name][0]
            self.strings = SharedStrings(limits)
        except BaseException:
            self.close()
            raise

    def close(self):
        for obj in (self.strings, self.stream, self.file):
            if obj is not None:
                obj.close()

    def protect(self, code, records):
        label = 'BIFF:0x{0:04X}'.format(code)
        self.protected.add(label)
        if self.unknown is None:
            self.unknown = (label, records.offset, records.sheet)


def _globals(book, pkg):
    records = Records(pkg, 0, pkg.length)
    sheets, seen = [], set()
    active = 0
    sst_offset = None
    with records.location():
        records.begin(5)
        for code, data in records:
            if code == BOUNDSHEET:
                pos, flags, sheet_type = struct.unpack_from('<IBB', data)
                check(sheet_type == 0, 'E_UNSUPPORTED', '不支持图表表、宏表或 VBA 模块。')
                check(pos < pkg.length and pos not in seen and (flags & 3) < 3, 'E_CORRUPT',
                      'BOUNDSHEET 偏移或可见性无效。')
                seen.add(pos)
                name = parse_string(data, 6, True)
                sheets.append((name, pos, STATES[flags & 3]))
                check(len(sheets) <= book.limits.max_parts, 'E_LIMIT', '工作表数量超限。')
            elif code == 0x3d:
                if code in pkg.settings:
                    pkg.protect(code, records)
                else:
                    pkg.settings[code] = data
                    active = u16(data, 10)
            elif code == 0x22:
                check(u16(data) in (0, 1), 'E_CORRUPT', '日期系统无效。')
                book._date_system = 1904 if u16(data) else 1900
            elif code in (FONT, FORMAT, XF, STYLE, PALETTE):
                pkg.styles.add(code, data)
            elif code == SST:
                check(sst_offset is None, 'E_CORRUPT', '重复的共享字符串表。')
                sst_offset = records.offset
                pkg.strings.load(records, data)
                if pkg.strings.rich:
                    pkg.rebuild_risks.add('BIFF:SST.RichText')
            elif code == EXTSST:
                check(len(data) >= 2 and (len(data) - 2) % 8 == 0 and u16(data), 'E_CORRUPT', 'ExtSST 长度无效。')
                for pos in range_iter(2, len(data), 8):
                    absolute, relative = struct.unpack_from('<IH', data, pos)
                    base = absolute - relative
                    check(sst_offset is not None and sst_offset <= base < absolute < records.offset,
                          'E_CORRUPT', 'ExtSST 指针越界。')
                    tag, size = records.at(base)
                    check(tag in (SST, CONTINUE) and 4 <= relative <= size + 1,
                          'E_CORRUPT', 'ExtSST 未指向有效的字符串记录。')
            elif code == 0xeb:
                # Calc emits a drawing group even when there is only the empty
                # patriarch shape. Actual objects are rejected at the sheet boundary.
                check(len(data) >= 8 and u16(data, 2) == 0xf000, 'E_CORRUPT', '绘图组记录无效。')
                if not _empty_drawing_group(data):
                    pkg.protect(code, records)
                pkg.settings[code] = data
            elif code in _GLOBAL:
                if code in pkg.settings:
                    pkg.protect(code, records)
                if code in (0x12, 0x19, 0x1af) and u16(data):
                    pkg.protect(code, records)
                pkg.settings[code] = data
            elif code == 0x18:
                check(not u16(data) & 0x0e, 'E_UNSUPPORTED', '不支持包含宏定义名称的工作簿。')
                pkg.protect(code, records)
            else:
                pkg.protect(code, records)
        check(sheets and any(s[2] == 'visible' for s in sheets) and active < len(sheets),
              'E_CORRUPT', '没有可见工作表或活动表索引越界。')
        check(min(seen) >= records.pos, 'E_CORRUPT', '工作表与全局子流重叠。')
        if min(seen) != records.pos:
            pkg.protect(0, records)
        if 0x13d in pkg.settings:
            tabs = pkg.settings[0x13d]
            check(len(tabs) == 2 * len(sheets) and
                  len(set(struct.unpack('<%dH' % len(sheets), tabs))) == len(sheets),
                  'E_CORRUPT', '工作表标识数量错误或重复。')
        pkg.styles.decode(book)
        order = sorted(seen) + [pkg.length]
        ends = dict(zip(order, order[1:]))
        book._sheets = []
        for i, (name, start, state) in enumerate(sheets, 1):
            try:
                title = book._validated_title(name)
            except LiteExcelError:
                raise LiteExcelError('E_CORRUPT', '工作表名称无效或重复。')
            ws = Worksheet(book, title, i)
            ws._state = state
            book._sheets.append(ws)
            pkg.bounds[i] = (start, ends[start])
            pkg.sheet_settings[i] = {}
            pkg.rich_cells[i] = {}
        selected = book.sheets[active]
        if selected._state != 'visible':
            selected = next(ws for ws in book.sheets if ws._state == 'visible')
        book._active_id = selected.id


def _empty_drawing_group(data):
    # OfficeArtDggContainer with only a drawing inventory, options and colour
    # defaults. Never infer a BLIP store by searching arbitrary payload bytes.
    if u32(data, 4) != len(data) - 8:
        return False
    pos = 8
    while pos + 8 <= len(data):
        if u16(data, pos + 2) not in (0xf006, 0xf00b, 0xf11e):
            return False
        pos += 8 + u32(data, pos + 4)
    return pos == len(data)


def _rk(data, pos):
    raw = u32(data, pos)
    if raw & 2:
        value = struct.unpack_from('<i', data, pos)[0] >> 2
    else:
        value = struct.unpack('<d', struct.pack('<II', 0, raw & 0xfffffffc))[0]
    return value / 100 if raw & 1 else value


def _cells(code, data, package):
    row, first = struct.unpack_from('<HH', data)
    check(first <= 255, 'E_CORRUPT', 'BIFF8 列号越界。')
    if code in (MULRK, MULBLANK):
        end = u16(data, len(data) - 2)
        size = 6 if code == MULRK else 2
        check(first < end <= 255 and len(data) == 6 + size * (end - first + 1),
              'E_CORRUPT', '批量记录首末列与长度不符。')
        for c in range_iter(first, end + 1):
            pos = 4 + size * (c - first)
            yield row + 1, c + 1, u16(data, pos), _rk(data, pos + 2) if code == MULRK else None
        return
    xf = u16(data, 4)
    if code == NUMBER:
        value, = struct.unpack('<6xd', data)
    elif code == RK:
        value = _rk(data, 6)
    elif code == BOOLERR:
        value, is_error = struct.unpack('<6xBB', data)
        check(is_error in (0, 1) and (is_error or value in (0, 1)), 'E_CORRUPT', 'BOOLERR 值错误。')
        value = ErrorValue(ERRORS[value]) if is_error else bool(value)
    elif code == LABELSST:
        index, = struct.unpack('<6xI', data)
        value = package.strings[index]
    elif code == LABEL:
        value = parse_string(data, 6)
    else:
        value = None
    yield row + 1, first + 1, xf, value


def _layout(ws, code, data, pkg, records):
    if code == DIMENSIONS:
        first, last, left, right, _ = struct.unpack('<IIHHH', data)
        check(first <= last <= 65536 and left <= right <= 256, 'E_CORRUPT', 'DIMENSIONS 范围无效。')
    elif code == ROW:
        row, first, last, twips, _, _, flags, xf = struct.unpack('<8H', data)
        check(first <= last <= 256, 'E_CORRUPT', 'ROW 列范围无效。')
        row += 1
        ws._bounds(row, 1)
        if flags & 0x80:
            check((xf & 0xfff) in pkg.styles.lookup, 'E_CORRUPT', 'ROW 格式编号无效。')
        if flags & 0x97:
            pkg.protect(code, records)
        attrs = {}
        if flags & 64:
            check(2 <= (twips & 0x7fff) <= 8192, 'E_CORRUPT', 'ROW 行高无效。')
            attrs['height'] = (twips & 0x7fff) / 20
        if flags & 32:
            attrs['hidden'] = True
        if attrs:
            ws.row_dimensions.data[row] = attrs
        ws._height = max(row, ws._height)
        if not ws._book.read_only:
            ws._widths.setdefault(row, 0)
    elif code == COLINFO:
        first, end, width, xf, flags, _ = struct.unpack('<6H', data)
        check(first <= end <= 256 and xf in pkg.styles.lookup, 'E_CORRUPT', 'COLINFO 范围或格式无效。')
        if xf not in (0, 15) or flags & 0x1700:
            pkg.protect(code, records)
        default = u16(pkg.sheet_settings[ws.id].get(0x55, b'\x08\x00'))
        attrs = {'hidden': bool(flags & 1)}
        if flags & 2 or width != default * 256:
            attrs['width'] = width / 256
        table = ws.column_dimensions
        if end == 256:
            # Col256U=256 supplies the inherited width as well as the last
            # physical columns. Do not materialize a phantom 257th column.
            table.defaults = attrs
            for c in range_iter(1, first + 1):
                table.data.setdefault(c, {'width': default, 'hidden': False})
            for c in list(table.data):
                if table.data[c] == attrs:
                    del table.data[c]
        else:
            for c in range_iter(first + 1, end + 2):
                ws._bounds(1, c)
                table.data[c] = attrs.copy()
    elif code == MERGES:
        n = u16(data)
        check(n <= 1026 and len(data) == 2 + n * 8, 'E_CORRUPT', '合并区域记录长度无效。')
        check(len(ws._merges) + n <= ws._book.limits.max_cells, 'E_LIMIT', '合并区域数量超过限额。')
        for i in range_iter(n):
            a, b, c, d = struct.unpack_from('<4H', data, 2 + i * 8)
            check(a <= b and c <= d < 256, 'E_CORRUPT', '合并范围无效。')
            ws._bounds(b + 1, d + 1)
            ws._merges.append(Range(a + 1, c + 1, b + 1, d + 1))
    elif code == 0xec:
        check(len(data) == 80 and u16(data, 2) == 0xf002 and u32(data, 16) == 1
              and u16(data, 66) == 0xf00a, 'E_UNSUPPORTED', 'XLS 绘图对象暂不支持编辑。')
        pkg.sheet_settings[ws.id][code] = data
    elif code in _SHEET:
        if code == 0x81:
            check(not u16(data) & 16, 'E_UNSUPPORTED', '不支持对话框工作表。')
        if code in (0x1a, 0x1b) and u16(data):
            pkg.protect(code, records)
        if code in (0x12, 0xdd, 0x63) and u16(data):
            pkg.protect(code, records)
        if code == 0xef:
            check(len(data) == 6 + 8 * u16(data, 4), 'E_CORRUPT', '拼音区域长度无效。')
            if u16(data, 4):
                pkg.protect(code, records)
        if code == 0x4d:
            check(len(data) >= 2, 'E_CORRUPT', '打印设置记录截断。')
        if code in pkg.sheet_settings[ws.id]:
            pkg.protect(code, records)
        pkg.sheet_settings[ws.id][code] = data
    else:
        pkg.protect(code, records)


def _replay_order(records):
    """Index contiguous row groups only for producers writing unindexed rows out of order."""
    cursor = Records(records.package, records.start, records.stop, records.sheet, count=False)
    cursor.begin(0x10)
    groups = {}
    for code, data in cursor:
        if code in CELLS:
            row = u16(data)
            if row not in groups:
                groups[row] = [cursor.offset, cursor.pos]
            else:
                groups[row][1] = cursor.pos
    return [groups[r] for r in sorted(groups)]


def _ordered_cells(records, groups):
    for first, end in groups:
        records.pos = first
        while records.pos < end:
            code, data = records.next()
            if code in CELLS:
                yield code, data


def _rows(ws, scan):
    book = ws._book
    pkg = book._package
    start, stop = pkg.bounds[ws.id]
    records = Records(pkg, start, stop, ws.title, scan)
    table = pkg.styles
    previous = last_col = count = row_bytes = 0
    index, dbcells = None, []
    column_offset = None
    dimension_seen = False
    unordered = False
    seen = bytearray(65536) if scan else None
    current = None
    with records.location():
        records.begin(0x10)
        groups = pkg.row_ranges.get(ws.id)
        for code, data in (_ordered_cells(records, groups) if groups else records):
            if code not in CELLS:
                if not scan:
                    continue
                if code in (0x0006, 0x0207, 0x04bc, 0x0221, 0x0236, 0x005d, 0x007f, 0x01b6):
                    ref = coordinate(u16(data) + 1, u16(data, 2) + 1) if code == 6 else None
                    raise LiteExcelError('E_UNSUPPORTED', '暂不支持 XLS 公式、图片或内嵌对象。', cell=ref)
                if code == INDEX:
                    check(index is None and len(data) >= 16 and not len(data) % 4,
                          'E_CORRUPT', 'INDEX 长度或数量无效。')
                    first, end = u32(data, 4), u32(data, 8)
                    check(first <= end <= 65536 and (end - first + 31) // 32 == (len(data) - 16) // 4,
                          'E_CORRUPT', 'INDEX 行块数量与范围不符。')
                    column_offset = u32(data, 12)
                    index = [u32(data, i) for i in range_iter(16, len(data), 4)]
                elif code == DBCELL:
                    check(4 <= len(data) <= 68 and not len(data) % 2 and u32(data) <= records.offset - start,
                          'E_CORRUPT', 'DBCELL 长度或位置无效。')
                    if u32(data):
                        pos = records.offset - u32(data)
                        check(records.at(pos) == (ROW, 16), 'E_CORRUPT', 'DBCELL 没有指向首个 ROW。')
                        pos += 20
                        for off in range_iter(4, len(data), 2):
                            pos += u16(data, off)
                            check(pos == records.offset or (pos < records.offset and records.at(pos)[0] in CELLS),
                                  'E_CORRUPT', 'DBCELL 单元格偏移无效。')
                    dbcells.append(records.offset)
                    check(len(dbcells) <= 2048, 'E_CORRUPT', '工作表行块过多。')
                else:
                    if code == 0x55 and column_offset:
                        check(column_offset == records.offset, 'E_CORRUPT', 'INDEX 默认列宽偏移无效。')
                        column_offset = None
                    if code == DIMENSIONS:
                        check(not dimension_seen, 'E_CORRUPT', 'DIMENSIONS 记录重复。')
                        dimension_seen = True
                    _layout(ws, code, data, pkg, records)
                continue
            if scan and code == LABELSST:
                pkg.label_count += 1
                if pkg.strings.rich and not book.read_only:
                    ident = u32(data, 6)
                    if ident in pkg.strings.rich:
                        pkg.rich_cells[ws.id][u16(data) + 1, u16(data, 2) + 1] = ident
            for row, col, native, value in _cells(code, data, pkg):
                ws._bounds(row, col)
                if row != previous:
                    if scan:
                        check(not seen[row - 1], 'E_CORRUPT', '工作表中同一行的单元格记录不连续。')
                        seen[row - 1] = 1
                        unordered = unordered or row < previous
                    else:
                        if current is not None:
                            yield current
                        for _ in range_iter(previous + 1, row):
                            yield []
                        current = StreamRow()
                        current.styles = {}
                    row_bytes = last_col = 0
                check(col > last_col, 'E_CORRUPT', '单元格列号重复或乱序。')
                count += col - last_col
                ws._check_count(count)
                previous, last_col = row, col
                check(native in table.lookup, 'E_CORRUPT', '单元格 XF 索引无效。')
                style = table.lookup[native]
                if code in (NUMBER, RK, MULRK):
                    check(not math.isinf(value) and not math.isnan(value), 'E_CORRUPT', '数值不是有限数。')
                    if table.dates[style]:
                        if scan and not book.read_only:
                            ws._serials[row, col] = field_text(value)
                        value = from_serial(value, book.date_system, table.dates[style])
                    elif isinstance(value, float) and abs(value) <= 999999999999999 and value.is_integer():
                        value = int(value)
                elif code in (LABELSST, LABEL):
                    size = len(utf8(value))
                    row_bytes += size
                    if scan:
                        pkg.text_bytes += size
                        check(pkg.text_bytes <= book.limits.max_uncompressed_bytes, 'E_LIMIT',
                              'XLS 引用的文本总量超过展开限额。')
                    check(size <= book.limits.max_field_bytes and row_bytes <= book.limits.max_row_bytes,
                          'E_LIMIT', 'XLS 文本超过字段或行限额。')
                if scan:
                    ws._height = max(ws._height, row)
                    ws._stream_width = max(ws._stream_width, col)
                    ws._styled_count += int(bool(style))
                    if not book.read_only:
                        ws._widths[row] = col
                        ws._count = count
                        if value is not None:
                            ws._rows.setdefault(row, {})[col] = value
                        if style:
                            ws._styles[row, col] = style
                else:
                    current.extend([None] * (col - len(current) - 1))
                    current.append(value)
                    if style:
                        current.styles[col] = style
        if scan:
            check(dimension_seen, 'E_CORRUPT', '缺少工作表 DIMENSIONS 记录。')
            check(not column_offset, 'E_CORRUPT', 'INDEX 默认列宽记录缺失。')
            check(index is None or index == dbcells, 'E_CORRUPT', 'INDEX 与 DBCELL 偏移不符。')
            check(not unordered or index is None, 'E_CORRUPT', '带 INDEX 的工作表行号乱序。')
            if unordered and book.read_only:
                pkg.row_ranges[ws.id] = _replay_order(records)
            pkg.ends[ws.id] = records.pos
            records.finish(stop == pkg.length)
            validate_merges(ws, 65536, 256)
        else:
            if current is not None:
                yield current
            for _ in range_iter(previous + 1, ws.max_row + 1):
                yield []


def read(book, source, options, read_only):
    pkg = book._package = Package(source, book.limits)
    _globals(book, pkg)
    for ws in book.sheets:
        for _ in _rows(ws, True):
            pass
        if read_only:
            ws._stream_rows = lambda ws=ws: _rows(ws, False)
    check(pkg.strings.total == pkg.label_count, 'E_CORRUPT', 'SST 总数与 LABELSST 引用数量不符。', part=pkg.name)
    book._structural_risks.update(pkg.protected)
