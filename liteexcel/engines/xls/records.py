# -*- coding: utf-8 -*-
"""Little-endian BIFF8 records. Offsets are relative to the Workbook stream."""
from __future__ import absolute_import, division, print_function, unicode_literals

import struct
from contextlib import contextmanager

from ...compat import utf8, byte_value
from ...errors import LiteExcelError, check

BOF, EOF, BOUNDSHEET = 0x0809, 0x000a, 0x0085
SST, CONTINUE, EXTSST = 0x00fc, 0x003c, 0x00ff
FONT, FORMAT, XF, STYLE, PALETTE = 0x0031, 0x041e, 0x00e0, 0x0293, 0x0092
INDEX, DBCELL, DIMENSIONS, ROW, COLINFO, MERGES = 0x020b, 0x00d7, 0x0200, 0x0208, 0x007d, 0x00e5
NUMBER, RK, MULRK, BOOLERR = 0x0203, 0x027e, 0x00bd, 0x0205
BLANK, MULBLANK, LABELSST, LABEL = 0x0201, 0x00be, 0x00fd, 0x0204
CELLS = frozenset((NUMBER, RK, MULRK, BOOLERR, BLANK, MULBLANK, LABELSST, LABEL))
ERRORS = {0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A'}
STATES = ('visible', 'hidden', 'veryHidden')
MAX_PAYLOAD = 8224
_HEADER = struct.Struct('<HH')
_FIXED = {
    EOF: 0, XF: 20, PALETTE: 226, ROW: 16, DIMENSIONS: 14, COLINFO: 12,
    NUMBER: 14, RK: 10, BOOLERR: 8, BLANK: 6, LABELSST: 10,
    0x3d: 18, 0x23e: 18, 0x225: 4, 0x80: 8, 0x10: 8, 0x26: 8, 0x27: 8, 0x28: 8,
    0x29: 8, 0xa1: 34, 0x8c: 4, 0xa0: 4, 0xe2: 0, 0x1c0: 0,
}
_FIXED.update(dict.fromkeys((0xe1, 0xc1, 0x42, 0x161, 0x9c, 0x19, 0x12, 0x13, 0x63, 0x1af,
                             0x1bc, 0x40, 0x8d, 0x22, 0x0e, 0x1b7, 0xda, 0x160, 0x0d, 0x0c,
                             0x0f, 0x11, 0x5f, 0x2a, 0x2b, 0x82, 0x81, 0x83, 0x84, 0xdd, 0x55), 2))


def record(code, payload=b''):
    check(len(payload) <= MAX_PAYLOAD, 'E_LIMIT', 'BIFF8 记录过长。')
    return _HEADER.pack(code, len(payload)) + payload


def packed(code, fmt, *values):
    return record(code, struct.pack('<' + fmt, *values))


def bof(kind):
    return packed(BOF, '4HII', 0x0600, kind, 0x0dbb, 0x07cc, 0x00000009, 6)


def u16(data, pos=0):
    return struct.unpack_from('<H', data, pos)[0]


def u32(data, pos=0):
    return struct.unpack_from('<I', data, pos)[0]


def unicode_bytes(text):
    utf8(text)
    try:
        return 0, text.encode('latin-1')
    except UnicodeEncodeError:
        return 1, text.encode('utf-16-le')


def string(text, short=False):
    flag, data = unicode_bytes(text)
    units = len(data) // (flag + 1)
    check(units <= (255 if short else 32767), 'E_LIMIT', 'BIFF8 文本长度超限。')
    return struct.pack('<BB' if short else '<HB', units, flag) + data


def parse_string(data, pos, short=False):
    count = byte_value(data[pos]) if short else u16(data, pos)
    pos += 1 if short else 2
    flag = byte_value(data[pos])
    check(flag in (0, 1) and len(data) == pos + 1 + count * (flag + 1),
          'E_CORRUPT', 'BIFF8 字符串长度或标志无效。')
    text = data[pos + 1:].decode('utf-16-le' if flag else 'latin-1')
    utf8(text)
    return text


class Records(object):
    """Independent bounded cursor. Reading CONTINUE is the caller's responsibility."""
    def __init__(self, package, start, stop, sheet=None, count=True):
        self.package = package
        self.sheet = sheet
        self.start, self.stop = start, stop
        self.pos = self.offset = start
        self.count = count
        self.buffer, self.base = b'', start

    def _read(self, n):
        check(self.pos + n <= self.stop, 'E_CORRUPT', 'BIFF8 子流或记录截断。')
        if self.pos < self.base or self.pos + n > self.base + len(self.buffer):
            self.base = self.pos
            stream = self.package.stream
            stream.seek(self.pos)
            self.buffer = stream.read(min(65536, self.stop - self.pos))
            check(len(self.buffer) >= n, 'E_CORRUPT', 'BIFF8 数据截断。')
        begin = self.pos - self.base
        self.pos += n
        return self.buffer[begin:begin + n]

    def next(self):
        self.offset = self.pos
        if self.count:
            self.package.record_count += 1
            check(self.package.record_count <= self.package.limits.max_biff_records,
                  'E_LIMIT', 'BIFF8 记录数超过限额。')
        code, length = _HEADER.unpack(self._read(4))
        expected = _FIXED.get(code)
        check(length <= MAX_PAYLOAD and (expected is None or length == expected),
              'E_CORRUPT', 'BIFF8 记录长度无效。')
        check(code != 0x002f, 'E_UNSUPPORTED', '不支持加密的 BIFF 工作簿。')
        check(code != 0x00d3, 'E_UNSUPPORTED', '不支持带 VBA 项目的工作簿。')
        return code, self._read(length)

    def at(self, pos):
        """Inspect a BIFF pointer without disturbing this cursor or its record budget."""
        check(0 <= pos <= self.stop - 4, 'E_CORRUPT', 'BIFF8 记录指针越界。')
        if self.base <= pos and pos + 4 <= self.base + len(self.buffer):
            return _HEADER.unpack_from(self.buffer, pos - self.base)
        self.package.stream.seek(pos)
        return _HEADER.unpack(self.package.stream.read(4))

    def finish(self, allow_padding):
        if self.pos < self.stop:
            check(allow_padding, 'E_CORRUPT', '工作表子流之间存在额外数据。')
            while self.pos < self.stop:
                padding = self._read(min(65536, self.stop - self.pos))
                check(not padding.strip(b'\x00'), 'E_CORRUPT', '末尾包含未声明的 BIFF 数据。')

    def begin(self, kind):
        code, data = self.next()
        check(code not in (0x09, 0x0209, 0x0409) and (code != BOF or u16(data) == 0x600),
              'E_UNSUPPORTED', '仅支持 Excel 97–2003 BIFF8 工作簿。')
        check(code == BOF and len(data) == 16 and u16(data, 2) == kind,
              'E_CORRUPT', '工作簿版本或子流起点无效。')

    def __iter__(self):
        while True:
            code, data = self.next()
            if code == EOF:
                return
            check(code != BOF, 'E_UNSUPPORTED', '不支持内嵌子流。')
            yield code, data

    @contextmanager
    def location(self):
        try:
            yield
        except LiteExcelError as error:
            error.format = 'xls'
            error.part = error.part or self.package.name
            error.sheet = error.sheet or self.sheet
            if error.offset is None:
                error.offset = self.offset
            raise
        except (struct.error, IndexError, KeyError, ValueError, OverflowError):
            raise LiteExcelError('E_CORRUPT', 'BIFF8 字段、索引或文本无效。', format='xls',
                                 part=self.package.name, offset=self.offset, sheet=self.sheet)
