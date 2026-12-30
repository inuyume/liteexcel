# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import struct
import tempfile

from ..errors import LiteExcelError, check

_LENGTH = struct.Struct('<Q')


class RowSpool(object):
    """Private rewindable storage for typed, append-only rows; never a sidecar."""

    def __init__(self, limits):
        self.limits = limits
        try:
            self.file = tempfile.TemporaryFile(mode='w+b')
        except (IOError, OSError):
            raise LiteExcelError('E_IO', '无法创建行暂存文件。')
        self.end = 0

    def append(self, fields):
        check(sum(len(text.encode('utf-8')) for _, text in fields) <= self.limits.max_row_bytes,
              'E_LIMIT', '行超过字节限额。')
        # Normalized fields never contain NUL. Framing by length keeps embedded
        # newlines, empty records and a single empty field unambiguous.
        body = '\x00'.join(item for pair in fields for item in pair).encode('utf-8')
        record = _LENGTH.pack(len(body)) + body
        check(self.end + len(record) <= self.limits.max_input_bytes,
              'E_LIMIT', '行暂存超过字节限额。')
        try:
            self.file.seek(self.end)
            self.file.write(record)
            self.end += len(record)
        except (IOError, OSError):
            raise LiteExcelError('E_IO', '行暂存写入失败。')

    def __iter__(self):
        self.file.seek(0)
        while self.file.tell() < self.end:
            header = self.file.read(_LENGTH.size)
            check(len(header) == _LENGTH.size, 'E_IO', '行暂存已截断。')
            length, = _LENGTH.unpack(header)
            check(length <= self.end - self.file.tell(), 'E_IO', '行暂存长度无效。')
            raw = self.file.read(length)
            check(len(raw) == length, 'E_IO', '行暂存已截断。')
            items = raw.decode('utf-8').split('\x00') if raw else []
            check(len(items) % 2 == 0, 'E_IO', '行暂存字段无效。')
            yield list(zip(items[::2], items[1::2]))

    def close(self):
        self.file.close()
