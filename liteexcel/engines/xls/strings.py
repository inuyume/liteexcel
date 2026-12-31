# -*- coding: utf-8 -*-
"""BIFF8 SST with bounded memory and character-aware continuation records."""
from __future__ import absolute_import, division, print_function, unicode_literals

import binascii
import struct
import tempfile
from array import array

from ...compat import byte_value, range_iter, utf8, binary_type
from ...errors import check
from .records import CONTINUE, SST, EXTSST, MAX_PAYLOAD, u16, u32, record, unicode_bytes


class _Cursor(object):
    def __init__(self, records, first):
        self.records = records
        self.data, self.pos = first, 8

    def _more(self):
        code, self.data = self.records.next()
        check(code == CONTINUE and self.data, 'E_CORRUPT', 'SST 缺少有效的 CONTINUE 记录。')
        self.pos = 0

    def take(self, count):
        if self.pos == len(self.data):
            self._more()
        start = self.pos
        self.pos += count
        check(self.pos <= len(self.data), 'E_CORRUPT', 'SST 头部或码元截断。')
        return self.data[start:self.pos]

    def continuation_data(self, count):
        # Formatting and phonetic data continue without a compression flag.
        blocks = []
        while count:
            if self.pos == len(self.data):
                self._more()
            n = min(count, len(self.data) - self.pos)
            blocks.append(self.take(n))
            count -= n
        return b''.join(blocks)

    def string(self):
        units, flags = struct.unpack('<HB', self.take(3))
        check(not flags & ~0x0d and units <= 32767, 'E_CORRUPT', 'SST 字符数或标志无效。')
        extra_header = (2 if flags & 8 else 0) + (4 if flags & 4 else 0)
        check(self.pos + extra_header <= len(self.data), 'E_CORRUPT', 'SST 固定头部跨越记录边界。')
        runs = u16(self.take(2)) if flags & 8 else 0
        extra = u32(self.take(4)) if flags & 4 else 0
        check(runs <= units + 1 and extra <= self.records.package.limits.max_field_bytes,
              'E_LIMIT', '共享字符串附加数据超限。')
        length = units
        width = 1 + (flags & 1)
        parts = []
        while units:
            if self.pos == len(self.data):
                self._more()
                width = 1 + byte_value(self.take(1)[0])
                check(width in (1, 2), 'E_CORRUPT', 'SST 续接编码标志无效。')
            n = min(units, (len(self.data) - self.pos) // width)
            check(n, 'E_CORRUPT', 'SST 续接字符截断。')
            raw = self.take(n * width)
            parts.append(raw if width == 2 else raw.decode('latin-1').encode('utf-16-le'))
            units -= n
        formatting = self.continuation_data(4 * runs)
        phonetic = self.continuation_data(extra)
        last = -1
        for pos in range_iter(0, len(formatting), 4):
            offset, font = struct.unpack_from('<HH', formatting, pos)
            check(last < offset <= length, 'E_CORRUPT', '富文本分段位置无效。')
            if offset != length:
                check(font != 4 and font - int(font > 4) < len(self.records.package.styles.fonts),
                      'E_CORRUPT', '富文本引用无效的字体编号。')
            last = offset
        # Decode only after rejoining the UTF-16 code units (surrogates can span records).
        return b''.join(parts).decode('utf-16-le'), formatting, phonetic


class SharedStrings(object):
    def __init__(self, limits):
        self.limits = limits
        self.file = tempfile.SpooledTemporaryFile(max_size=4 * 1024 * 1024, mode='w+b')
        self.offsets = array(str('I'), [0])
        self.rich = {}
        self.total = 0

    def load(self, records, data):
        self.total, unique = struct.unpack_from('<II', data)
        check(unique <= self.total <= 0x7fffffff, 'E_CORRUPT', '共享字符串计数错误。')
        check(unique <= self.limits.max_shared_strings, 'E_LIMIT', '共享字符串数超过限额。')
        cursor = _Cursor(records, data)
        for i in range_iter(unique):
            text, formatting, phonetic = cursor.string()
            if formatting or phonetic:
                self.rich[i] = (formatting, phonetic)
            raw = utf8(text)
            check(len(raw) <= self.limits.max_field_bytes, 'E_LIMIT', '共享字符串超过字段限额。')
            check(self.offsets[-1] + len(raw) <= self.limits.max_uncompressed_bytes,
                  'E_LIMIT', '共享字符串展开超过限额。')
            self.file.write(raw)
            self.offsets.append(self.file.tell())
        check(cursor.pos == len(cursor.data), 'E_CORRUPT', '共享字符串数量与载荷不符。')

    def __getitem__(self, index):
        check(0 <= index < len(self.offsets) - 1, 'E_CORRUPT', 'LABELSST 索引越界。')
        start, end = self.offsets[index:index + 2]
        self.file.seek(start)
        return self.file.read(end - start).decode('utf-8')

    def close(self):
        self.file.close()


class StringWriter(object):
    """Keep integer bucket chains in memory and variable-length strings on disk."""
    def __init__(self, limits):
        self.limits = limits
        self.entries = tempfile.SpooledTemporaryFile(max_size=4 * 1024 * 1024, mode='w+b')
        self.buckets = array(str('I'), [0]) * 65536
        self.previous = array(str('I'), [0])
        self.checksums = array(str('H'), [0])
        self.offsets = array(str('I'), [0])
        self.rich = {}
        self.total = 0
        self.text_bytes = 0

    def intern(self, text, rich=None):
        raw = utf8(text)
        self.text_bytes += len(raw)
        check(self.text_bytes <= self.limits.max_uncompressed_bytes, 'E_LIMIT', 'XLS 引用的文本总量超过展开限额。')
        check(len(raw) <= self.limits.max_field_bytes, 'E_LIMIT', '文本超过字段限额。')
        checksum = binascii.crc32(raw) & 0xffffffff
        bucket, signature = checksum & 0xffff, checksum >> 16
        ref = self.buckets[bucket]
        self.total += 1
        while ref:
            start = self.offsets[ref - 1]
            if (signature == self.checksums[ref] and self.offsets[ref] - start == len(raw)
                    and self.rich.get(ref - 1) == rich):
                self.entries.seek(start)
                if self.entries.read(len(raw)) == raw:
                    return ref - 1
            ref = self.previous[ref]
        index = len(self.offsets) - 1
        check(index < self.limits.max_shared_strings, 'E_LIMIT', '共享字符串数量超过限额。')
        check(self.offsets[-1] + len(raw) <= self.limits.max_uncompressed_bytes, 'E_LIMIT', 'SST 暂存超限。')
        check(len(text.encode('utf-16-le')) <= 65534, 'E_LIMIT', 'XLS 文本超过 32767 个 UTF-16 码元。')
        self.entries.seek(self.offsets[-1])
        self.entries.write(raw)
        self.offsets.append(self.entries.tell())
        self.previous.append(self.buckets[bucket])
        self.checksums.append(signature)
        self.buckets[bucket] = index + 1
        if rich:
            self.rich[index] = rich
        return index

    def repeat(self, index):
        self.total += 1
        self.text_bytes += self.offsets[index + 1] - self.offsets[index]
        check(self.text_bytes <= self.limits.max_uncompressed_bytes, 'E_LIMIT', 'XLS 引用的文本总量超过展开限额。')

    def write(self, target):
        unique = len(self.offsets) - 1
        stride = max(8, unique // 128 + 1)
        check(stride <= 65535, 'E_LIMIT', 'ExtSST 分组数超限。')
        ext = [struct.pack('<H', stride)]
        code = SST
        data = bytearray(struct.pack('<II', self.total, unique))
        self.entries.seek(0)
        for i in range_iter(unique):
            text = self.entries.read(self.offsets[i + 1] - self.offsets[i]).decode('utf-8')
            flag, raw = unicode_bytes(text)
            width = 1 + flag
            formatting, phonetic = self.rich.get(i, (b'', b''))
            flags = flag | (8 if formatting else 0) | (4 if phonetic else 0)
            header = struct.pack('<HB', len(raw) // width, flags)
            if formatting:
                header += struct.pack('<H', len(formatting) // 4)
            if phonetic:
                header += struct.pack('<I', len(phonetic))
            # Keep the header and at least the first code point in one record.
            if MAX_PAYLOAD - len(data) < len(header) + min(len(raw), width * 2):
                target.write(record(code, binary_type(data)))
                code, data = CONTINUE, bytearray()
            if not i % stride:
                offset = 4 + len(data)
                ext.append(struct.pack('<IHH', target.tell() + offset, offset, 0))
            data.extend(header)
            pos = 0
            while pos < len(raw):
                end = min(len(raw), pos + (MAX_PAYLOAD - len(data)) // width * width)
                if width == 2 and end < len(raw) and end > pos and 0xd800 <= u16(raw, end - 2) <= 0xdbff:
                    end -= 2
                data.extend(raw[pos:end])
                pos = end
                if pos < len(raw):
                    target.write(record(code, binary_type(data)))
                    code, data = CONTINUE, bytearray([flag])
            for payload, step in ((formatting, 4), (phonetic, 1)):
                pos = 0
                while pos < len(payload):
                    end = min(len(payload), pos + (MAX_PAYLOAD - len(data)) // step * step)
                    data.extend(payload[pos:end])
                    pos = end
                    if pos < len(payload):
                        target.write(record(code, binary_type(data)))
                        code, data = CONTINUE, bytearray()
        target.write(record(code, binary_type(data)))
        target.write(record(EXTSST, b''.join(ext)))

    def close(self):
        self.entries.close()
