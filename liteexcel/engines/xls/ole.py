# -*- coding: utf-8 -*-
"""MS-CFB: validate sector ownership before exposing any stream to BIFF."""
from __future__ import absolute_import, division, print_function, unicode_literals

import struct
from array import array

from ...compat import range_iter, binary_type, utf8
from ...detector import OLE_SIGNATURE
from ...errors import LiteExcelError, check

FREE, END, FAT, DIFAT = 0xffffffff, 0xfffffffe, 0xfffffffd, 0xfffffffc
SMALL, CUTOFF = 64, 4096
_HEADER = struct.Struct('<HHHHH6x9I')
_ENTRY = struct.Struct('<64sHBBIII16sIQQIQ')


def _ceil(size, unit):
    return (size + unit - 1) // unit


def _valid(ok, message, offset=None):
    check(ok, 'E_CORRUPT', message, format='xls', part='OLE2', offset=offset)


def _words(data):
    return struct.unpack('<%dI' % (len(data) // 4), data)


def _packed(words, capacity):
    return struct.pack('<%dI' % len(words), *words).ljust(4 * capacity, b'\xff')


class CompoundFile(object):
    def __init__(self, handle, limits):
        self.file = handle
        handle.seek(0, 2)
        length = handle.tell()
        handle.seek(0)
        header = handle.read(512)
        check(header.startswith(OLE_SIGNATURE), 'E_FORMAT', 'XLS 文件缺少 OLE2 文件头。', format='xls')
        _valid(len(header) == 512, 'OLE2 文件头截断。')
        (_, version, order, shift, small_shift, ndir, nfat, directory, _, cutoff,
         mini, nmini, difat, ndifat) = _HEADER.unpack_from(header, 24)
        _valid((version, shift) in ((3, 9), (4, 12)) and order == 0xfffe and small_shift == 6
               and cutoff == CUTOFF and (version == 4 or ndir == 0) and header[34:40] == b'\x00' * 6,
               'OLE2 版本或扇区参数无效。')
        self.unit = unit = 1 << shift
        count = length // unit - 1
        slots = unit // 4
        _valid(length % unit == 0 and count >= 2 and 0 < nfat <= count and nfat * slots >= count
               and ndir <= count and nmini <= count and ndifat == _ceil(max(0, nfat - 109), slots - 1),
               'OLE2 扇区数与文件长度不符。')
        if version == 4:
            _valid(handle.read(unit - 512) == b'\x00' * (unit - 512), 'OLE2 v4 文件头填充无效。')
        self.used = bytearray(count)
        self.fat = array(str('I'))
        ids = array(str('I'), _words(header[76:]))
        extended = []
        for _ in range_iter(ndifat):
            self._claim(difat, self.used)
            extended.append(difat)
            entries = _words(self._sector(difat))
            ids.extend(entries[:-1])
            difat = entries[-1]
        _valid((difat == END or (not ndifat and difat == FREE)) and all(n == FREE for n in ids[nfat:]),
               'DIFAT 长度或链尾无效。')
        for sid in ids[:nfat]:
            self._claim(sid, self.used)
            words = _words(self._sector(sid))
            size = min(slots, count - len(self.fat))
            self.fat.extend(words[:size])
            _valid(all(n == FREE for n in words[size:]), 'FAT 在文件末尾之后分配了扇区。')
        _valid(all(self.fat[i] == FAT for i in ids[:nfat]) and all(self.fat[i] == DIFAT for i in extended),
               'FAT / DIFAT 扇区标记错误。')
        directory_ids = self._chain(directory, ndir if version == 4 else None)
        check(len(directory_ids) * unit <= (limits.max_parts + unit // 128) * 128,
              'E_LIMIT', 'OLE2 目录项数量超过限额。')
        nodes = self._directory(directory_ids, version, limits)
        root = nodes.pop(0)
        self.clsid = root[5]
        self.root_chain = self._chain(root[-2], _ceil(root[-1], unit))
        _valid(root[-1] % SMALL == 0 and root[-1] // SMALL <= nmini * slots, '根小流容量无效。')
        self.mini_fat = array(str('I'))
        for sid in self._chain(mini, nmini):
            words = _words(self._sector(sid))
            size = min(slots, root[-1] // SMALL - len(self.mini_fat))
            self.mini_fat.extend(words[:size])
            _valid(all(n == FREE for n in words[size:]), 'MiniFAT 超出根小流范围。')
        self.mini_used = bytearray(root[-1] // SMALL)
        self.streams = {}
        total = 0
        for entry in nodes.values():
            name, _, _, _, _, _, start, size = entry
            total += size
            check(total <= limits.max_uncompressed_bytes and size <= limits.max_part_bytes,
                  'E_LIMIT', 'OLE2 流大小超过限额。', part=name)
            small = size < CUTOFF
            ids = self._chain(start, _ceil(size, SMALL if small else unit), small)
            self.streams[name] = (size, ids)
        for table, used in ((self.fat, self.used), (self.mini_fat, self.mini_used)):
            _valid(all(used[i] or value == FREE for i, value in enumerate(table)), '存在未归属的已分配扇区。')

    def _sector(self, sid):
        self.file.seek((sid + 1) * self.unit)
        data = self.file.read(self.unit)
        _valid(len(data) == self.unit, '扇区截断。')
        return data

    @staticmethod
    def _claim(sid, used):
        _valid(0 <= sid < len(used) and not used[sid], '扇区越界、重复分配或链路成环。')
        used[sid] = 1

    def _chain(self, start, expected, small=False):
        table = self.mini_fat if small else self.fat
        used = self.mini_used if small else self.used
        if expected == 0:
            return ()  # Empty streams have no addressable start sector.
        _valid(expected is None or expected <= len(used), '流声明长度超过扇区容量。')
        result = array(str('I'))
        while start != END:
            self._claim(start, used)
            result.append(start)
            start = table[start]
        _valid(expected is None or len(result) == expected, '扇区链长度与声明不符。')
        return result

    def _directory(self, chain, version, limits):
        nodes = {}
        for block, sid in enumerate(chain):
            data = self._sector(sid)
            for off in range_iter(0, self.unit, 128):
                key = (block * self.unit + off) // 128
                fields = _ENTRY.unpack_from(data, off)
                raw, length, kind, color, left, right, child, clsid, _, _, _, start, size = fields
                if not kind:
                    continue
                _valid(color in (0, 1) and 4 <= length <= 64 and not length % 2 and
                       raw[length - 2:length] == b'\x00\x00', '目录项名称长度或颜色错误。')
                try:
                    name = raw[:length - 2].decode('utf-16-le')
                    utf8(name)
                except (UnicodeError, LiteExcelError):
                    raise LiteExcelError('E_CORRUPT', 'OLE2 目录项包含非法 Unicode。')
                _valid(not any(ch in name for ch in '\x00/\\:!'), '目录项名称无效。')
                if key == 0:
                    _valid(kind == 5 and name == 'Root Entry' and left == right == FREE, '根目录项无效。')
                else:
                    _valid(kind in (1, 2) and (kind == 1 or child == FREE), '目录项对象类型无效。')
                if version == 3:
                    size &= 0xffffffff
                nodes[key] = (name, kind, left, right, child, clsid, start, size)
                check(len(nodes) <= limits.max_parts + 1, 'E_LIMIT', 'OLE2 目录项过多。')
        _valid(0 in nodes, '缺少 OLE2 根目录。')
        seen = {0}
        stack = [(nodes[0][4], None, None)]
        while stack:
            key, lower, upper = stack.pop()
            if key == FREE:
                continue
            _valid(key in nodes and key not in seen, 'OLE2 目录引用越界或成环。')
            seen.add(key)
            name, kind, left, right = nodes[key][:4]
            check(kind == 2, 'E_UNSUPPORTED', '不支持带嵌套存储、宏或嵌入对象的工作簿。', part=name)
            order = (len(name.encode('utf-16-le')), name.upper())
            _valid((lower is None or lower < order) and (upper is None or order < upper),
                   '目录二叉树顺序无效。')
            stack.extend(((left, lower, order), (right, order, upper)))
        _valid(len(seen) == len(nodes), '存在不可达的目录项。')
        return nodes

    def extract(self, name, target):
        remaining, sectors = self.streams[name]
        small = remaining < CUTOFF
        for sid in sectors:
            if small:
                block, offset = divmod(sid * SMALL, self.unit)
                data = self._sector(self.root_chain[block])[offset:offset + SMALL]
            else:
                data = self._sector(sid)
            target.write(data[:remaining])
            remaining -= min(remaining, len(data))
        _valid(remaining == 0, 'OLE2 流截断。')
        target.seek(0)


def _directory_bytes(entries, root_start, root_size, clsid):
    # A median split has leaves on at most two adjacent levels. Colouring the
    # deepest level red gives equal black height without an insertion algorithm.
    depth = len(entries).bit_length() - 1
    nodes = [None] * (len(entries) + 1)

    def entry(name, kind, color, left, right, child, ident, sid, size):
        text = name.encode('utf-16-le') + b'\x00\x00'
        check(len(text) <= 64, 'E_LIMIT', '目录项名称过长。')
        return _ENTRY.pack(text, len(text), kind, color, left, right, child, ident, 0, 0, 0, sid, size)

    def balance(lo, hi, level):
        if lo == hi:
            return FREE
        mid = (lo + hi) // 2
        name, sid, size = entries[mid]
        left = balance(lo, mid, level + 1)
        right = balance(mid + 1, hi, level + 1)
        nodes[mid + 1] = entry(name, 2, int(level == 0 or level != depth), left, right,
                               FREE, b'', sid, size)
        return mid + 1

    root = balance(0, len(entries), 0)
    nodes[0] = entry('Root Entry', 5, 1, FREE, FREE, root, clsid, root_start, root_size)
    return b''.join(nodes)


def _allocate(table, count):
    if not count:
        return END
    start = len(table)
    table.extend(range_iter(start + 1, start + count))
    table.append(END)
    return start


def write_compound(target, streams, limits, clsid=b'', version=3):
    """Write flat named byte streams (seekable files) using a planned FAT layout."""
    unit = 512 if version == 3 else 4096
    slots = unit // 4
    check(len(streams) <= limits.max_parts, 'E_LIMIT', 'OLE2 流数量超过限额。')
    entries, large = [], []
    small, mini, fat = bytearray(), array(str('I')), array(str('I'))
    total = 0
    for name in sorted(streams, key=lambda n: (len(n.encode('utf-16-le')), n.upper())):
        source = streams[name]
        source.seek(0, 2)
        size = source.tell()
        source.seek(0)
        total += size
        check(size <= limits.max_part_bytes and total <= limits.max_uncompressed_bytes,
              'E_LIMIT', 'OLE2 流超过字节限额。', part=name)
        if size < CUTOFF:
            count = _ceil(size, SMALL)
            start = _allocate(mini, count)
            raw = source.read(size)
            check(len(raw) == size, 'E_IO', 'OLE2 待写小流已截断。')
            small.extend(raw.ljust(count * SMALL, b'\x00'))
        else:
            start = _allocate(fat, _ceil(size, unit))
            large.append((source, size))
        entries.append((name, start, size))
    root_start = _allocate(fat, _ceil(len(small), unit))
    nmini = _ceil(len(mini), slots)
    mini_start = _allocate(fat, nmini)
    directory = _directory_bytes(entries, root_start, len(small), clsid)
    ndir = _ceil(len(directory), unit)
    dir_start = _allocate(fat, ndir)
    nfat = ndifat = 0
    for _ in range_iter(32):
        nf = _ceil(len(fat) + nfat + ndifat, slots)
        nd = _ceil(max(0, nf - 109), slots - 1)
        if (nf, nd) == (nfat, ndifat):
            break
        nfat, ndifat = nf, nd
    else:
        raise LiteExcelError('E_LIMIT', 'OLE2 扇区分配无法收敛。')
    size = (len(fat) + nfat + ndifat + 1) * unit
    check(size <= limits.max_output_bytes and size < 2 ** 31, 'E_LIMIT', 'OLE2 输出超过限额。')
    fat_ids = list(range_iter(len(fat), len(fat) + nfat))
    fat.extend([FAT] * nfat)
    difat_start = len(fat) if ndifat else END
    fat.extend([DIFAT] * ndifat)
    header = OLE_SIGNATURE + b'\x00' * 16 + _HEADER.pack(
        0x3e, version, 0xfffe, 9 if version == 3 else 12, 6, ndir if version == 4 else 0,
        nfat, dir_start, 0, CUTOFF, mini_start, nmini, difat_start, ndifat)
    target.write((header + _packed(fat_ids[:109], 109)).ljust(unit, b'\x00'))
    for source, length in large:
        remaining = length
        while remaining:
            block = source.read(min(65536, remaining))
            check(block, 'E_IO', 'OLE2 待写流已截断。')
            target.write(block)
            remaining -= len(block)
        target.write(b'\x00' * (-length % unit))
    target.write(binary_type(small))
    target.write(b'\x00' * (-len(small) % unit))
    for i in range_iter(0, len(mini), slots):
        target.write(_packed(mini[i:i + slots], slots))
    unused = b'\x00' * 68 + b'\xff' * 12 + b'\x00' * 48
    target.write(directory + unused * ((ndir * unit - len(directory)) // 128))
    for i in range_iter(0, len(fat), slots):
        target.write(_packed(fat[i:i + slots], slots))
    for i in range_iter(ndifat):
        start = 109 + i * (slots - 1)
        target.write(_packed(fat_ids[start:start + slots - 1], slots - 1))
        target.write(struct.pack('<I', difat_start + i + 1 if i + 1 < ndifat else END))
    check(target.tell() == size, 'E_IO', 'OLE2 扇区分配与实际写入不符。')
