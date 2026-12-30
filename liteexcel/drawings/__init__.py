# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import hashlib
import io
import struct

from ..compat import binary_type, byte_value, integer_types, path_of
from ..core.coordinates import coordinate, parse_cell
from ..errors import LiteExcelError, check
from ..limits import Limits

PNG = b'\x89PNG\r\n\x1a\n'
EMU = 9525


def _size(data):
    if data.startswith(PNG):
        check(len(data) >= 45 and data[8:16] == b'\x00\x00\x00\rIHDR', 'E_CORRUPT', 'PNG 头损坏。')
        pos = 8
        while pos + 12 <= len(data):
            length, tag = struct.unpack_from('>I4s', data, pos)
            pos += length + 12
            check(pos <= len(data), 'E_CORRUPT', 'PNG 数据段截断。')
            if tag == b'IEND' and length == 0:
                return ('png',) + struct.unpack_from('>II', data, 16)
        raise LiteExcelError('E_CORRUPT', 'PNG 缺少结束段。')
    check(data.startswith(b'\xff\xd8'), 'E_UNSUPPORTED', '仅支持 PNG、JPEG 图片。')
    pos = 2
    while pos + 4 <= len(data):
        check(byte_value(data[pos]) == 255, 'E_CORRUPT', 'JPEG 段标识无效。')
        while pos < len(data) and byte_value(data[pos]) == 255:
            pos += 1
        if pos + 3 > len(data):
            break
        code, size = struct.unpack_from('>BH', data, pos)
        check(size >= 2 and pos + 1 + size <= len(data), 'E_CORRUPT', 'JPEG 段长度无效。')
        if 0xc0 <= code <= 0xcf and code not in (0xc4, 0xc8, 0xcc):
            check(size >= 8 and b'\xff\xd9' in data[pos:], 'E_CORRUPT', 'JPEG 图像截断。')
            height, width = struct.unpack_from('>HH', data, pos + 4)
            return 'jpeg', width, height
        pos += size + 1
    raise LiteExcelError('E_CORRUPT', 'JPEG 缺少尺寸信息。')


class Image(object):
    """Original media bytes and intrinsic dimensions, shared by display instances."""
    def __init__(self, source, limits=None):
        limit = Limits.resolve(limits).max_image_bytes
        try:
            if isinstance(source, binary_type) and source.startswith((PNG, b'\xff\xd8')):
                data = source
            elif hasattr(source, 'read'):
                data = source.read(limit + 1)
            else:
                with io.open(path_of(source), 'rb') as stream:
                    data = stream.read(limit + 1)
        except (IOError, OSError, TypeError, ValueError):
            raise LiteExcelError('E_IO', '无法读取图片。')
        check(isinstance(data, binary_type), 'E_FORMAT', '图片必须为二进制数据。')
        check(len(data) <= limit, 'E_LIMIT', '图片超过单图字节限额。')
        self._format, self._width, self._height = _size(data)
        check(0 < self.width <= 100000 and 0 < self.height <= 100000,
              'E_LIMIT', '图片像素尺寸无效。')
        self._data = data
        self.digest = hashlib.sha256(data).digest()

    data = property(lambda self: self._data)
    width = property(lambda self: self._width)
    height = property(lambda self: self._height)
    format = property(lambda self: self._format)

    def save(self, target):
        from ..storage.transaction import write_all
        try:
            if hasattr(target, 'write'):
                write_all(target, self.data)
            else:
                with io.open(path_of(target), 'wb') as handle:
                    write_all(handle, self.data)
        except (IOError, OSError, ValueError, TypeError):
            raise LiteExcelError('E_IO', '无法提取图片。')


def _metric(name, minimum):
    def get(self):
        return self._metrics[name] / EMU

    def set_value(self, value):
        self._sheet._book._check_edit()
        check(isinstance(value, integer_types + (float,)) and not isinstance(value, bool)
              and minimum <= value <= 10000000, 'E_FORMAT', '图片显示尺寸或偏移无效。')
        self._metrics[name] = int(round(value * EMU))
        self._mark(name)
    return property(get, set_value)


class Picture(object):
    def __init__(self, sheet, image, anchor):
        self._sheet = sheet
        self._image = image
        self._point = parse_cell(anchor)
        sheet._bounds(*self._point)
        self._metrics = dict(width=image.width * EMU, height=image.height * EMU, x_offset=0, y_offset=0)
        self._end = None
        self._mode = 'oneCellAnchor'
        self._edit_as = 'oneCell'
        self._index = None
        self._updates = set()

    def _mark(self, name):
        self._updates.add(name)
        self._sheet._touch('images')

    @property
    def anchor(self):
        return coordinate(*self._point)

    @anchor.setter
    def anchor(self, value):
        self._sheet._book._check_edit()
        point = parse_cell(value)
        self._sheet._bounds(*point)
        self._point = point
        self._mark('anchor')

    width = _metric('width', 0.01)
    height = _metric('height', 0.01)
    x_offset = _metric('x_offset', 0)
    y_offset = _metric('y_offset', 0)
    format = property(lambda self: self._image.format)
    data = property(lambda self: self._image.data)
    anchor_type = property(lambda self: self._mode)

    def save(self, target):
        self._image.save(target)
