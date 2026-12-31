# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from ..compat import binary_type, text_type, integer_types, as_text
from ..errors import check
from .coordinates import parse_cell, Range


def contains(region, row, column):
    return region.r1 <= row <= region.r2 and region.c1 <= column <= region.c2


def overlaps(a, b):
    return a.r1 <= b.r2 and b.r1 <= a.r2 and a.c1 <= b.c2 and b.c1 <= a.c2


def shifted_index(value, index, amount, delete):
    if value < index:
        return value
    if not delete:
        return value + amount
    return None if value < index + amount else value - amount


class Dimensions(object):
    def __init__(self, sheet, rows):
        self.sheet = sheet
        self.rows = rows
        self.data = {}
        self.defaults = {}

    def __getitem__(self, key):
        self.sheet._book._check_open()
        if not self.rows and isinstance(key, (text_type, binary_type)):
            key = parse_cell(as_text(key) + '1')[1]
        self.sheet._bounds(key if self.rows else 1, 1 if self.rows else key)
        return Dimension(self, key)


class Dimension(object):
    def __init__(self, parent, key):
        self.parent, self.key = parent, key

    def _get(self, name):
        self.parent.sheet._book._check_open()
        default = self.parent.defaults.get(name, False if name == 'hidden' else None)
        return self.parent.data.get(self.key, {}).get(name, default)

    def _set(self, name, value):
        table = self.parent
        sheet = table.sheet
        sheet._book._check_edit()
        check(not sheet._book.write_only or not sheet._height, 'E_WRITE_ONLY',
              '只写模式需要在追加行之前设置尺寸。')
        if name == 'hidden':
            check(isinstance(value, bool), 'E_FORMAT', 'hidden 必须是布尔值。')
        else:
            check((name == 'height') == table.rows and (value is None or
                  (isinstance(value, integer_types + (float,)) and not isinstance(value, bool)
                   and 0 <= value <= (409.5 if table.rows else 255))), 'E_FORMAT', '行列尺寸无效。')
        fields = table.data.setdefault(self.key, {})
        if value is None:
            fields.pop(name, None)
        else:
            fields[name] = value
        if not fields:
            del table.data[self.key]
        sheet._touch('rows' if table.rows else 'cols')

    height = property(lambda self: self._get('height'), lambda self, v: self._set('height', v))
    width = property(lambda self: self._get('width'), lambda self, v: self._set('width', v))
    hidden = property(lambda self: self._get('hidden'), lambda self, v: self._set('hidden', v))


def shifted_region(region, rows, index, amount, delete):
    lo, hi = (region.r1, region.r2) if rows else (region.c1, region.c2)
    if not delete:
        lo += amount if lo >= index else 0
        hi += amount if hi >= index else 0
    else:
        end = index + amount
        if index <= lo <= hi < end:
            return None
        lo = lo if lo < index else max(index, lo - amount)
        hi = hi if hi < index else max(index - 1, hi - amount)
    if rows:
        return Range(lo, region.c1, hi, region.c2)
    return Range(region.r1, lo, region.r2, hi)
