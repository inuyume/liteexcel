# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import re
from collections import namedtuple

from ..compat import as_text, is_integer
from ..errors import check

_A1 = re.compile(r'\A([A-Za-z]{1,12})([1-9][0-9]{0,18})\Z')


def positive(n):
    check(is_integer(n) and n > 0, 'E_FORMAT', '坐标和数量必须是正整数。')
    return n


def column_name(column):
    positive(column)
    name = ''
    while column:
        column, digit = divmod(column - 1, 26)
        name = chr(65 + digit) + name
    return name


def coordinate(row, column):
    return '{0}{1}'.format(column_name(column), positive(row))


def parse_cell(ref):
    match = _A1.match(as_text(ref))
    check(match, 'E_FORMAT', '需要 A1 格式的单元格地址。')
    column = 0
    for char in match.group(1).upper():
        column = column * 26 + ord(char) - 64
    return int(match.group(2)), column


class Range(namedtuple('_Range', 'r1 c1 r2 c2')):
    __slots__ = ()

    def __new__(cls, r1, c1, r2, c2):
        check(positive(r1) <= positive(r2) and positive(c1) <= positive(c2),
              'E_FORMAT', '范围起点不能晚于终点。')
        return tuple.__new__(cls, (r1, c1, r2, c2))

    @classmethod
    def from_a1(cls, ref):
        start, separator, end = as_text(ref).partition(':')
        first = parse_cell(start)
        return cls(*(first + (parse_cell(end) if separator else first)))

    @property
    def ref(self):
        first = coordinate(self.r1, self.c1)
        last = coordinate(self.r2, self.c2)
        return first if first == last else first + ':' + last
