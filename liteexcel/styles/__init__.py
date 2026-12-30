# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import re
from collections import namedtuple

from ..compat import as_text, is_integer, integer_types
from ..errors import check


def _number(value, low, high):
    check(isinstance(value, integer_types + (float,)) and not isinstance(value, bool)
          and low <= value <= high, 'E_FORMAT', '样式数值超出范围。')
    return value


class Color(namedtuple('_Color', 'rgb indexed theme auto tint')):
    __slots__ = ()

    def __new__(cls, rgb=None, indexed=None, theme=None, auto=None, tint=0):
        check(sum(v is not None for v in (rgb, indexed, theme, auto)) == 1,
              'E_FORMAT', '颜色需指定一种来源：rgb、indexed、theme 或 auto。')
        if rgb is not None:
            rgb = as_text(rgb).upper().lstrip('#')
            check(re.match(r'\A(?:[0-9A-F]{2})?[0-9A-F]{6}\Z', rgb), 'E_FORMAT', 'RGB 色值无效。')
            if len(rgb) == 6:
                rgb = 'FF' + rgb
        for index in (indexed, theme):
            check(index is None or (is_integer(index) and 0 <= index <= 65535),
                  'E_FORMAT', '颜色索引无效。')
        check(auto is None or isinstance(auto, bool), 'E_FORMAT', '自动颜色参数无效。')
        return tuple.__new__(cls, (rgb, indexed, theme, auto, _number(tint, -1, 1)))


def _color(value):
    return value if value is None or isinstance(value, Color) else Color(rgb=value)


class Font(namedtuple('_Font', 'name size bold italic underline strike color')):
    __slots__ = ()

    def __new__(cls, name='Calibri', size=11, bold=None, italic=None, underline=None,
                strike=None, color=None):
        for flag in (bold, italic, strike):
            check(flag is None or isinstance(flag, bool), 'E_FORMAT', '字体开关须为布尔值。')
        if isinstance(underline, bool):
            underline = 'single' if underline else 'none'
        check(underline in (None, 'none', 'single', 'double', 'singleAccounting', 'doubleAccounting'),
              'E_FORMAT', '下划线类型无效。')
        return tuple.__new__(cls, (as_text(name), _number(size, 1, 409), bold, italic,
                                   underline, strike, _color(color)))


class PatternFill(namedtuple('_Fill', 'pattern_type fg_color bg_color')):
    __slots__ = ()

    def __new__(cls, pattern_type='none', fg_color=None, bg_color=None):
        check(pattern_type in ('none', 'solid', 'mediumGray', 'darkGray', 'lightGray',
                               'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid',
                               'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown',
                               'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625'),
              'E_FORMAT', '填充模式无效。')
        return tuple.__new__(cls, (pattern_type, _color(fg_color), _color(bg_color)))


class Side(namedtuple('_Side', 'style color')):
    __slots__ = ()

    def __new__(cls, style=None, color=None):
        check(style in (None, 'none', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double',
                        'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot',
                        'mediumDashDotDot', 'slantDashDot'), 'E_FORMAT', '边框线型无效。')
        return tuple.__new__(cls, (style, _color(color)))


class Border(namedtuple('_Border', 'left right top bottom diagonal diagonal_up diagonal_down')):
    __slots__ = ()

    def __new__(cls, left=None, right=None, top=None, bottom=None, diagonal=None,
                diagonal_up=False, diagonal_down=False):
        sides = (left, right, top, bottom, diagonal)
        check(all(s is None or isinstance(s, Side) for s in sides), 'E_FORMAT', '边框必须使用 Side。')
        return tuple.__new__(cls, tuple(s or Side() for s in sides) + (diagonal_up, diagonal_down))


class Alignment(namedtuple('_Alignment', 'horizontal vertical wrap_text text_rotation indent')):
    __slots__ = ()

    def __new__(cls, horizontal=None, vertical=None, wrap_text=None, text_rotation=0, indent=0):
        check(horizontal in (None, 'general', 'left', 'center', 'right', 'fill', 'justify',
                             'centerContinuous', 'distributed') and
              vertical in (None, 'top', 'center', 'bottom', 'justify', 'distributed') and
              (wrap_text is None or isinstance(wrap_text, bool)) and is_integer(indent) and
              0 <= indent <= 250 and is_integer(text_rotation) and
              (0 <= text_rotation <= 180 or text_rotation == 255), 'E_FORMAT', '对齐格式无效。')
        return tuple.__new__(cls, (horizontal, vertical, wrap_text, text_rotation, indent))


Style = namedtuple('Style', 'font fill border alignment number_format')
DEFAULT = Style(Font(), PatternFill(), Border(), Alignment(), 'General')


class StylePool(object):
    """Stable source indices, immutable values and append-only changes."""

    def __init__(self, values=None):
        self._values = list(values or [DEFAULT])
        self._base = list(range(len(self._values)))
        self._index = {}
        for index, style in enumerate(self._values):
            self._index[(style, index)] = index

    def __getitem__(self, index):
        return self._values[index]

    def __len__(self):
        return len(self._values)

    def derive(self, index, field, value):
        if field == 'number_format':
            value = as_text(value)
            check(0 < len(value) <= 255, 'E_FORMAT', '数字格式长度无效。')
        else:
            check(isinstance(value, type(getattr(DEFAULT, field))), 'E_FORMAT', '样式对象类型无效。')
        updated = self[index]._replace(**{field: value})
        base = self._base[index]
        key = (updated, base)
        if key not in self._index:
            check(len(self) < 65490, 'E_LIMIT', '单元格格式过多。')
            self._index[key] = len(self)
            self._values.append(updated)
            self._base.append(base)
        return self._index[key]
