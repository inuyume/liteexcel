# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime
import math
from collections import namedtuple

from ..compat import as_text, binary_type, integer_types, text_type, utf8
from ..errors import LiteExcelError, check


class ErrorValue(namedtuple('_ErrorValue', 'code')):
    __slots__ = ()

    def __new__(cls, code):
        code = as_text(code)
        check(code in ('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?',
                       '#NUM!', '#N/A', '#GETTING_DATA'), 'E_FORMAT', '未知的错误值。')
        return tuple.__new__(cls, (code,))


class Formula(namedtuple('_Formula', 'text')):
    """Explicit expression text; a new formula has no source cache."""
    __slots__ = ()

    def __new__(cls, text):
        text = as_text(text)
        check(text.startswith('=') and text[1:].strip(), 'E_FORMAT', '公式须以 = 开头并含有表达式。')
        return tuple.__new__(cls, (text,))


def kind(value):
    if value is None:
        return 'blank'
    if isinstance(value, bool):
        return 'boolean'
    if isinstance(value, integer_types + (float,)):
        return 'number'
    if isinstance(value, text_type):
        return 'text'
    if isinstance(value, (datetime.date, datetime.time)):
        return 'date'
    if isinstance(value, ErrorValue):
        return 'error'
    if isinstance(value, Formula):
        return 'formula'
    raise LiteExcelError('E_UNSUPPORTED', '不支持该单元格值类型。')


def display_value(value):
    return value.text if isinstance(value, Formula) else value


def field_text(value):
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, ErrorValue):
        return value.code
    if isinstance(value, Formula):
        return value.text
    if isinstance(value, (datetime.date, datetime.time)):
        return as_text(value.isoformat())
    if isinstance(value, float):
        return as_text(repr(value))
    try:
        return text_type(value)
    except ValueError:
        raise LiteExcelError('E_LIMIT', '数字超出解释器允许的文本长度。')


def normalize(value, limits):
    if isinstance(value, binary_type):
        value = as_text(value)
    value_kind = kind(value)
    if value_kind == 'date':
        check(getattr(value, 'tzinfo', None) is None, 'E_UNSUPPORTED', '不自动推断或转换时区。')
    if isinstance(value, float):
        check(not math.isnan(value) and not math.isinf(value), 'E_FORMAT', '需要有限数值。')
    if value_kind in ('text', 'formula'):
        text = display_value(value)
        check('\x00' not in text, 'E_FORMAT', '文本不能包含 NUL。')
        check(len(utf8(text)) <= limits.max_field_bytes, 'E_LIMIT', '字段超过字节限额。')
    return value
