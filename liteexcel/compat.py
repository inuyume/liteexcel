# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import re
import sys

from .errors import LiteExcelError, check

PY2 = sys.version_info[0] == 2
if PY2:
    text_type, binary_type = unicode, str
    integer_types = (int, long)
    range_iter = xrange
else:
    text_type, binary_type = str, bytes
    integer_types = (int,)
    range_iter = range


def byte_value(value):
    return value if isinstance(value, int) else ord(value)


def is_integer(value):
    return isinstance(value, integer_types) and not isinstance(value, bool)


def as_text(value):
    if isinstance(value, binary_type):
        try:
            return value.decode('utf-8')
        except UnicodeError:
            raise LiteExcelError('E_ENCODING', '文本参数必须是 Unicode 或 UTF-8 字节。')
    check(isinstance(value, text_type), 'E_FORMAT', '需要文本参数。')
    return value


def utf8(text):
    # A wide Python 2 build can encode isolated surrogate code points.
    try:
        data = text.encode('utf-8')
        if PY2 and b'\xed' in data and re.search(b'\xed[\xa0-\xbf]', data):
            raise UnicodeError()
        return data
    except UnicodeError:
        raise LiteExcelError('E_ENCODING', '文本含孤立的 Unicode 代理项。')


def utf16_length(text):
    utf8(text)
    return len(text.encode('utf-16-le')) // 2


def path_of(value):
    """Return an absolute Unicode path, or None for a file-like object."""
    if hasattr(value, '__fspath__'):
        value = value.__fspath__()
    if not isinstance(value, (text_type, binary_type)):
        return None
    encoding = sys.getfilesystemencoding() or 'ascii'
    try:
        if isinstance(value, binary_type):
            value = value.decode(encoding)
        check(value and '\x00' not in value, 'E_FORMAT', '文件路径无效。')
        path = os.path.abspath(value)
        if os.name != 'nt':
            path.encode(encoding)
        return path
    except UnicodeError:
        raise LiteExcelError('E_ENCODING', '文件系统无法表示该路径。')
