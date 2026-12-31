# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime as dt
import re
from collections import namedtuple

from ..errors import LiteExcelError, check

BUILTIN = {
    0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%',
    11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'mm-dd-yy', 15: 'd-mmm-yy',
    16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm',
    21: 'h:mm:ss', 22: 'm/d/yy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
    39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss',
    46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
}


class ExcelLeapDay(namedtuple('_ExcelLeapDay', 'serial')):
    """The fictitious 1900-02-29, including its optional time of day."""
    __slots__ = ()

    def __new__(cls, serial=60):
        check(60 <= serial < 61, 'E_FORMAT', '虚构闰日序列值必须在 [60, 61) 内。')
        return tuple.__new__(cls, (serial,))

    def isoformat(self):
        fraction = self.serial - 60
        return '1900-02-29' + ('T' + _time(fraction).isoformat() if fraction else '')


def _time(fraction):
    return (dt.datetime.min + dt.timedelta(days=fraction)).time()


def date_kind(code):
    code = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.', '', code.split(';')[0].lower())
    day = 'y' in code or 'd' in code
    time = 'h' in code or 's' in code
    if day and time:
        return 'datetime'
    if time:
        return 'time'
    if day or 'm' in code:
        return 'date'


def date_format(value):
    if isinstance(value, dt.time):
        return 'hh:mm:ss'
    if isinstance(value, dt.datetime) or (isinstance(value, ExcelLeapDay) and value.serial != 60):
        return 'yyyy-mm-dd hh:mm:ss'
    return 'yyyy-mm-dd'


def from_serial(number, system, mode):
    if not mode:
        return number
    if system == 1900 and 60 <= number < 61:
        return ExcelLeapDay(number)
    if mode == 'time' and 0 <= number < 1:
        return _time(number)
    try:
        base = dt.datetime(system, 1, 1)
        if system == 1900:
            number -= 2 if number >= 61 else 1
        date = base + dt.timedelta(days=number)
    except (OverflowError, ValueError):
        raise LiteExcelError('E_LIMIT', '日期序列超出范围。')
    return date.date() if mode == 'date' and date.time() == dt.time() else date


def to_serial(value, system):
    if isinstance(value, ExcelLeapDay):
        check(system == 1900, 'E_LOSS', '1904 日期系统不能表示 1900 年虚构闰日。')
        return value.serial
    if isinstance(value, dt.time):
        return ((value.hour * 60 + value.minute) * 60 + value.second + value.microsecond / 1e6) / 86400
    if not isinstance(value, dt.datetime):
        value = dt.datetime.combine(value, dt.time())
    days = (value - dt.datetime(system, 1, 1)).total_seconds() / 86400
    if system == 1900:
        days += 2 if value >= dt.datetime(1900, 3, 1) else 1
    return days


def parse_iso(text):
    match = re.match(r'^(?:(\d{4})-(\d\d)-(\d\d)[T ]?)?(?:(\d\d):(\d\d)(?::(\d\d)(?:\.(\d{1,6}))?)?)?$', text)
    check(match and text, 'E_CORRUPT', '日期文本无效或带有不支持的时区。')
    year, month, day, hour, minute, sec, us = match.groups()
    if year:
        date = dt.date(int(year), int(month), int(day))
        if not hour:
            return date
    time = dt.time(int(hour), int(minute), int(sec or 0), int((us or '').ljust(6, '0')))
    return dt.datetime.combine(date, time) if year else time
