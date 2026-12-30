# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import sys


class LiteExcelError(Exception):
    """A public diagnostic. Messages never contain the offending field data."""

    def __init__(self, code, message, format=None, sheet=None, cell=None,
                 part=None, offset=None):
        super(LiteExcelError, self).__init__(message)
        self.code = code
        self.message = message
        self.format = format
        self.sheet = sheet
        self.cell = cell
        self.part = part
        self.offset = offset
        self.plan = None

    def __unicode__(self):
        where = [item for item in (self.format, self.sheet, self.cell) if item]
        suffix = ' ({0})'.format('!'.join(where)) if where else ''
        return '{0}: {1}{2}'.format(self.code, self.message, suffix)

    def __str__(self):
        text = self.__unicode__()
        return text.encode('utf-8') if sys.version_info[0] == 2 else text


def check(condition, code, message, **location):
    if not condition:
        raise LiteExcelError(code, message, **location)
