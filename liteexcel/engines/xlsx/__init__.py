# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from .reader import read
from ..excel import write
from .writer import prepare, validate


def capabilities():
    return dict(max_rows=1048576, max_columns=16384, max_text_units=32767,
                styles=True, formulas=True, images=('png', 'jpeg'),
                read_only=True, write_only=True, preserve=True)
