# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from ..excel import write
from .reader import read
from .writer import prepare, validate


def capabilities():
    return dict(max_rows=65536, max_columns=256, max_text_units=32767, max_styles=4050,
                palette_size=56, styles=True, formulas=False, images=(),
                read_only=True, write_only=True, preserve=True)
