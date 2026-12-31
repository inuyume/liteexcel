# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import sys
from collections import namedtuple

from .compat import is_integer
from .errors import LiteExcelError, check

MIB = 1024 * 1024


class Limits(namedtuple('_Limits', 'max_input_bytes max_output_bytes max_field_bytes '
                        'max_row_bytes max_rows max_columns max_cells max_parts '
                        'max_part_bytes max_uncompressed_bytes max_image_bytes '
                        'max_media_bytes max_xml_depth max_shared_strings max_biff_records')):
    """Immutable per-workbook budgets. Text limits use the UTF-8 byte length."""

    __slots__ = ()

    def __new__(cls, max_input_bytes=512 * MIB, max_output_bytes=512 * MIB,
                max_field_bytes=MIB, max_row_bytes=8 * MIB, max_rows=1048576,
                max_columns=16384, max_cells=10000000, max_parts=4096,
                max_part_bytes=128 * MIB, max_uncompressed_bytes=512 * MIB,
                max_image_bytes=16 * MIB, max_media_bytes=64 * MIB,
                max_xml_depth=128, max_shared_strings=2000000, max_biff_records=12000000):
        values = (max_input_bytes, max_output_bytes, max_field_bytes,
                  max_row_bytes, max_rows, max_columns, max_cells, max_parts,
                  max_part_bytes, max_uncompressed_bytes, max_image_bytes,
                  max_media_bytes, max_xml_depth, max_shared_strings, max_biff_records)
        for value in values:
            check(is_integer(value) and 0 < value < sys.maxsize, 'E_LIMIT',
                  '配额必须为正整数且小于平台索引上限。')
        return tuple.__new__(cls, values)

    @classmethod
    def resolve(cls, value):
        if isinstance(value, cls):
            return cls(*value)
        if value is None:
            return cls()
        if isinstance(value, dict):
            try:
                return cls(**value)
            except TypeError:
                pass
        raise LiteExcelError('E_LIMIT', '限额必须是 Limits 或含有效限额名的字典。')
