# -*- coding: utf-8 -*-
"""Row adapters and workbook-level checks shared by Excel formats."""
from __future__ import absolute_import, division, print_function, unicode_literals

import io

from ..core.dates import ExcelLeapDay, parse_iso, to_serial
from ..core.values import ErrorValue, Formula
from ..errors import check
from ..storage.transaction import write_all


class StreamRow(list):
    pass


def unpack_field(field):
    name, text = field
    if name == 'blank':
        return None
    if name == 'boolean':
        return text == 'TRUE'
    if name == 'error':
        return ErrorValue(text)
    if name == 'formula':
        return Formula(text)
    if name == 'number':
        return float(text) if any(ch in text for ch in '.Ee') else int(text)
    if name == 'date':
        if text.startswith('1900-02-29'):
            return ExcelLeapDay(60 + (to_serial(parse_iso(text[11:]), 1900) if len(text) > 10 else 0))
        return parse_iso(text)
    return text


def iter_sheet_rows(sheet):
    if sheet._spool is not None:
        for row, fields in enumerate(sheet._spool, 1):
            yield row, {c: unpack_field(field) for c, field in enumerate(fields, 1)}, {}
        for row in sorted(r for r in sheet.row_dimensions.data if r > sheet._height):
            yield row, {}, {}
    elif sheet._stream_rows is not None:
        for row, values in enumerate(sheet._stream_rows(), 1):
            yield row, {c: value for c, value in enumerate(values, 1) if value is not None}, getattr(values, 'styles', {})
    else:
        by_row = {}
        for (row, col), index in sheet._styles.items():
            by_row.setdefault(row, {})[col] = index
        for row in sorted(set(sheet._widths) | set(sheet.row_dimensions.data) | set(by_row)):
            yield row, sheet._rows.get(row, {}), by_row.get(row, {})


def validate_merges(sheet, rows, cols):
    # Sweep row start/end events; track occupied columns as a bit set.
    events = []
    for region in sheet._merges:
        check(region.r2 <= rows and region.c2 <= cols, 'E_LIMIT', '合并区域越界。')
        events.extend([(region.r1, 1, region), (region.r2 + 1, 0, region)])
    occupied = 0
    for _, entering, region in sorted(events):
        mask = ((1 << (region.c2 - region.c1 + 1)) - 1) << (region.c1 - 1)
        if entering:
            check(not occupied & mask, 'E_CORRUPT', '合并范围重叠。', sheet=sheet.title, cell=region.ref)
            occupied |= mask
        else:
            occupied &= ~mask


def copy_stream(source, target, maximum):
    total = 0
    while True:
        block = source.read(65536)
        if not block:
            return total
        total += len(block)
        check(total <= maximum, 'E_LIMIT', '输出超过字节限额。')
        write_all(target, block)


def write(archive, handle, plan):
    archive.seek(0)
    return plan.row_count, copy_stream(archive, handle, plan.byte_count)


def verify_output(path, archive):
    archive.seek(0)
    if path is not None:
        with io.open(path, 'rb') as saved:
            while True:
                block = archive.read(65536)
                check(block == saved.read(65536), 'E_CORRUPT', '临时输出与保存计划不一致。')
                if not block:
                    break
