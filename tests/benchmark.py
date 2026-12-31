# -*- coding: utf-8 -*-
"""Linux smoke benchmark. Use a separate process per data set for peak RSS."""
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import resource
import shutil
import sys
import tempfile

from liteexcel import Workbook, load
from liteexcel.compat import range_iter


def row(index, unique):
    base = index * 10 if unique else 0
    return tuple('id-{0:06d}'.format(base + c) for c in range_iter(10))


def measure(unique, size, fmt):
    folder = tempfile.mkdtemp()
    try:
        output = os.path.join(folder, 'sample.' + fmt)
        # POSIX elapsed ticks are independent of VM wall-clock corrections on 2.7 too.
        start = os.times()[4]
        with Workbook(write_only=True) as book:
            for i in range_iter(size):
                book.active.append(row(i, unique))
            staged = book.active._spool.end
            report = book.save(output)
        saved = os.times()[4]
        with load(output, read_only=True) as book:
            rows = 0
            for values in book.active.iter_rows(values_only=True):
                if values != row(rows, unique):
                    raise AssertionError('row {0}'.format(rows + 1))
                rows += 1
        end = os.times()[4]
        if rows != size or report.row_count != size:
            raise AssertionError('unexpected number of rows')
        print('python={0} unique={1} rows={2} write_s={3:.2f} read_s={4:.2f} '
              'rss_KiB={5} spool_bytes={6} output_bytes={7} format={8}'.format(
                  sys.version.split()[0], unique, rows, saved - start, end - saved,
                  resource.getrusage(resource.RUSAGE_SELF).ru_maxrss, staged, os.path.getsize(output), fmt))
    finally:
        shutil.rmtree(folder)


if __name__ == '__main__':
    if len(sys.argv) < 2 or sys.argv[1] not in ('repeat', 'unique'):
        sys.exit('usage: python -m tests.benchmark repeat|unique [rows] [csv|xls|xlsx]')
    measure(sys.argv[1] == 'unique', int(sys.argv[2]) if len(sys.argv) > 2 else 100000,
            sys.argv[3] if len(sys.argv) > 3 else 'csv')
