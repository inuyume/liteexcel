# -*- coding: utf-8 -*-
"""Run with: python -m tests.cross_version /path/to/other/python"""
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import shutil
import subprocess
import sys
import tempfile

from liteexcel import Workbook, load
from tests.support import T01

ROWS = T01 + [('更多', '\U0001f642', 'a\rb', 'x\ny', 'x\\y', 'z"q')]


def run(directory, operation):
    for enc in ('utf-8', 'utf-8-sig', 'utf-16', 'gb18030'):
        for escaped in (False, True):
            options = dict(encoding=enc)
            if escaped:
                options.update(delimiter=';', doublequote=False, escapechar='\\')
            path = os.path.join(directory, enc + str(int(escaped)) + '.csv')
            if operation == 'write':
                with Workbook(write_only=True) as book:
                    for row in ROWS:
                        book.active.append(row)
                    book.save(path, **options)
            else:
                with load(path, read_only=True, **options) as book:
                    rows = list(book.active.iter_rows(values_only=True))
                    if rows != ROWS:
                        raise AssertionError('CSV mismatch: ' + path)
    print(sys.version.split()[0], operation, '8 files OK')


def cross_version(other):
    for writer, reader in ((sys.executable, other), (other, sys.executable)):
        folder = tempfile.mkdtemp()
        try:
            for executable, operation in ((writer, 'write'), (reader, 'read')):
                subprocess.check_call([executable, '-B', '-S', '-m', 'tests.cross_version',
                                       folder, operation])
        finally:
            shutil.rmtree(folder)


if __name__ == '__main__':
    if len(sys.argv) == 2:
        cross_version(sys.argv[1])
    elif len(sys.argv) == 3:
        run(*sys.argv[1:])
    else:
        sys.exit('usage: python -m tests.cross_version /path/to/other/python')
