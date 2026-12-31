# -*- coding: utf-8 -*-
"""Run with: python -m tests.cross_version /path/to/other/python"""
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import shutil
import subprocess
import sys
import tempfile
import datetime
import zipfile

from liteexcel import Workbook, load, Font, Image, ErrorValue
from tests.support import T01, FIXTURES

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
    path = os.path.join(directory, 'book.xlsx')
    with zipfile.ZipFile(os.path.join(FIXTURES, 'template.xlsx')) as template:
        png = template.read('xl/media/image1.png')
    title = '汇总\U0001f642'
    values = ('00123', False, 0, datetime.date(2026, 12, 30), ErrorValue('#N/A'), 'a\r\nb', '=2+3')
    if operation == 'write':
        with Workbook() as book:
            sheet = book.active
            sheet.title = title
            sheet.merge_cells('A1:B1')
            sheet['A1'] = '月度汇总'
            sheet['A1'].font = Font(name='宋体', size=14, bold=True)
            sheet.append(values)
            sheet['C3'].formula = '=C2+1'
            sheet.add_image(Image(png), 'D4')
            book.create_sheet('说明')['A1'] = '备注'
            book.save(path)
    else:
        with load(path) as book:
            sheet = book.active
            if not (book.sheet_names == [title, '说明'] and sheet.merged_cells == ('A1:B1',)
                    and sheet['A1'].font == Font(name='宋体', size=14, bold=True)
                    and next(sheet.iter_rows(min_row=2, values_only=True)) == values
                    and sheet['C3'].formula == '=C2+1' and sheet.images[0].anchor == 'D4'
                    and sheet.images[0].data == png):
                raise AssertionError('XLSX mismatch: ' + path)
    path = os.path.join(directory, 'book.xls')
    long_text = '跨记录\U0001f642' * 2500
    if operation == 'write':
        with Workbook() as book:
            sheet = book.active
            sheet.title = title
            sheet.merge_cells('A1:B1')
            sheet['A1'] = '月度汇总'
            sheet['A1'].font = Font(name='宋体', size=14, bold=True, color='285572')
            sheet.append(values)
            sheet['A3'] = long_text
            book.create_sheet('说明')['IV65536'] = '边界'
            book.save(path)
    else:
        with load(path) as book:
            sheet = book.active
            if not (book.sheet_names == [title, '说明'] and sheet.merged_cells == ('A1:B1',)
                    and sheet['A1'].font == Font(name='宋体', size=14, bold=True, color='285572')
                    and next(sheet.iter_rows(min_row=2, values_only=True)) == values
                    and sheet['A3'].value == long_text and book['说明']['IV65536'].value == '边界'):
                raise AssertionError('XLS mismatch: ' + path)
    print(sys.version.split()[0], operation, '8 CSV + 1 XLSX + 1 XLS OK')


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
