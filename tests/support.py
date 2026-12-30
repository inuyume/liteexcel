# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import io
import os
import shutil
import tempfile
import unittest
from contextlib import contextmanager

from liteexcel import LiteExcelError

FIXTURES = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fixtures')
T01 = [('编号', '备注', '空列'), ('00123', ' 北京,上海 ', ''),
       ('他说"好"', '上行\r\n下行', '尾'), (), ('',), ('', '末尾', '', ''),
       ('=2+3', ' FALSE ', '2026-12-30')]


def contents(path):
    with io.open(path, 'rb') as src:
        return src.read()


def put(path, data):
    with io.open(path, 'wb') as dst:
        dst.write(data)


class Case(unittest.TestCase):
    @contextmanager
    def fails(self, code):
        with self.assertRaises(LiteExcelError) as caught:
            yield
        self.assertEqual(caught.exception.code, code)


class Files(Case):
    def setUp(self):
        self.directory = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.directory)
        self.src = os.path.join(self.directory, 'source.csv')
        self.dst = os.path.join(self.directory, 'result.csv')
