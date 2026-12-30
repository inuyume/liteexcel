# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import errno
import io
import os
from contextlib import contextmanager

from liteexcel import Workbook, load
from liteexcel.engines import csv_engine
from tests.support import Files, contents, put


@contextmanager
def replaced(obj, name, replacement):
    old = getattr(obj, name)
    setattr(obj, name, replacement)
    try:
        yield
    finally:
        setattr(obj, name, old)


class TransactionTests(Files):
    def setUp(self):
        super(TransactionTests, self).setUp()
        put(self.src, b'original,001\r\n')

    def test_default_no_overwrite_and_explicit_atomic_replace(self):
        with load(self.src) as book:
            book.active['A1'] = 'edited'
            self.assertEqual(book.plan_save(self.src).errors[0].code, 'E_CONFLICT')
            with self.fails('E_CONFLICT'):
                book.save(self.src, strict=False)
            self.assertEqual(contents(self.src), b'original,001\r\n')
            if os.name != 'posix' and not hasattr(os, 'replace'):
                with self.fails('E_UNSUPPORTED'):
                    book.save(self.src, overwrite=True)
                return
            book.save(self.src, overwrite=True)
            self.assertEqual(contents(self.src), b'edited,001\r\n')
            book.active['B1'] = 'new'
            book.save(self.src, overwrite=True)
            self.assertEqual(contents(self.src), b'edited,new\r\n')
        self.assertEqual(os.listdir(self.directory), ['source.csv'])

    def test_dry_run_does_not_reserve_target_or_authorize_stale_write(self):
        with load(self.src) as book:
            plan = book.plan_save(self.dst)
            self.assertTrue(plan.ok)
            self.assertEqual(os.listdir(self.directory), ['source.csv'])
            book.active['A1'] = 'modified'
            self.assertNotEqual(plan.revision, book.revision)
            book.save(self.dst)
        self.assertEqual(contents(self.dst), b'modified,001\r\n')
        self.assertEqual(contents(self.src), b'original,001\r\n')

    def test_external_source_change_blocks_commit(self):
        stamp = (1600000000, 1600000000)
        os.utime(self.src, stamp)
        with load(self.src) as book:
            book.active['A1'] = 'local'
            self.assertTrue(book.plan_save(self.dst).ok)
            put(self.src, b'other editor\r\n')
            os.utime(self.src, stamp)
            with self.fails('E_CONFLICT'):
                book.save(self.dst)
            with self.fails('E_CONFLICT'):
                book.save(self.src, overwrite=True)
        self.assertEqual(contents(self.src), b'other editor\r\n')
        self.assertFalse(os.path.exists(self.dst))

    def test_write_failure_cleans_temporary_and_preserves_both_files(self):
        put(self.dst, b'existing')

        def disk_full(handle, data):
            handle.write(data[:1])
            raise IOError(errno.ENOSPC, 'no space left')

        with load(self.src) as book:
            book.active.append(['two'])
            with replaced(csv_engine, 'write_all', disk_full):
                with self.fails('E_IO'):
                    book.save(self.dst, overwrite=True)
        self.assertEqual(contents(self.dst), b'existing')
        self.assertEqual(contents(self.src), b'original,001\r\n')
        self.assertEqual(sorted(os.listdir(self.directory)), ['result.csv', 'source.csv'])

    def test_same_size_corruption_is_found_by_rereading(self):
        def damaged(handle, data):
            handle.write(data.replace(b'original', b'corrupt!'))

        with load(self.src) as book:
            with replaced(csv_engine, 'write_all', damaged):
                with self.fails('E_CORRUPT'):
                    book.save(self.dst)
        self.assertEqual(os.listdir(self.directory), ['source.csv'])

    def test_target_created_during_write_survives(self):
        original = csv_engine.validate

        def validate(*args):
            original(*args)
            put(self.dst, b'other editor')

        with load(self.src) as book:
            with replaced(csv_engine, 'validate', validate):
                with self.fails('E_CONFLICT'):
                    book.save(self.dst)
        self.assertEqual(contents(self.dst), b'other editor')
        self.assertEqual(sorted(os.listdir(self.directory)), ['result.csv', 'source.csv'])

    def test_same_size_target_rewrite_during_validation_is_detected(self):
        original = csv_engine.validate
        stamp = (1600000000, 1600000000)
        put(self.dst, b'first')
        os.utime(self.dst, stamp)

        def validate(*args):
            original(*args)
            put(self.dst, b'later')
            os.utime(self.dst, stamp)

        with load(self.src) as book:
            with replaced(csv_engine, 'validate', validate):
                with self.fails('E_CONFLICT'):
                    book.save(self.dst, overwrite=True)
        self.assertEqual(contents(self.dst), b'later')
        self.assertEqual(sorted(os.listdir(self.directory)), ['result.csv', 'source.csv'])

    def test_revision_checked_between_validation_and_commit(self):
        original = csv_engine.validate
        with load(self.src) as book:
            def changed(*args):
                original(*args)
                book.active['B1'] = 'updated'

            with replaced(csv_engine, 'validate', changed):
                with self.fails('E_CONFLICT'):
                    book.save(self.dst)
        self.assertEqual(os.listdir(self.directory), ['source.csv'])

    def test_no_implicit_save_and_unicode_paths(self):
        name = os.path.join(self.directory, '明细表.csv')
        with load(self.src) as book:
            book.active['B1'] = '中文'
            book.save(name)
            book.active['B1'] = 'changed'
        with io.open(name, 'rb') as handle:
            self.assertEqual(handle.read(), 'original,中文\r\n'.encode('utf-8'))
        self.assertEqual(contents(self.src), b'original,001\r\n')

    def test_stream_io_error_reported_without_closing_sink(self):
        class FailedOutput(io.BytesIO):
            def write(self, data):
                raise IOError(errno.ENOSPC, 'full')

        stream = FailedOutput()
        with Workbook() as book:
            book.active.append(['hello'])
            with self.fails('E_IO'):
                book.save(stream, format='csv')
        self.assertFalse(stream.closed)
