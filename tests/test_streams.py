# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import io
import os

from liteexcel import Workbook, load, convert
from tests.support import Files, contents, put


class Pipe(object):
    def __init__(self, data):
        self.stream = io.BytesIO(data)

    def read(self, size):
        return self.stream.read(min(3, size))


class ShortWriter(io.BytesIO):
    def write(self, data):
        return super(ShortWriter, self).write(data[:3])


class StreamTests(Files):
    def test_named_input_can_use_extension_without_transferring_ownership(self):
        put(self.src, b'original,001\r\n')
        with io.open(self.src, 'rb') as raw:
            with load(raw, read_only=True) as book:
                self.assertEqual(next(book.active.iter_rows(values_only=True)), ('original', '001'))
            self.assertFalse(raw.closed)

    def test_lazy_reader_partial_iteration_and_close(self):
        raw = io.BytesIO(b'prefix' + b'abc,def\r\n' * 20000)
        raw.seek(6)
        with load(raw, format='csv', read_only=True) as book:
            self.assertLess(raw.tell(), 100000)
            self.assertIsNone(book.active.max_row)
            items = book.active.iter_rows()
            first = next(items)
            self.assertEqual((first[1].coordinate, first[1].value), ('B1', 'def'))
            self.assertLess(raw.tell(), 100000)
            with self.fails('E_READ_ONLY'):
                first[1].value = 'bad'
            with self.fails('E_READ_ONLY'):
                book.active.append(['bad'])
            with self.fails('E_READ_ONLY'):
                book.create_sheet('other')
        self.assertFalse(raw.closed)
        with self.fails('E_CLOSED'):
            next(items)

    def test_iterators_do_not_share_cursor_and_use_closed_ranges(self):
        records = ['{0},item\n'.format(i) for i in range(5000)]
        with load(io.BytesIO(''.join(records).encode('utf-8')), format='csv', read_only=True) as book:
            ws = book.active
            one = ws.iter_rows(values_only=True)
            two = ws.iter_rows(3001, 1, 4000, 1, values_only=True)
            for i, (a, b) in enumerate(zip(one, two)):
                self.assertEqual((a[0], b[0]), (str(i), str(i + 3000)))
            self.assertEqual(i, 999)
            last = ws.iter_rows(5000, 2, 5001, 3, values_only=True)
            self.assertEqual(list(last), [('item', None), (None, None)])

    def test_nonseekable_input_is_staged_once_and_replayable(self):
        data = '测试,"a\nb",\r\n\r\n'.encode('utf-8-sig')
        raw = Pipe(data)
        with load(raw, format='csv', read_only=True) as book:
            for _ in range(2):
                self.assertEqual(list(book.active.iter_rows(values_only=True)), [('测试', 'a\nb', ''), ()])
            book.save(self.dst, encoding='utf-8-sig')
        self.assertEqual(contents(self.dst), data)
        self.assertFalse(raw.stream.closed)
        with self.fails('E_LIMIT'):
            load(Pipe(data), format='csv', limits={'max_input_bytes': len(data) - 1})

    def test_lazy_errors_have_context_and_do_not_publish(self):
        put(self.src, b'good\r\nnext\r\n"broken')
        with load(self.src, read_only=True) as book:
            self.assertEqual(next(book.active.iter_rows(values_only=True)), ('good',))
            error = book.plan_save(self.dst).errors[0]
            self.assertEqual((error.code, error.format, error.sheet), ('E_CORRUPT', 'csv', 'Sheet1'))
            with self.fails('E_CORRUPT'):
                book.save(self.dst)
        self.assertFalse(os.path.exists(self.dst))
        os.unlink(self.src)

    def test_write_only_replays_after_failed_preflight_and_append(self):
        with Workbook(write_only=True, limits={'max_columns': 3}) as book:
            ws = book.active
            ws.append(['名字', '编号'])
            with self.fails('E_LIMIT'):
                ws.append(['a', 'b', 'c', 'd'])
            with self.fails('E_WRITE_ONLY'):
                ws['A1'] = 'changed'
            with self.fails('E_WRITE_ONLY'):
                ws.iter_rows()
            with self.fails('E_ENCODING'):
                book.save(self.dst, encoding='ascii')
            ws.append(['姓名', '00123', None])
            ws.append([])
            ws.append([''])
            self.assertEqual((ws.max_row, ws.max_column), (4, 3))
            first = book.save(self.dst)
            self.assertEqual(first.changes['blank_to_text'], 1)
            ws.append(['=text', True])
            second = book.save(self.src, safe_text=True)
            self.assertEqual(second.row_count, 5)
            self.assertEqual(contents(self.src), contents(self.dst) + b"'=text,TRUE\r\n")

    def test_binary_output_stream_short_writes_and_ownership(self):
        src = io.BytesIO('编号;00123;甲\n'.encode('gb18030'))
        dst = ShortWriter()
        opts = dict(format='csv', read_only=True, delimiter=';', encoding='gb18030')
        report = convert(src, dst, read_options=opts, format='csv', delimiter=',')
        self.assertFalse(src.closed or dst.closed)
        self.assertEqual(dst.getvalue(), '编号,00123,甲\r\n'.encode('utf-8'))
        self.assertEqual(report.byte_count, len(dst.getvalue()))
        with self.fails('E_FORMAT'):
            Workbook().save(io.BytesIO())

    def test_source_and_sink_must_be_distinct(self):
        for read_only in (False, True):
            raw = io.BytesIO(b'item,2\r\n')
            with load(raw, format='csv', read_only=read_only) as book:
                with self.fails('E_CONFLICT'):
                    book.save(raw, format='csv')
            self.assertEqual(raw.getvalue(), b'item,2\r\n')
