# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import codecs
import csv
import datetime
import io
import os

from liteexcel import Workbook, ErrorValue, Limits, load, convert, LiteExcelError
from tests.support import Files, T01, FIXTURES, contents


class CsvTests(Files):
    def test_t01_external_bytes_and_shape(self):
        for enc in ('utf-8-sig', 'gb18030'):
            origin = os.path.join(FIXTURES, 't01-' + enc + '.csv')
            for read_only in (True, False):
                options = {} if enc == 'utf-8-sig' else {'encoding': enc}
                with load(origin, read_only=read_only, **options) as book:
                    rows = list(book.active.iter_rows(values_only=True))
                    self.assertEqual(rows, T01)
                    report = book.save(self.dst, encoding=enc, overwrite=True)
                    self.assertEqual(report.row_count, 7)
                    self.assertEqual(report.sheet_count, 1)
                    self.assertEqual(report.changes, {})
                    self.assertEqual(contents(self.dst), contents(origin))
            self.assertEqual(os.listdir(self.directory), ['result.csv'])

    def test_native_utf8_and_bom_per_output_not_per_record(self):
        for write_only in (True, False):
            with Workbook(write_only=write_only) as book:
                for row in T01:
                    book.active.append(row)
                for enc in ('utf-8', 'utf-8-sig', 'utf-16', 'gb18030'):
                    output = io.BytesIO()
                    report = book.save(output, format='csv', encoding=enc)
                    self.assertEqual(report.byte_count, len(output.getvalue()))
                    self.assertEqual(output.getvalue().count(codecs.BOM_UTF8), int(enc == 'utf-8-sig'))
                    if enc == 'utf-16':
                        self.assertEqual(output.getvalue().count(codecs.BOM_UTF16), 1)
                    output.seek(0)
                    with load(output, format='csv', encoding=enc) as copy:
                        self.assertEqual(list(copy.active.iter_rows(values_only=True)), T01)
                    self.assertFalse(output.closed)

    def test_empty_input_blank_records_and_no_final_newline(self):
        for raw, expected, encoded in ((b'', [], b''), (codecs.BOM_UTF8, [], b''),
                                       (b'\n', [()], b'\r\n'), (b'""', [('',)], b'""\r\n'),
                                       (b',,\r\n ,a,', [('', '', ''), (' ', 'a', '')], b',,\r\n ,a,\r\n')):
            with load(io.BytesIO(raw), format='csv') as book:
                self.assertEqual(list(book.active.iter_rows(values_only=True)), expected)
                output = io.BytesIO()
                book.save(output, format='csv')
                self.assertEqual(output.getvalue(), encoded)

    def test_field_starting_with_literal_bom_survives_default_load(self):
        with Workbook() as book:
            book.active.append(['\ufeffhello', '\ufeff'])
            book.save(self.dst)
        with load(self.dst) as copy:
            self.assertEqual(next(copy.active.iter_rows(values_only=True)), ('\ufeffhello', '\ufeff'))

    def test_delimiter_quote_escape_and_newline_interop(self):
        row = ('中文', "a'b;", 'quoted"', 'x\\y', 'path\\', 'line\rbreak\nend\r\n', '')
        for quoting in (csv.QUOTE_MINIMAL, csv.QUOTE_ALL, csv.QUOTE_NONE):
            opts = dict(delimiter=';', quotechar="'", quoting=quoting, doublequote=False,
                        escapechar='\\', lineterminator='\n')
            with Workbook() as book:
                book.active.append(row)
                book.active.append(['second'])
                book.save(self.src, overwrite=True, **opts)
            self.assertTrue(contents(self.src).endswith(b'\n'))
            self.assertFalse(contents(self.src).endswith(b'\r\n'))
            with load(self.src, **opts) as book:
                self.assertEqual(list(book.active.iter_rows(values_only=True)), [row, ('second',)])
                book.active['A2'] = 'new;value'
                book.save(self.dst, overwrite=True)
            with load(self.dst, **opts) as copy:
                self.assertEqual(list(copy.active.iter_rows(values_only=True)), [row, ('new;value',)])

    def test_csv_projection_and_safe_text(self):
        with Workbook() as book:
            ws = book.active
            ws.append([None, False, True, 0, -7.5, datetime.date(2026, 12, 30),
                       datetime.datetime(2026, 12, 30, 18, 2, 3), ErrorValue('#N/A')])
            ws.append(['=1+1', ' +test', '-5', '@a', '\tcmd', '\rdata', 'ok'])
            preview = book.plan_save(self.dst, safe_text=True)
            self.assertFalse(os.path.exists(self.dst))
            self.assertEqual(preview.changes['number_to_text'], 2)
            self.assertEqual(preview.changes['blank_to_text'], 1)
            self.assertEqual(preview.changes['safe_text'], 6)
            self.assertEqual(preview.samples['safe_text'][0], 'A2')
            report = book.save(self.dst, safe_text=True)
            self.assertEqual(preview.changes, report.changes)
            self.assertEqual(report.warnings[0].code, 'W_SAFE_TEXT')
            self.assertEqual(ws['A2'].value, '=1+1')
        with load(self.dst) as book:
            rows = list(book.active.iter_rows(values_only=True))
            self.assertEqual(rows[0], ('', 'FALSE', 'TRUE', '0', '-7.5', '2026-12-30',
                                       '2026-12-30T18:02:03', '#N/A'))
            self.assertEqual(rows[1], ("'=1+1", "' +test", "'-5", "'@a", "'\tcmd", "'\rdata", 'ok'))

    def test_sheet_selection_and_formula_policy(self):
        with Workbook() as book:
            book.active.title = '明细'
            book.create_sheet('说明')['A1'] = '仅供测试'
            book.active['B4'].formula = '=SUM(B2:B3)'
            opts = dict(projection='values')
            self.assertEqual(book.plan_save(self.dst, **opts).errors[0].code, 'E_SHEET_REQUIRED')
            opts['sheet'] = '明细'
            with self.fails('E_LOSS'):
                book.save(self.dst, strict=False, **opts)
            with self.assertRaises(LiteExcelError) as caught:
                book.save(self.dst, formula_mode='cached', **opts)
            error = caught.exception
            self.assertEqual((error.code, error.sheet, error.cell), ('E_CACHE_MISSING', '明细', 'B4'))
            self.assertFalse(error.plan.ok)
            self.assertFalse(os.path.exists(self.dst))
            report = book.save(self.dst, formula_mode='text', **opts)
            self.assertEqual(report.changes['omitted_sheets'], 1)
            self.assertEqual(contents(self.dst), b'\r\n\r\n\r\n,=SUM(B2:B3)\r\n')
        with load(self.dst) as copy:
            self.assertEqual(copy.active['B4'].kind, 'text')

    def test_convert_has_independent_input_and_output_options(self):
        origin = os.path.join(FIXTURES, 't01-gb18030.csv')
        report = convert(origin, self.dst, read_options={'encoding': 'gb18030', 'read_only': True},
                         delimiter='\t', lineterminator='\n', encoding='utf-8')
        self.assertEqual(report.row_count, len(T01))
        self.assertTrue(contents(self.dst).startswith('编号\t备注\t空列\n'.encode('utf-8')))
        with load(self.dst, delimiter='\t', preserve=False) as copy:
            self.assertEqual(list(copy.active.iter_rows(values_only=True)), T01)
            self.assertEqual(copy.plan_save(self.src).mode, 'rebuild')
            with self.fails('E_UNSUPPORTED'):
                copy.save(self.src, mode='preserve')

    def test_explicit_encoding_loss_and_safe_text_order(self):
        with Workbook() as book:
            book.active.append(['中文=2+3', 'ok'])
            opts = dict(encoding='ascii', safe_text=True)
            plan = book.plan_save(self.dst, **opts)
            self.assertEqual(plan.errors[0].code, 'E_ENCODING')
            self.assertEqual(plan.errors[0].cell, 'A1')
            with self.fails('E_ENCODING'):
                book.save(self.dst, **opts)
            self.assertFalse(os.path.exists(self.dst))
            report = book.save(self.dst, errors='ignore', **opts)
            self.assertEqual(report.changes['encoding_ignore'], 1)
            self.assertEqual(contents(self.dst), b"'=2+3,ok\r\n")

    def test_invalid_dialects_and_unrepresentable_empty_field(self):
        for options in (dict(delimiter='，'), dict(delimiter='\r'), dict(quotechar=','),
                        dict(escapechar='"'), dict(quoting=csv.QUOTE_NONNUMERIC),
                        dict(quoting=csv.QUOTE_NONE), dict(doublequote=False),
                        dict(lineterminator='\r'), dict(ignore_spaces=True)):
            with self.fails('E_FORMAT'):
                load(io.BytesIO(), format='csv', **options)
            self.assertEqual(Workbook().plan_save(self.dst, **options).errors[0].code, 'E_FORMAT')
        with Workbook() as book:
            book.active.append([''])
            with self.fails('E_LOSS'):
                book.save(self.dst, quoting=csv.QUOTE_NONE, escapechar='\\')
        self.assertFalse(os.path.exists(self.dst))

    def test_reject_binary_malformed_and_truncated_records(self):
        for raw, code in ((b'abc\x00d', 'E_FORMAT'), (b'PK\x03\x04', 'E_FORMAT'),
                          (b'\x01\x02\x03\x04', 'E_FORMAT'), (b'"text\n', 'E_CORRUPT'),
                          (b'\xef\xbb', 'E_ENCODING'), (b'\xff', 'E_ENCODING'),
                          (b'\xed\xa0\x80', 'E_ENCODING')):
            with self.fails(code):
                load(io.BytesIO(raw), format='csv')
        for enc in ('bad-encoding', 'base64', 'punycode'):
            with self.fails('E_ENCODING'):
                load(io.BytesIO(), format='csv', encoding=enc)
        with self.fails('E_FORMAT'):
            load(io.BytesIO(b'csv'))
        with self.fails('E_FORMAT'):
            load(io.StringIO('value'), format='csv')
        with self.fails('E_FORMAT'):
            Workbook().save(io.StringIO(), format='csv')
        with self.fails('E_FORMAT'):
            Workbook().save(self.dst + '.xlsx', format='csv')

    def test_m0_high_risk_samples_are_never_mistaken_for_csv(self):
        for name in ('shared-images.xls', 'sst.xls', 'extensions-chart.xlsx'):
            path = os.path.join(FIXTURES, name)
            with self.fails('E_FORMAT'):
                load(io.BytesIO(contents(path)), format='csv', errors='ignore')
            if name.endswith('.xls'):
                with self.fails('E_UNSUPPORTED'):
                    load(path)
                with self.fails('E_UNSUPPORTED'):
                    Workbook().save(os.path.join(self.directory, name), strict=False)
        self.assertEqual(os.listdir(self.directory), [])

    def test_limits_count_logical_records_and_utf8_bytes(self):
        for raw, limits in ((b'abc\n', dict(max_input_bytes=3)), (b'1,2,3', dict(max_columns=2)),
                            (b'\n\n\n', dict(max_rows=2)), (b'a,b\n,', dict(max_cells=3)),
                            (b'"a\nb\nc"\n', dict(max_row_bytes=7)),
                            ('中文'.encode('gb18030'), dict(max_field_bytes=5))):
            with self.fails('E_LIMIT'):
                load(io.BytesIO(raw), format='csv', limits=limits, encoding='gb18030')
        with self.fails('E_LIMIT'):
            Workbook(limits={'unknown': 12})
        with self.fails('E_LIMIT'):
            Limits(max_columns=False)
        with self.fails('E_LIMIT'):
            Limits(max_row_bytes=2 ** 70)
        with Workbook(limits={'max_output_bytes': 4}) as book:
            book.active.append(['123'])
            with self.fails('E_LIMIT'):
                book.save(self.dst, strict=False)
            self.assertFalse(os.path.exists(self.dst))

    def test_mebibyte_field_at_and_over_boundary(self):
        field = b'x' * (1024 * 1024)
        with load(io.BytesIO(field), format='csv') as book:
            output = io.BytesIO()
            book.save(output, format='csv')
            self.assertEqual(output.getvalue(), field + b'\r\n')
        with self.fails('E_LIMIT'):
            load(io.BytesIO(field + b'!'), format='csv')
