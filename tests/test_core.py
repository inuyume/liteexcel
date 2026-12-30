# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime
import io
import sys

from liteexcel import Workbook, ErrorValue, Range, Limits, capabilities
from liteexcel.compat import utf16_length, byte_value, text_type
from tests.support import Case


class CoreTests(Case):
    def test_compat_and_unicode_boundaries(self):
        self.assertIn('csv', capabilities()['engines'])
        self.assertEqual(sys.version.split()[0], capabilities()['python'])
        self.assertEqual(byte_value(b'\xff'[0]), 255)
        self.assertEqual(utf16_length('表\U0001f642'), 3)
        with Workbook() as book:
            ws = book.active
            ws['aa1'] = '中文'.encode('utf-8')
            self.assertIsInstance(ws.cell(1, 27).value, text_type)
            self.assertEqual(ws['AA1'].value, '中文')
            with self.fails('E_ENCODING'):
                ws['AA1'] = '\ud800'
            with self.fails('E_ENCODING'):
                ws['AA1'] = b'\xff'
            with self.fails('E_FORMAT'):
                ws.title = '\U0001f642' * 16
            self.assertEqual(ws['AA1'].value, '中文')

    def test_coordinates_and_sparse_reads(self):
        with Workbook() as book:
            ws = book.active
            self.assertEqual(ws.cell(1048576, 16384).coordinate, 'XFD1048576')
            self.assertIsNone(ws['XFD1048576'].value)
            self.assertEqual(Range.from_a1('z9:Ab11'), (9, 26, 11, 28))
            self.assertEqual(Range.from_a1('a3').ref, 'A3')
            self.assertEqual(ws['Y4:AA5'][1][2].coordinate, 'AA5')
            self.assertEqual((ws.max_row, ws.max_column, book.revision), (0, 0, 0))
            self.assertEqual(list(ws.iter_rows()), [])
            for ref in ('A0', 'B2:A3', 'A:', ':B', 'R1C1', '$A$1', 'B1\n', '中文1'):
                with self.fails('E_FORMAT'):
                    ws[ref]
            for n in (-1, 0, 1.0, True):
                with self.fails('E_FORMAT'):
                    ws.cell(n, 1)
            with self.fails('E_LIMIT'):
                ws['XFE1'] = 42
            with self.fails('E_LIMIT'):
                ws['A1:XFD1048576']

    def test_typed_values_and_literal_equals(self):
        with Workbook() as book:
            ws = book.active
            data = [None, '', False, 0, 2 ** 64, -1.25, '#N/A', ErrorValue('#N/A'),
                    '=1+1', datetime.date(2026, 12, 30)]
            ws.append(data)
            row = next(ws.iter_rows())
            self.assertEqual([c.kind for c in row], ['blank', 'text', 'boolean', 'number',
                                                     'number', 'number', 'text', 'error', 'text', 'date'])
            self.assertEqual(next(ws.iter_rows(values_only=True)), tuple(data))
            self.assertIsNone(ws['I1'].formula)
            self.assertIs(row[2].value, False)
            self.assertIsNot(row[3].value, False)
            with self.fails('E_FORMAT'):
                ws.append([0, float('nan')])
            with self.fails('E_UNSUPPORTED'):
                ws.append(['first', object()])
            self.assertEqual(ws.max_row, 1)

    def test_sheet_identity_and_conflicts(self):
        with Workbook() as book:
            first = book.active
            first.title = '明细'
            second = book.create_sheet('Note')
            book.active = 'note'
            second.title = '说明'
            self.assertIs(book.active, second)
            self.assertEqual(book.active_id, second.id)
            self.assertIs(book['明细'], first)
            with self.fails('E_CONFLICT'):
                first.title = '说明'
            with self.fails('E_FORMAT'):
                book.create_sheet('a/b')
            with self.fails('E_SHEET'):
                book['missing']
            self.assertEqual(book.sheet_names, ['明细', '说明'])

    def test_ragged_row_edits_are_transactional(self):
        with Workbook(limits=Limits(max_columns=4, max_rows=4)) as book:
            ws = book.active
            ws.append(['x', 'y', ''])
            ws.append([])
            ws.append(['z'])
            ws.insert_cols(2)
            ws.insert_rows(1)
            rows = [(), ('x', None, 'y', ''), (), ('z',)]
            self.assertEqual(list(ws.iter_rows(values_only=True)), rows)
            revision = book.revision
            with self.fails('E_LIMIT'):
                ws.insert_rows(3)
            with self.fails('E_LIMIT'):
                ws.insert_cols(1)
            with self.fails('E_FORMAT'):
                ws.delete_rows(2, 0)
            self.assertEqual(book.revision, revision)
            self.assertEqual(list(ws.iter_rows(values_only=True)), rows)
            ws.delete_rows(3, 2)
            ws.delete_cols(1, 2)
            self.assertEqual(list(ws.iter_rows(values_only=True)), [(), ('y', '')])
            ws.delete_rows(2)
            self.assertEqual(list(ws.iter_rows(values_only=True)), [()])

    def test_iteration_conflict_only_on_structural_change(self):
        with Workbook() as book:
            ws = book.active
            ws['A1'], ws['A2'] = 'one', 'two'
            iterator = ws.iter_rows()
            next(iterator)[0].value = 'ONE'
            self.assertEqual(next(iterator)[0].value, 'two')
            ws.append(['three'])
            with self.fails('E_CONFLICT'):
                next(iterator)

    def test_formula_blocks_unsafe_shift_until_replaced(self):
        with Workbook() as book:
            ws = book.active
            ws['A1'] = 1
            ws['B1'].formula = '=price+A1'
            self.assertEqual(ws['B1'].cache_state, 'absent')
            self.assertIsNone(ws['B1'].cached_value)
            revision = book.revision
            with self.fails('E_UNSUPPORTED'):
                ws.insert_rows(1)
            self.assertEqual(book.revision, revision)
            self.assertEqual(ws['B1'].value, '=price+A1')
            ws['B1'] = '=A1+1'
            ws.insert_rows(1)
            self.assertIsNone(ws['B2'].formula)
            self.assertEqual(ws['B2'].value, '=A1+1')

    def test_close_releases_access_and_does_not_save(self):
        stream = io.BytesIO()
        with Workbook() as book:
            ws = book.active
            ws.append([1])
            cell = ws['A1']
            book.plan_save(stream, format='csv')
        book.close()
        self.assertTrue(book.closed)
        self.assertEqual(stream.getvalue(), b'')
        with self.fails('E_CLOSED'):
            cell.value
        with self.fails('E_CLOSED'):
            ws.append(['closed'])
        with self.fails('E_CLOSED'):
            book.save(stream, format='csv')
