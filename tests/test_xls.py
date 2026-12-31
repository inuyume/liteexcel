# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime as dt
import io
import os
import struct
import zipfile

from liteexcel import (Alignment, Border, Color, ErrorValue, ExcelLeapDay, Font, Image,
                       Limits, LiteExcelError, PatternFill, Side, Workbook, capabilities,
                       convert, load)
from liteexcel.compat import binary_type, range_iter
from liteexcel.engines.xls.ole import CompoundFile, write_compound
from tests.support import Files, FIXTURES, contents, put
from tests.test_transaction import replaced

SST = os.path.join(FIXTURES, 'sst.xls')
MINI = os.path.join(FIXTURES, 'xls-mini.xls')
ROWS = os.path.join(FIXTURES, 'xls-rows.xls')
RICH = os.path.join(FIXTURES, 'xls-rich.xls')
ADVANCED = os.path.join(FIXTURES, 'shared-images.xls')
SIGNATURE = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'


def compound(streams, version=3):
    target = io.BytesIO()
    write_compound(target, {key: io.BytesIO(data) for key, data in streams.items()}, Limits(), version=version)
    target.seek(0)
    return target


def unpack(raw):
    package = CompoundFile(io.BytesIO(raw), Limits())
    result = {}
    for name in package.streams:
        data = io.BytesIO()
        package.extract(name, data)
        result[name] = data.getvalue()
    return result


def u32(data, pos):
    return struct.unpack_from('<I', data, pos)[0]


def u16(data, pos):
    return struct.unpack_from('<H', data, pos)[0]


def changed(raw, fmt, pos, value):
    raw = bytearray(raw)
    struct.pack_into('<' + fmt, raw, pos, value)
    return binary_type(raw)


def records(raw):
    pos = 0
    while pos + 4 <= len(raw):
        code, length = struct.unpack_from('<HH', raw, pos)
        if code == length == 0:
            break
        yield pos, code, raw[pos + 4:pos + 4 + length]
        pos += 4 + length


class XlsTests(Files):
    def setUp(self):
        super(XlsTests, self).setUp()
        self.xls = os.path.join(self.directory, '旧版.xls')
        self.xlsx = os.path.join(self.directory, '新版.xlsx')

    def test_new_small_workbook_uses_minifat_and_typed_cells(self):
        self.assertIn('xls', capabilities()['engines'])
        with Workbook() as book:
            book.active.title = '明细'
            book.active.append([0, False, True, '', None, ErrorValue('#N/A'), '#N/A', '=2+3', '00123'])
            book.active['E1'].font = Font(italic=True)
            book.create_sheet('说明')['A1'] = '中文\U0001f642'
            book.active = '说明'
            plan = book.plan_save(self.xls)
            self.assertTrue(plan.ok)
            self.assertEqual((plan.format, plan.sheet_count, plan.row_count), ('xls', 2, 2))
            self.assertFalse(os.path.exists(self.xls))
            report = book.save(self.xls)
        data = contents(self.xls)
        self.assertEqual((report.byte_count, data[:8]), (len(data), SIGNATURE))
        self.assertGreater(u32(data, 64), 0)
        self.assertLess(len(unpack(data)['Workbook']), 4096)
        with load(io.BytesIO(data)) as book:
            self.assertEqual(book.sheet_names, ['明细', '说明'])
            self.assertEqual(book.active.title, '说明')
            self.assertEqual(book.active['A1'].value, '中文\U0001f642')
            row = next(book['明细'].iter_rows())
            self.assertEqual([c.kind for c in row], ['number', 'boolean', 'boolean', 'text',
                                                     'blank', 'error', 'text', 'text', 'text'])
            self.assertIs(row[1].value, False)
            self.assertTrue(row[4].font.italic)
            self.assertEqual(row[5].value, ErrorValue('#N/A'))
            self.assertIsNone(row[7].formula)
            self.assertEqual(row[8].value, '00123')

    def test_external_long_sst_preserves_text_across_rewrite(self):
        expected = '测试中文长字符串' * 900
        with load(SST) as book:
            self.assertEqual(book.sheet_names, ['长文本'])
            self.assertEqual(book.active['A1'].value, expected)
            self.assertEqual(book.active['A2'].value, '00123')
            self.assertEqual(book.save(self.xls).plan.actions, ['copy'])
            self.assertEqual(contents(self.xls), contents(SST))
            book.active['A2'] = '00124'
            book.save(self.xls, overwrite=True)
        with load(self.xls) as book:
            self.assertEqual(book.active['A1'].value, expected)
            self.assertEqual(book.active['A2'].value, '00124')
        self.assertIn(0x3c, [code for _, code, _ in records(unpack(contents(self.xls))['Workbook'])])

    def test_external_minifat_streams_and_preserved_metadata(self):
        original = unpack(contents(MINI))
        self.assertLess(len(original['Workbook']), 4096)
        self.assertIn('\x05SummaryInformation', original)
        with load(MINI) as book:
            self.assertEqual(book.active.title, '其他')
            ws = book['报价']
            self.assertEqual(ws['A1'].value, '年度报价')
            self.assertEqual(ws['L2'].value, dt.datetime(2026, 1, 1, 13, 15))
            ws['A2'] = '中文' * 3000
            ws['B1'].font = Font(name='宋体', bold=True, size=16)
            report = book.save(self.xls)
            self.assertIn('copy', report.plan.actions)
        updated = unpack(contents(self.xls))
        self.assertGreater(len(updated.pop('Workbook')), 4096)
        original.pop('Workbook')
        self.assertEqual(updated, original)
        with load(self.xls) as book:
            self.assertEqual(book['报价']['A2'].value, '中文' * 3000)
            self.assertEqual(book['报价']['B1'].font.size, 16)
            self.assertEqual(book['报价']['A1'].font.size, 14)

    def test_external_rk_mulrk_mulblank_and_layout(self):
        for flag in (True, False):
            with load(ROWS, read_only=flag) as book:
                self.assertEqual(book.sheet_names, ['原始', '第二张'])
                sheet = book['原始']
                self.assertEqual((sheet.max_row, sheet.max_column), (7, 14))
                self.assertEqual(sheet.merged_cells, ('A1:C1',))
                self.assertEqual(sheet.row_dimensions[1].height, 26)
                self.assertTrue(sheet.column_dimensions['D'].hidden)
                self.assertEqual(sheet.column_dimensions['A'].width, 5050 / 256)
                rows = list(sheet.iter_rows())
                self.assertEqual([c.value for c in rows[1][:6]], [0, 120, -150, 1.25, 2.75, 350.33])
                self.assertAlmostEqual(rows[1][6].value, 3.1415926535897)
                self.assertIs(rows[1][7].value, True)
                self.assertIs(rows[1][8].value, False)
                self.assertEqual(rows[1][9].value, '00123')
                self.assertEqual(rows[1][13].value, dt.datetime(2026, 1, 1, 13, 15))
                self.assertEqual(rows[4][3].fill.fg_color.rgb, 'FFFF0000')
                self.assertEqual(rows[4][4].fill.fg_color.rgb, 'FF0000FF')
                self.assertEqual(rows[6][3].alignment.indent, 1)
                self.assertEqual(rows[6][3].number_format, '0.0%')
                self.assertIsNone(rows[3][0].value)
                self.assertEqual(rows[0][0].font.name, '宋体')
                self.assertEqual(rows[0][0].alignment.horizontal, 'center')

    def test_decodes_float_and_signed_integer_rk_variants(self):
        raw = unpack(contents(ROWS))['Workbook']
        pos = next(p for p, tag, _ in records(raw) if tag == 0xbd)
        raw = changed(raw, 'I', pos + 10, u32(struct.pack('<d', -1.5), 4))
        raw = changed(raw, 'I', pos + 16, u32(struct.pack('<d', 125.0), 4) | 1)
        raw = changed(raw, 'I', pos + 22, ((-555 << 2) | 3) & 0xffffffff)
        with load(compound({'Workbook': raw})) as book:
            values = next(book['原始'].iter_rows(min_row=2, values_only=True))
            self.assertEqual(values[:3], (-1.5, 1.25, -5.55))

    def test_preserve_rich_runs_on_unrelated_edit(self):
        with load(RICH) as book:
            self.assertEqual(book.active['A1'].value, '抬头大字加粗!')
            self.assertEqual(book.active['A3'].value, 'a' * 8100 + 'BBBccc')
            with self.fails('E_LOSS'):
                book.save(self.xlsx)
            book.active['A2'] = '改动' * 5000
            book.active['D4'] = '抬头大字加粗!'
            book.save(self.xls)
        with load(self.xls) as book:
            self.assertEqual(book.active['A2'].value, '改动' * 5000)
            self.assertEqual(book.active['A1'].value, book.active['D4'].value)
        raw = unpack(contents(self.xls))['Workbook']
        self.assertIn(struct.pack('<6H', 2, 8, 4, 9, 6, 7), raw)
        self.assertIn(struct.pack('<4H', 8100, 8, 8103, 9), raw)

    def test_rich_runs_follow_structural_edits_and_explicit_replacement(self):
        with load(RICH) as book:
            sheet = book.active
            sheet.insert_rows(1)
            sheet.insert_cols(1)
            sheet['B4'] = 'replacement'
            sheet.delete_rows(3)
            book.save(self.xls)
        with load(self.xls) as book:
            self.assertEqual(book.active['B2'].value, '抬头大字加粗!')
            self.assertEqual(book.active['B3'].value, 'replacement')
            with self.fails('E_LOSS'):
                book.save(io.BytesIO(), format='xls', mode='rebuild')
            report = book.save(io.BytesIO(), format='xls', mode='rebuild', strict=False)
            self.assertEqual(report.changes['dropped_template_parts'], 1)
        raw = unpack(contents(self.xls))['Workbook']
        self.assertIn(struct.pack('<6H', 2, 8, 4, 9, 6, 7), raw)
        self.assertNotIn(struct.pack('<4H', 8100, 8, 8103, 9), raw)

    def test_untouched_sheets_are_relocated_without_reencoding_cells(self):
        with Workbook() as book:
            book.active.append(['first', 'second'])
            other = book.create_sheet('保留')
            other['A1'], other['C1'] = 'first', 'first'
            other['D3'], other['F65'] = 'tail', 9.5
            book.save(self.xls)
        with load(self.xls) as book:
            sheet = book.active
            sheet['A1'] = '改动' * 5000
            sheet['B1'] = 2
            report = book.save(self.xls, overwrite=True)
            self.assertEqual(report.changes['preserved_sheets'], 1)
        with load(self.xls) as book:
            self.assertEqual(book['保留']['C1'].value, 'first')
            self.assertEqual(book['保留']['D3'].value, 'tail')
            self.assertEqual(book['保留']['F65'].value, 9.5)

    def test_default_column_marker_does_not_overflow_after_insert(self):
        with load(MINI) as book:
            sheet = book['报价']
            self.assertEqual(sheet.column_dimensions['IV'].width, 2581 / 256)
            sheet.insert_cols(2)
            self.assertTrue(sheet.column_dimensions['E'].hidden)
            book.save(self.xls)
        with load(self.xls) as book:
            self.assertEqual(book['报价'].column_dimensions['IV'].width, 2581 / 256)
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            self.assertEqual(book['报价'].column_dimensions['IV'].width, 2581 / 256)

    def test_unindexed_rows_out_of_order_have_repeatable_read_order(self):
        raw = unpack(contents(ROWS))['Workbook']
        starts = [pos for pos, tag, _ in records(raw) if tag == 0x208]
        first, second, third = starts[:3]
        data = raw[:first] + raw[second:third] + raw[first:second] + raw[third:]
        for read_only in (False, True):
            with load(compound({'Workbook': data}), read_only=read_only) as book:
                sheet = book['原始']
                for _ in range(2):
                    rows = list(sheet.iter_rows(max_col=1, max_row=3, values_only=True))
                    self.assertEqual(rows, [('中文标题',), (0,), ('首行',)])

    def test_sst_boundaries_surrogates_and_deduplication(self):
        values = ['汉' * 4105 + '\U0001f642' + '甲' * 19, 'ó' * 32767, 'a' * 8224,
                  'b' * 8223, '测试\U0001f642' * 8191, ' x\r\ny ', '', '004']
        with Workbook() as book:
            book.active.append(values)
            book.create_sheet('reuse').append(values)
            book.save(self.xls)
        raw = unpack(contents(self.xls))['Workbook']
        data = next(data for _, tag, data in records(raw) if tag == 0xfc)
        self.assertEqual(struct.unpack_from('<II', data), (16, 8))
        self.assertTrue(all(len(data) <= 8224 for _, _, data in records(raw)))
        with load(self.xls, read_only=True) as book:
            for sheet in book.sheets:
                self.assertEqual(next(sheet.iter_rows(values_only=True)), tuple(values))

    def test_dates_number_formats_and_date_system_change(self):
        values = [dt.date(1900, 2, 28), ExcelLeapDay(60.5), dt.date(1900, 3, 1),
                  dt.time(6, 15, 30), dt.datetime(2026, 12, 31, 7, 8, 9), 0.125]
        with Workbook() as book:
            book.active.append(values)
            book.active['F1'].number_format = '0.000%'
            book.save(self.xls)
        with load(self.xls) as book:
            self.assertEqual(next(book.active.iter_rows(values_only=True)), tuple(values))
            self.assertEqual(book.active['F1'].number_format, '0.000%')
            book.date_system = 1904
            with self.fails('E_LOSS'):
                book.save(self.xls, overwrite=True)
            book.active['B1'] = dt.date(1904, 1, 1)
            # The previous fractional leap day had a date-and-time format.
            book.active['B1'].number_format = 'yyyy-mm-dd'
            book.save(self.xls, overwrite=True)
        with load(self.xls) as book:
            self.assertEqual(book.date_system, 1904)
            self.assertEqual(book.active['B1'].value, dt.date(1904, 1, 1))
            self.assertEqual(book.active['E1'].value, values[4])

    def test_styles_palette_and_structure_are_independent(self):
        side = Side('mediumDashDot', '285572')
        border = Border(left=side, top=side, right=side, bottom=side, diagonal=side, diagonal_up=True)
        fill = PatternFill('solid', 'DCEFE9', '010203')
        align = Alignment('center', 'center', True, 30, 2)
        font = Font('宋体', 14, bold=True, italic=True, underline='double', strike=True, color='123456')
        with Workbook() as book:
            ws = book.active
            ws.merge_cells('A1:C1')
            ws['A1'] = 'title'
            ws['A1'].font = ws['B1'].font = font
            ws['A1'].alignment = align
            ws['B1'].border = border
            ws['C1'].fill = fill
            ws.row_dimensions[1].height = 24.5
            ws.column_dimensions['C'].width = 12.75
            ws.column_dimensions['D'].hidden = True
            book.save(self.xls)
        with load(self.xls) as book:
            ws = book.active
            self.assertEqual(ws['A1'].font, font)
            self.assertEqual(ws['A1'].alignment, align)
            self.assertEqual(ws['B1'].border, border)
            self.assertEqual(ws['C1'].fill, fill)
            ws['A1'].font = Font('Arial', color='335577')
            ws.insert_rows(1)
            ws.insert_cols(3)
            book.save(self.xls, overwrite=True)
        with load(self.xls) as book:
            ws = book.active
            self.assertEqual(ws.merged_cells, ('A2:D2',))
            self.assertEqual(ws['B2'].font, font)
            self.assertEqual(ws['B2'].border, border)
            self.assertEqual(ws['A2'].font.color.rgb, 'FF335577')
            self.assertEqual(ws['D2'].fill, fill)
            self.assertEqual(ws.row_dimensions[2].height, 24.5)
            self.assertEqual(ws.column_dimensions['D'].width, 12.75)
            self.assertTrue(ws.column_dimensions['E'].hidden)

    def test_row_blocks_and_extsst_use_absolute_workbook_offsets(self):
        with Workbook() as book:
            for r in range_iter(1, 80):
                book.active.append(['汉字' * 60 + str(r), r, r * 0.5])
            book.create_sheet('边界')['IV65536'] = '最后'
            book['边界']['A1'] = '首格'
            book.save(self.xls)
        raw = unpack(contents(self.xls))['Workbook']
        offsets, block_counts = [], []
        for pos, code, data in records(raw):
            if code == 0x85:
                self.assertEqual(struct.unpack_from('<HHHH', raw, u32(data, 0)), (0x809, 16, 0x600, 16))
            elif code == 0xff:
                for i in range_iter(2, len(data), 8):
                    absolute, relative = struct.unpack_from('<IH', data, i)
                    self.assertIn(u16(raw, absolute - relative), (0xfc, 0x3c))
                    self.assertGreater(u16(raw, absolute), 0)
            elif code == 0x20b:
                self.assertEqual(u16(raw, u32(data, 12)), 0x55)
                block_counts.append((len(data) - 16) // 4)
                offsets.extend(u32(data, n) for n in range_iter(16, len(data), 4))
            elif code == 0xd7:
                self.assertEqual(pos, offsets.pop(0))
                if u32(data, 0):
                    start = pos - u32(data, 0)
                    self.assertEqual(u16(raw, start), 0x208)
                    start += 20
                    for i in range_iter(4, len(data), 2):
                        start += u16(data, i)
                        self.assertIn(u16(raw, start), (0xfd, 0x203))
        self.assertEqual(block_counts, [3, 2048])
        self.assertFalse(offsets)
        with load(self.xls) as book:
            self.assertEqual(book['边界']['IV65536'].value, '最后')
            self.assertEqual(book.active['B79'].value, 79)

    def test_streaming_roundtrip_and_nonseekable_input(self):
        class Pipe(object):
            def __init__(self, data):
                self.file = io.BytesIO(data)

            def read(self, size):
                return self.file.read(min(size, 29))

        with Workbook(write_only=True) as book:
            ws = book.active
            ws.row_dimensions[710].height = 24
            ws.merge_cells('A1:B1')
            ws.append(['标题', None])
            for i in range_iter(700):
                ws.append([i, '编号' + str(i), i % 2 == 0, dt.date(2026, 12, 31)])
            out = io.BytesIO()
            book.save(out, format='xls')
        self.assertFalse(out.closed)
        source = Pipe(out.getvalue())
        with load(source, read_only=True) as book:
            ws = book.active
            self.assertEqual(ws.row_dimensions[710].height, 24)
            first = ws.iter_rows(min_row=2, values_only=True)
            second = ws.iter_rows(min_row=500, values_only=True)
            for n in range_iter(100):
                self.assertEqual(next(first), (n, '编号' + str(n), n % 2 == 0, dt.date(2026, 12, 31)))
                self.assertEqual(next(second)[0], n + 498)
            with self.fails('E_READ_ONLY'):
                next(ws.iter_rows())[0].value = 'bad'
        self.assertFalse(source.file.closed)
        with self.fails('E_CLOSED'):
            next(first)

    def test_conversion_and_csv_projection(self):
        put(self.src, '00123,"a\r\nb",=2+3,\r\n'.encode('utf-8-sig'))
        convert(self.src, self.xls, read_options={'read_only': True})
        with load(self.xls) as book:
            self.assertEqual(book.active['A1'].value, '00123')
            self.assertEqual(book.active['C1'].kind, 'text')
            with self.fails('E_LOSS'):
                book.save(self.dst)
            book.save(self.dst, projection='values')
        self.assertEqual(contents(self.dst), contents(self.src)[3:])
        convert(ROWS, self.xlsx, read_options={'read_only': True})
        convert(self.xlsx, self.xls, overwrite=True)
        with load(self.xls) as book:
            self.assertEqual(book.active.title, '第二张')
            sheet = book['原始']
            self.assertEqual(sheet['A1'].fill.fg_color.rgb, 'FF3366FF')
            self.assertEqual(sheet['A1'].font.name, '宋体')
            self.assertEqual(sheet['N2'].value, dt.datetime(2026, 1, 1, 13, 15))
            self.assertIs(sheet['I2'].value, False)
            self.assertEqual(sheet['J2'].value, '00123')
            self.assertEqual(sheet.merged_cells, ('A1:C1',))
            self.assertEqual(book.plan_save(self.dst, overwrite=True, projection='values').errors[0].code,
                             'E_SHEET_REQUIRED')

    def test_limits_locate_offending_cells_and_protect_existing_files(self):
        put(self.xls, b'original')
        for address, value, code in [('C65537', 1, 'E_LIMIT'), ('IW4', 1, 'E_LIMIT'),
                                     ('B3', 'x' * 32768, 'E_LIMIT'), ('B4', '\U0001f642' * 16384, 'E_LIMIT'),
                                     ('A5', 12345678901234567, 'E_LOSS')]:
            with Workbook() as book:
                book.active[address] = value
                plan = book.plan_save(self.xls, overwrite=True)
                self.assertEqual((plan.errors[0].code, plan.errors[0].cell), (code, address))
                with self.fails(code):
                    book.save(self.xls, strict=False, overwrite=True)
                self.assertEqual(contents(self.xls), b'original')
        with Workbook() as book:
            book.active['C65537'] = 'outside'
            book.save(self.xlsx)
        with self.assertRaises(LiteExcelError) as caught:
            convert(self.xlsx, self.xls, overwrite=True)
        self.assertEqual(caught.exception.cell, 'C65537')
        self.assertEqual(contents(self.xls), b'original')

    def test_palette_and_style_limits_do_not_approximate(self):
        with Workbook() as book:
            for i in range_iter(57):
                book.active.cell(i + 1, 1).fill = PatternFill('solid', '{0:06X}'.format(i + 129))
            error = book.plan_save(self.xls).errors[0]
            self.assertEqual((error.code, error.cell), ('E_LIMIT', 'A57'))
        with Workbook() as book:
            book.active['B2'].font = Font(color=Color(theme=4, tint=0.5))
            self.assertEqual(book.plan_save(self.xls).errors[0].code, 'E_LOSS')
            book.active['B2'].font = Font()
            book.active['B2'].alignment = Alignment(indent=16)
            self.assertEqual(book.plan_save(self.xls).errors[0].code, 'E_LIMIT')
        self.assertFalse(os.path.exists(self.xls))

    def test_xlsx_theme_color_is_resolved_from_source_and_reported(self):
        with load(os.path.join(FIXTURES, 'ex01-calc.xlsx')) as book:
            sheet = book.active
            sheet['B4'] = sheet['B4'].cached_value
            sheet.remove_image(sheet.images[0])
            sheet['A3'].font = Font(color=Color(theme=4))
            report = book.save(self.xls)
            self.assertIn('theme_to_rgb', report.changes)
            self.assertIn('W_THEME', [warning.code for warning in report.warnings])
        with load(self.xls) as book:
            self.assertEqual(book.active['A3'].font.color.rgb, 'FF18A303')
            self.assertEqual(book.active['B4'].value, 200)

    def test_large_merge_collection_splits_at_record_capacity(self):
        with Workbook() as book:
            for i in range_iter(1, 1028):
                book.active.merge_cells('A{0}:B{0}'.format(i))
            book.save(self.xls)
        raw = unpack(contents(self.xls))['Workbook']
        self.assertEqual([u16(p, 0) for _, code, p in records(raw) if code == 0xe5], [1026, 1])
        with load(self.xls) as book:
            self.assertEqual(len(book.active.merged_cells), 1027)

    def test_formula_and_image_scope_is_explicit(self):
        with self.assertRaises(LiteExcelError) as caught:
            load(ADVANCED)
        e = caught.exception
        self.assertEqual((e.code, e.format, e.sheet, e.cell, e.offset), ('E_UNSUPPORTED', 'xls', '明细', 'B1', 1803))
        with Workbook() as book:
            book.active['B4'].formula = '=SUM(B2:B3)'
            self.assertEqual(book.plan_save(self.xls).errors[0].cell, 'B4')
            with self.fails('E_UNSUPPORTED'):
                book.save(self.xls, strict=False)
            book.active['B4'] = '=SUM(B2:B3)'
            with zipfile.ZipFile(os.path.join(FIXTURES, 'template.xlsx')) as archive:
                book.active.add_image(Image(archive.read('xl/media/image1.png')), 'D3')
            self.assertEqual(book.plan_save(self.xls).errors[0].cell, 'D3')
            with self.fails('E_UNSUPPORTED'):
                book.save(self.xls, strict=False)
        self.assertFalse(os.path.exists(self.xls))

    def test_failed_validation_leaves_xls_original_untouched(self):
        from liteexcel.engines import xls
        put(self.xls, contents(MINI))

        def broken(archive, handle, plan):
            handle.write(b'\x00' * plan.byte_count)
            return plan.row_count, plan.byte_count

        with load(self.xls) as book:
            book.active['C5'] = '修改'
            with replaced(xls, 'write', broken):
                with self.fails('E_CORRUPT'):
                    book.save(self.xls, overwrite=True)
            self.assertEqual(contents(self.xls), contents(MINI))
            self.assertEqual(len(os.listdir(self.directory)), 1)


class CompoundTests(Files):
    def test_small_regular_and_empty_streams_in_v3_and_v4(self):
        data = {'Workbook': unpack(contents(SST))['Workbook'], '\x05SummaryInformation': b'X' * 4095,
                '\x05DocumentSummaryInformation': b'D' * 4096, '\x01CompObj': b'', '\x01Ole': b'abc'}
        for version in (3, 4):
            value = compound(data, version).getvalue()
            self.assertEqual(u16(value, 26), version)
            self.assertEqual(u16(value, 30), 9 if version == 3 else 12)
            self.assertEqual(unpack(value), data)
            with load(io.BytesIO(value)) as book:
                self.assertEqual(book.active['A2'].value, '00123')

    def test_multiple_extended_difat_sectors(self):
        # More than 109 + 127 FAT pages. Use a single contiguous large stream.
        block = b'bytes' * 1024
        data = {'Workbook': block * 3100, 'Small': b'X' * 63}
        value = compound(data).getvalue()
        self.assertEqual(u32(value, 72), 2)
        self.assertEqual(unpack(value), data)
        first = u32(value, 68)
        damaged = changed(value, 'I', (first + 2) * 512 - 4, first)
        with self.fails('E_CORRUPT'):
            unpack(damaged)

    def test_directory_fat_minifat_cycles_and_ownership(self):
        raw = contents(SST)
        fat = (1 + u32(raw, 76)) * 512
        directory = (1 + u32(raw, 48)) * 512
        mini = contents(MINI)
        mini_fat = (1 + u32(mini, 60)) * 512
        mini_dir = (1 + u32(mini, 48)) * 512
        for data in [raw[:300], raw[:-1], changed(raw, 'H', 30, 12), changed(raw, 'I', 44, 0xffffffff),
                     changed(raw, 'I', fat, 0), changed(raw, 'I', fat, 0xfffffffe),
                     changed(raw, 'I', fat, 999999), changed(raw, 'I', directory + 76, 0),
                     changed(raw, 'H', directory + 128 + 64, 65), changed(raw, 'I', directory + 128 + 68, 1),
                     changed(raw, 'I', directory + 128 + 116, u32(raw, 48)),
                     changed(mini, 'I', mini_fat, 0), changed(mini, 'I', mini_fat, 0xfffffffe),
                     changed(mini, 'I', mini_dir + 2 * 128 + 116, 0)]:
            stream = io.BytesIO(data)
            with self.fails('E_CORRUPT'):
                load(stream, format='xls')
            self.assertFalse(stream.closed)

    def test_signature_alone_is_not_an_excel_workbook(self):
        with self.fails('E_FORMAT'):
            load(compound({'WordDocument': b'not a spreadsheet'}))
        with self.fails('E_UNSUPPORTED'):
            load(compound({'EncryptedPackage': b'ciphertext', 'EncryptionInfo': b'header'}))
        original = unpack(contents(SST))['Workbook']
        with self.fails('E_FORMAT'):
            load(io.BytesIO(original), format='xls')
        with self.fails('E_UNSUPPORTED'):
            load(compound({'Book': changed(original, 'H', 4, 0x0500)}))
        with self.fails('E_UNSUPPORTED'):
            load(compound({'Workbook': original, '_VBA_PROJECT': b'macro'}))
        with self.fails('E_UNSUPPORTED'):
            load(compound({'Workbook': original, 'unexpected': b'data'}))
        with load(compound({'Book': original})) as book:
            self.assertEqual(book.active['A2'].value, '00123')
            book.active['A2'] = 'ok'
            dest = io.BytesIO()
            book.save(dest, format='xls')
            self.assertIn('Book', unpack(dest.getvalue()))

    def test_corrupt_biff_records_and_indices_are_rejected(self):
        raw = unpack(contents(ROWS))['Workbook']
        positions = {}
        for pos, code, _ in records(raw):
            positions.setdefault(code, pos)
        mutations = [('H', 2, 8225), ('I', positions[0x85] + 4, 0),
                     ('I', positions[0xfd] + 10, 999), ('H', positions[0xfd] + 8, 4095),
                     ('H', positions[0xfd] + 6, 256), ('H', positions[0xe0] + 4, 4),
                     ('H', positions[0xbd] + 44, 7), ('H', positions[0xbe] + 12, 9),
                     ('B', positions[0x205] + 11, 2), ('H', positions[0xe5] + 4, 1027),
                     ('B', positions[0x85] + 8, 3), ('I', positions[0xfc] + 4, 1)]
        for fmt, offset, value in mutations:
            src = compound({'Workbook': changed(raw, fmt, offset, value)})
            with self.assertRaises(LiteExcelError) as caught:
                load(src)
            self.assertEqual(caught.exception.code, 'E_CORRUPT')
            self.assertEqual(caught.exception.format, 'xls')
        with self.fails('E_CORRUPT'):
            load(compound({'Workbook': raw[:positions[0x203] + 8]}))
        with self.fails('E_UNSUPPORTED'):
            load(compound({'Workbook': changed(raw, 'H', positions[0x42], 0x2f)}))

    def test_mixed_width_continue_and_missing_flag(self):
        raw = unpack(contents(SST))['Workbook']
        start = next(pos for pos, code, _ in records(raw) if code == 0xfc)
        end = next(pos for pos, code, _ in records(raw) if code == 0xff)
        # A low-byte Latin-1 prefix followed by two UTF-16 continuation records.
        first = struct.pack('<IIHB', 2, 2, 7200, 0) + b'\xe9' * 2
        second = b'\x01' + ('汉' * 7198).encode('utf-16-le')
        tail = struct.pack('<HB', 7, 0) + b'0012345'
        pieces = [(0xfc, first), (0x3c, second[:8001]), (0x3c, b'\x01' + second[8001:] + tail)]
        sst = b''.join(struct.pack('<HH', tag, len(payload)) + payload for tag, payload in pieces)
        pos = next(n for n, code, _ in records(raw) if code == 0x85) + 4
        payload = changed(raw[:start] + sst + raw[end:], 'I', pos, u32(raw, pos) + len(sst) - (end - start))
        with load(compound({'Workbook': payload})) as book:
            self.assertEqual(book.active['A1'].value, 'éé' + '汉' * 7198)
            self.assertEqual(book.active['A2'].value, '0012345')
        for fmt, offset, bad in [('B', start + 8 + len(first), 3), ('H', start + 4 + len(first), 0x55)]:
            with self.fails('E_CORRUPT'):
                load(compound({'Workbook': changed(payload, fmt, offset, bad)}))

    def test_damaged_row_and_string_lookup_offsets_are_rejected(self):
        with Workbook() as book:
            book.active.append(['A', 1])
            book.active.append(['B', 2])
            stream = io.BytesIO()
            book.save(stream, format='xls')
        data = unpack(stream.getvalue())['Workbook']
        positions = {tag: pos for pos, tag, _ in records(data)}
        for fmt, offset, value in [('I', positions[0xff] + 6, 1),
                                   ('I', positions[0x20b] + 16, 4),
                                   ('I', positions[0x20b] + 20, 0),
                                   ('I', positions[0xd7] + 4, 3),
                                   ('H', positions[0xd7] + 8, 0xfffe)]:
            with self.fails('E_CORRUPT'):
                load(compound({'Workbook': changed(data, fmt, offset, value)}))

    def test_unknown_records_allow_exact_copy_but_block_unsafe_edits(self):
        raw = unpack(contents(ROWS))['Workbook']
        position = next(pos for pos, code, _ in records(raw) if code == 0x2b)
        source = compound({'Workbook': changed(raw, 'H', position, 0x7777)})
        with load(source) as book:
            out = io.BytesIO()
            book.save(out, format='xls')
            self.assertEqual(out.getvalue(), source.getvalue())
            with self.fails('E_UNSUPPORTED'):
                book.active.insert_rows(1)
            book.active['B1'] = 'changed'
            plan = book.plan_save(io.BytesIO(), format='xls')
            self.assertEqual(plan.errors[0].part, 'BIFF:0x7777')
            self.assertEqual(plan.errors[0].offset, position)
            with self.fails('E_UNSUPPORTED'):
                book.save(io.BytesIO(), format='xls', strict=False)

    def test_input_and_output_limits(self):
        for key in ['max_input_bytes', 'max_part_bytes', 'max_uncompressed_bytes', 'max_parts',
                    'max_biff_records', 'max_shared_strings', 'max_rows', 'max_columns',
                    'max_field_bytes', 'max_row_bytes', 'max_cells']:
            with self.fails('E_LIMIT'):
                load(MINI, limits={key: 1})
        for key in ('max_output_bytes', 'max_part_bytes', 'max_shared_strings', 'max_biff_records'):
            with Workbook(limits={key: 1}) as book:
                book.active.append(['a', 'b'])
                target = io.BytesIO()
                self.assertEqual(book.plan_save(target, format='xls').errors[0].code, 'E_LIMIT')
                with self.fails('E_LIMIT'):
                    book.save(target, format='xls')
                self.assertEqual(target.getvalue(), b'')
