# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import datetime as dt
import io
import os
import zipfile
from xml.etree import ElementTree as ET

from liteexcel import (Alignment, Border, Color, ErrorValue, ExcelLeapDay, Font, Image,
                       PatternFill, Side, Workbook, capabilities, convert, load)
from tests.support import Files, FIXTURES, contents, put

TEMPLATE = os.path.join(FIXTURES, 'template.xlsx')
CHART = os.path.join(FIXTURES, 'extensions-chart.xlsx')
CALC = os.path.join(FIXTURES, 'ex01-calc.xlsx')
SHEET = 'xl/worksheets/sheet1.xml'
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def image_bytes():
    with zipfile.ZipFile(TEMPLATE) as archive:
        return archive.read('xl/media/image1.png'), archive.read('xl/media/image2.jpeg')


def modified(path, replacements=None, added=None, removed=()):
    stream = io.BytesIO()
    with zipfile.ZipFile(path) as original, zipfile.ZipFile(stream, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name in original.namelist():
            if name not in removed:
                data = original.read(name)
                for before, after in (replacements or {}).get(name, []):
                    if before not in data:
                        raise AssertionError(before)
                    data = data.replace(before, after)
                archive.writestr(name, data)
        for name, data in (added or {}).items():
            archive.writestr(name, data)
    stream.seek(0)
    return stream


class XlsxTests(Files):
    def setUp(self):
        super(XlsxTests, self).setUp()
        self.xlsx = os.path.join(self.directory, '汇总.xlsx')

    def test_create_ex01_and_edit(self):
        self.assertIn('xlsx', capabilities()['engines'])
        png, _ = image_bytes()
        with Workbook() as book:
            sheet = book.active
            sheet.title = '明细'
            sheet.merge_cells('A1:B1')
            sheet['A1'] = '月度汇总'
            sheet['A1'].font = Font(name='宋体', size=14, bold=True)
            sheet['A1'].fill = PatternFill('solid', 'DCEFE9')
            sheet.append(['一组', 120])
            sheet.append(['二组', 80])
            sheet['A4'] = '合计'
            sheet['B4'].formula = '=SUM(B2:B3)'
            sheet.add_image(Image(io.BytesIO(png)), 'D2')
            book.create_sheet('说明')['A1'] = '仅供测试'
            plan = book.plan_save(self.xlsx)
            self.assertTrue(plan.ok)
            self.assertEqual((plan.sheet_count, plan.row_count), (2, 5))
            self.assertFalse(os.path.exists(self.xlsx))
            report = book.save(self.xlsx)
            self.assertEqual(os.path.getsize(self.xlsx), report.byte_count)
        self.assertTrue(contents(self.xlsx).startswith(b'PK\x03\x04'))
        with zipfile.ZipFile(self.xlsx) as package:
            self.assertIsNone(package.testzip())
            sheet = ET.fromstring(package.read(SHEET))
            self.assertEqual(sheet.find('.//' + NS + 'f').text, 'SUM(B2:B3)')
            self.assertEqual(sheet.find('.//' + NS + 'mergeCell').get('ref'), 'A1:B1')
        with load(self.xlsx) as book:
            self.assertEqual(book.sheet_names, ['明细', '说明'])
            sheet = book.active
            self.assertEqual(sheet.merged_cells, ('A1:B1',))
            self.assertEqual(sheet['A1'].font, Font(name='宋体', size=14, bold=True))
            self.assertEqual(sheet['A1'].fill.fg_color.rgb, 'FFDCEFE9')
            self.assertEqual((sheet.images[0].anchor, sheet.images[0].data), ('D2', png))
            self.assertEqual(sheet['B4'].cache_state, 'absent')
            self.assertEqual(book.plan_save(self.dst, projection='values').errors[0].code, 'E_SHEET_REQUIRED')
            with self.fails('E_CACHE_MISSING'):
                book.save(self.dst, projection='values', sheet='明细', formula_mode='cached')
            sheet['B3'] = 90
            book.save(self.xlsx, overwrite=True)
            book.save(self.dst, projection='values', sheet='明细', formula_mode='text')
        self.assertEqual(contents(self.dst).decode('utf-8'),
                         '月度汇总,\r\n一组,120\r\n二组,90\r\n合计,=SUM(B2:B3)\r\n')

    def test_typed_cells_and_xml_escaping(self):
        texts = ['#N/A', '001234567890123456789', '=2+3', ' <&>" \r\n ', '_x005F__x000D_',
                 '\U0001f642', '\x01abc', '_x005F_x000D_', '']
        with Workbook() as book:
            ws = book.active
            ws.append([0, False, None, ErrorValue('#N/A'), -0.5] + texts)
            ws['C1'].font = Font(italic=True)
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            row = next(book.active.iter_rows())
            self.assertEqual([c.kind for c in row[:5]], ['number', 'boolean', 'blank', 'error', 'number'])
            self.assertIs(row[1].value, False)
            self.assertEqual(row[3].value, ErrorValue('#N/A'))
            self.assertTrue(row[2].font.italic)
            self.assertEqual([c.value for c in row[5:]], texts)
            self.assertIsNone(row[7].formula)

    def test_styles_are_shared_until_replaced_and_survive_save(self):
        edge = Side('thin', '285572')
        border = Border(left=edge, right=edge, top=edge, bottom=edge)
        align = Alignment(horizontal='center', vertical='top', wrap_text=True, text_rotation=30, indent=1)
        font = Font(name='宋体', size=16, bold=True, italic=True, underline=True, color=Color(theme=4, tint=0.3))
        with Workbook() as book:
            ws = book.active
            ws['A1'].font = font
            ws['B1'].font = font
            self.assertEqual(ws['A1'].style_id, ws['B1'].style_id)
            ws['A1'].font = Font(name='Arial', color='001122')
            ws['A1'].alignment = align
            ws['A1'].number_format = '#,##0.000'
            ws['A1'] = 1.125
            ws.merge_cells('A1:B1')
            ws['B1'].border = border
            ws.row_dimensions[1].height = 24.5
            ws.column_dimensions['B'].width = 17.25
            ws.column_dimensions['B'].hidden = True
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            ws = book.active
            self.assertEqual(ws['A1'].font.name, 'Arial')
            self.assertEqual(ws['B1'].font, font)
            self.assertEqual(ws['A1'].alignment, align)
            self.assertEqual(ws['A1'].number_format, '#,##0.000')
            self.assertEqual(ws['B1'].border, border)
            self.assertEqual(ws.row_dimensions[1].height, 24.5)
            self.assertEqual(ws.column_dimensions['B'].width, 17.25)
            self.assertTrue(ws.column_dimensions[2].hidden)
            ws.column_dimensions['B'].width = None
            ws.row_dimensions[1].height = None
            ws['B1'].font = Font(strike=True)
            book.save(self.xlsx, overwrite=True)
        with load(self.xlsx) as book:
            self.assertTrue(book.active['B1'].font.strike)
            self.assertEqual(book.active['B1'].border, border)
            self.assertIsNone(book.active.column_dimensions[2].width)
            self.assertIsNone(book.active.row_dimensions[1].height)

    def test_dates_and_fictitious_day(self):
        for system in (1900, 1904):
            values = [dt.date(2026, 1, 3), dt.time(12, 30), dt.datetime(2026, 3, 9, 15, 45)]
            if system == 1900:
                values.extend([dt.date(1900, 2, 28), ExcelLeapDay(60.5), dt.date(1900, 3, 1)])
            with Workbook() as book:
                book.date_system = system
                book.active.append(values)
                book.save(self.xlsx, overwrite=True)
            with load(self.xlsx) as book:
                self.assertEqual(book.date_system, system)
                self.assertEqual(next(book.active.iter_rows(values_only=True)), tuple(values))
                book.date_system = 1904 if system == 1900 else 1900
                if system == 1900:
                    with self.fails('E_LOSS'):
                        book.save(self.xlsx, overwrite=True)
                else:
                    book.save(self.xlsx, overwrite=True)
                    with load(self.xlsx) as copy:
                        self.assertEqual(copy.date_system, 1900)
                        self.assertEqual(next(copy.active.iter_rows(values_only=True)), tuple(values))

    def test_merge_checks_and_edit_transaction(self):
        with Workbook() as book:
            sheet = book.active
            sheet['B2'] = False
            with self.fails('E_CONFLICT'):
                sheet.merge_cells('A1:C3')
            sheet['B2'] = None
            sheet.merge_cells('A1:C3')
            with self.fails('E_CONFLICT'):
                sheet.merge_cells('B2:D5')
            with self.fails('E_CONFLICT'):
                sheet['B2'] = 0
            sheet['A1'] = 'title'
            sheet.insert_cols(2, 2)
            sheet.insert_rows(3)
            self.assertEqual(sheet.merged_cells, ('A1:E4',))
            revision = book.revision
            with self.fails('E_CONFLICT'):
                sheet.delete_cols(1)
            self.assertEqual(book.revision, revision)
            sheet.unmerge_cells('A1:E4')
            self.assertEqual(sheet['A1'].value, 'title')
            self.assertIsNone(sheet['B2'].value)

    def test_source_cache_and_template_part_preservation(self):
        with load(CHART) as book:
            sheet = book.active
            self.assertEqual((sheet['B4'].value, sheet['B4'].cached_value, sheet['B4'].cache_state),
                             ('=SUM(B2:B3)', 200, 'source'))
            book.save(self.xlsx)
            self.assertEqual(contents(self.xlsx), contents(CHART))
            with self.fails('E_LOSS'):
                book.save(self.dst, formula_mode='cached')
            sheet['A1'].font = Font(bold=True)
            report = book.save(self.dst, projection='values', formula_mode='cached')
            self.assertEqual(report.changes['source_cache'], 1)
            self.assertTrue(contents(self.dst).endswith(b',200\r\n'))
            sheet['B3'] = 90
            self.assertEqual(sheet['B4'].cache_state, 'stale')
            with self.fails('E_CACHE_MISSING'):
                book.save(self.dst, overwrite=True, projection='values', formula_mode='cached')
            with self.fails('E_UNSUPPORTED'):
                sheet.insert_rows(2)
            with self.fails('E_LOSS'):
                book.save(self.xlsx, overwrite=True, mode='rebuild')
            book.save(self.xlsx, overwrite=True)
        with zipfile.ZipFile(CHART) as original, zipfile.ZipFile(self.xlsx) as changed:
            for name in ('xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/sharedStrings.xml',
                         'xl/theme/theme1.xml', 'xl/worksheets/_rels/sheet1.xml.rels'):
                self.assertEqual(original.read(name), changed.read(name))
            xml = changed.read(SHEET)
            self.assertIn(b'mc:Ignorable="x14ac"', xml)
            self.assertIn(b'xmlns:x14ac=', xml)
            self.assertIn(b'<x14:dataBar', xml)
            self.assertIn(b'fullCalcOnLoad="1"', changed.read('xl/workbook.xml'))
        with load(self.xlsx) as book:
            self.assertEqual(book.active['B4'].cache_state, 'absent')
            self.assertEqual(book.active['B3'].value, 90)
            self.assertTrue(book.active['A1'].font.bold)

    def test_calc_reference_projection_and_recalculation_request(self):
        with load(CALC) as book:
            self.assertEqual(book.sheet_names, ['明细', '说明'])
            sheet = book.active
            self.assertEqual((sheet['B4'].formula, sheet['B4'].cached_value), ('=SUM(B2:B3)', 200))
            self.assertEqual(sheet.images[0].anchor, 'D2')
            self.assertEqual(sheet.images[0].data, image_bytes()[0])
            opts = dict(sheet='明细', projection='values', formula_mode='cached')
            report = book.save(self.dst, **opts)
            self.assertEqual(report.changes['dropped_images'], 1)
            expected = '月度汇总,\r\n一组,120\r\n二组,80\r\n合计,200\r\n'.encode('utf-8')
            self.assertEqual(contents(self.dst), expected)
            sheet['B3'] = 90
            plan = book.plan_save(self.dst, overwrite=True, **opts)
            self.assertEqual((plan.errors[0].code, plan.errors[0].cell), ('E_CACHE_MISSING', 'B4'))
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            self.assertEqual(book.active['B4'].cache_state, 'absent')
            self.assertEqual(book.active['B4'].formula, '=SUM(B2:B3)')
            self.assertEqual(book.active['B3'].value, 90)
        with zipfile.ZipFile(CALC) as old, zipfile.ZipFile(self.xlsx) as new:
            for name in ('xl/drawings/drawing1.xml', 'xl/worksheets/sheet2.xml', 'xl/styles.xml'):
                self.assertEqual(old.read(name), new.read(name))

    def test_relationship_graph_not_dependent_on_xl_directory(self):
        stream = io.BytesIO()
        with zipfile.ZipFile(TEMPLATE) as original, zipfile.ZipFile(stream, 'w') as archive:
            for name in original.namelist():
                data = original.read(name)
                if name in ('_rels/.rels', '[Content_Types].xml'):
                    data = data.replace(b'xl/', b'reports/')
                archive.writestr(name.replace('xl/', 'reports/'), data)
        stream.seek(0)
        with load(stream) as book:
            self.assertEqual(book.active['A2'].value, '00123')
            self.assertEqual(book.active.images[0].anchor, 'D2')
            book.active = book.create_sheet('其他')
            book.active['F2'] = True
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            self.assertEqual(book.active.title, '其他')
            self.assertIs(book.active['F2'].value, True)
            self.assertEqual(len(book['明细'].images), 2)

    def test_calc_chain_removed_with_its_relationship_and_type(self):
        types = b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>'
        rel = b'<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>'
        chain = b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B4" i="1"/></calcChain>'
        stream = modified(TEMPLATE, {
            '[Content_Types].xml': [(b'</Types>', types + b'</Types>')],
            'xl/_rels/workbook.xml.rels': [(b'</Relationships>', rel + b'</Relationships>')]},
            added={'xl/calcChain.xml': chain})
        with load(stream) as book:
            book.active['B2'] = 99
            book.save(self.xlsx)
        with zipfile.ZipFile(self.xlsx) as archive:
            self.assertNotIn('xl/calcChain.xml', archive.namelist())
            self.assertNotIn(b'calcChain', archive.read('[Content_Types].xml'))
            self.assertNotIn(b'calcChain', archive.read('xl/_rels/workbook.xml.rels'))

    def test_rebound_namespace_blocks_rewrite_but_allows_copy(self):
        source = modified(CHART, {SHEET: [(b'<sheetData>', b'<sheetData xmlns:r="urn:other">')]})
        with load(source) as book:
            book.save(self.xlsx)
            self.assertEqual(contents(self.xlsx), source.getvalue())
            book.active['A1'] = 'changed'
            plan = book.plan_save(self.xlsx, overwrite=True)
            self.assertEqual((plan.errors[0].code, plan.errors[0].part), ('E_UNSUPPORTED', SHEET))
            with self.fails('E_UNSUPPORTED'):
                book.save(self.xlsx, overwrite=True)
            self.assertEqual(contents(self.xlsx), source.getvalue())

    def test_untrusted_dimension_does_not_allocate_cells_and_readers_can_cancel(self):
        stream = modified(TEMPLATE, {SHEET: [(b'<dimension ref="A1:C4"/>',
                                              b'<dimension ref="A1:XFD1048576"/>')]})
        with load(stream, read_only=True, limits={'max_cells': 15}) as book:
            self.assertEqual((book.active.max_row, book.active.max_column), (4, 3))
            rows = book.active.iter_rows(values_only=True)
            self.assertEqual(next(rows)[0], '月度 & 汇总')
        with self.fails('E_CLOSED'):
            next(rows)
        self.assertFalse(stream.closed)

    def test_absolute_and_two_cell_anchor_units(self):
        name = 'xl/drawings/drawing1.xml'
        with zipfile.ZipFile(TEMPLATE) as archive:
            old = archive.read(name)
        start = old[:old.index(b'<xdr:twoCellAnchor')]
        picture = old[old.index(b'<xdr:pic>'):].replace(b'</xdr:twoCellAnchor>', b'</xdr:absoluteAnchor>', 1)
        anchor = (b'<xdr:absoluteAnchor><xdr:pos x="9525" y="19050"/>'
                  b'<xdr:ext cx="228600" cy="171450"/>')
        stream = modified(TEMPLATE, {name: [(old, start + anchor + picture)]})
        with load(stream) as book:
            absolute, two = book.active.images
            self.assertEqual((absolute.anchor_type, absolute.x_offset, absolute.y_offset),
                             ('absoluteAnchor', 1, 2))
            self.assertEqual(two.anchor_type, 'twoCellAnchor')
            absolute.width = 100
            two.anchor = 'G6'
            two.x_offset, two.width, two.height = 7, 132, 60
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            absolute, two = book.active.images
            self.assertEqual((absolute.anchor_type, absolute.width, absolute.y_offset),
                             ('absoluteAnchor', 100, 2))
            self.assertEqual((two.anchor, two.x_offset, two.width, two.height), ('G6', 7, 132, 60))

    def test_cross_sheet_media_survives_removing_last_local_anchor(self):
        logo = Image(image_bytes()[0])
        with Workbook() as book:
            book.active.add_image(logo, 'D2')
            book.create_sheet('other').add_image(logo, 'B3')
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            book.active.remove_image(book.active.images[0])
            book.save(self.xlsx, overwrite=True)
        with load(self.xlsx) as book:
            self.assertFalse(book.active.images)
            self.assertEqual(book['other'].images[0].data, logo.data)
            self.assertEqual(len(book.media), 1)

    def test_invalid_image_payload_and_truncated_stream(self):
        png, jpeg = image_bytes()
        for data in (png[:-8], jpeg[:100]):
            with self.fails('E_CORRUPT'):
                Image(data)
        with self.fails('E_UNSUPPORTED'):
            Image(io.BytesIO(b'GIF89a'))
        with self.fails('E_LIMIT'):
            Image(png, limits={'max_image_bytes': 10})
        stream = modified(TEMPLATE, {'xl/media/image1.png': [(png, jpeg)]})
        with self.fails('E_CORRUPT'):
            load(stream)

    def test_protected_structure_and_formula_refs_rollback_together(self):
        with load(TEMPLATE) as book:
            sheet = book.active
            before = (sheet['B4'].formula, sheet['B4'].cache_state, book.defined_names,
                      sheet.images[0].anchor, book.revision)
            with self.fails('E_CONFLICT'):
                sheet.delete_rows(2)
            self.assertEqual(before, (sheet['B4'].formula, sheet['B4'].cache_state,
                                      book.defined_names, sheet.images[0].anchor, book.revision))
            sheet['A7'].formula = "='[external.xlsx]X'!$B$2"
            with self.fails('E_UNSUPPORTED'):
                sheet.insert_rows(1)
            self.assertEqual(sheet['B4'].formula, '=SUM(B2:B3)')

    def test_structural_references_and_defined_names(self):
        with load(TEMPLATE) as book:
            ws = book.active
            self.assertEqual(book['说明']['B1'].value, '富文本')
            book['说明']['C2'].formula = "='明细'!$B$3+SUM(A1:A3)+IF(A2=\"B3\",1,0)"
            ws.insert_rows(3)
            self.assertEqual(ws['B5'].formula, '=SUM(B2:B4)')
            self.assertEqual(ws['B5'].cache_state, 'stale')
            ws.insert_cols(2)
            ws.title = "组'别"
            self.assertEqual(ws['C5'].formula, '=SUM(C2:C4)')
            self.assertEqual(book['说明']['C2'].formula, "='组''别'!$C$4+SUM(A1:A3)+IF(A2=\"B3\",1,0)")
            self.assertEqual(book.defined_names[0][2], "'组''别'!$C$2:$C$4")
            self.assertEqual([i.anchor for i in ws.images], ['E2', 'F4'])
            book.save(self.xlsx)
        with load(self.xlsx) as book:
            self.assertEqual(book.active['C5'].formula, '=SUM(C2:C4)')
            self.assertEqual(book.defined_names[0][2], "'组''别'!$C$2:$C$4")
            self.assertEqual(book.active.merged_cells, ('A1:C1',))
            self.assertEqual(book['说明']['B1'].value, '富文本')

    def test_deleted_reference_and_invalid_formula(self):
        with Workbook() as book:
            sheet = book.active
            for invalid in ('=1+', '==2', '=SUM(A1:B3', '=A1+"unfinished'):
                with self.fails('E_FORMAT'):
                    sheet['A4'].formula = invalid
            sheet['A4'].formula = '=SUM($C$1:$C$3)'
            sheet.delete_cols(3)
            self.assertEqual(sheet['A4'].formula, '=SUM(#REF!)')
            self.assertEqual(book.save(self.xlsx).changes['ref_errors'], 1)

    def test_images_are_deduplicated_movable_and_extractable(self):
        png, jpg = image_bytes()
        with Workbook() as book:
            ws = book.active
            ws.add_image(Image(png), 'A1')
            ws.add_image(Image(png), 'C2')
            ws.add_image(Image(jpg), 'F1')
            self.assertEqual(len(book.media), 2)
            book.save(self.xlsx)
        with zipfile.ZipFile(self.xlsx) as archive:
            self.assertEqual(len([k for k in archive.namelist() if k.startswith('xl/media/')]), 2)
        with load(self.xlsx) as book:
            ws = book.active
            one, two, three = ws.images
            ws.remove_image(one)
            two.anchor = 'G5'
            two.width, two.height, two.x_offset = 160, 90, 3
            self.assertEqual(three.format, 'jpeg')
            book.save(self.xlsx, overwrite=True)
        with load(self.xlsx) as book:
            two, three = book.active.images
            self.assertEqual((two.anchor, two.width, two.height, two.x_offset), ('G5', 160, 90, 3))
            extracted = io.BytesIO()
            two.save(extracted)
            self.assertEqual(extracted.getvalue(), png)
            self.assertEqual(three.data, jpg)
            book.active.remove_image(three)
            book.save(self.xlsx, overwrite=True)
        with zipfile.ZipFile(self.xlsx) as archive:
            self.assertEqual(len([k for k in archive.namelist() if k.startswith('xl/media/')]), 1)
        with load(self.xlsx) as book:
            book.active.remove_image(book.active.images[0])
            book.save(self.xlsx, overwrite=True)
        with zipfile.ZipFile(self.xlsx) as archive:
            self.assertFalse(any(name.startswith(('xl/media/', 'xl/drawings/')) for name in archive.namelist()))

    def test_streaming_and_csv_import(self):
        with Workbook(write_only=True) as book:
            sheet = book.active
            sheet.merge_cells('A1:B1')
            sheet.column_dimensions['B'].width = 20
            sheet.append(['标题', None])
            sheet.append([False, 42, dt.date(2026, 12, 30), '00123', '=A1+1'])
            book.save(self.xlsx)
        with load(self.xlsx, read_only=True) as book:
            ws = book.active
            row = next(ws.iter_rows(min_row=2))
            self.assertEqual([c.value for c in row], [False, 42, dt.date(2026, 12, 30), '00123', '=A1+1'])
            self.assertIsNone(row[4].formula)
            with self.fails('E_READ_ONLY'):
                row[0].font = Font(bold=True)
            with self.fails('E_READ_ONLY'):
                ws.merge_cells('A3:B3')
        ref = os.path.join(FIXTURES, 't01-utf-8-sig.csv')
        report = convert(ref, self.xlsx, read_options={'read_only': True}, overwrite=True)
        self.assertEqual(report.row_count, 7)
        with load(self.xlsx) as book:
            self.assertEqual(book.active['A2'].value, '00123')
            self.assertEqual(book.active['B3'].value, '上行\r\n下行')
            self.assertEqual(book.active['A7'].kind, 'text')
            self.assertEqual(book.active['A5'].value, '')

    def test_read_only_template_with_shared_strings(self):
        stream = io.BytesIO(contents(TEMPLATE))
        with load(stream, read_only=True) as book:
            ws = book.active
            self.assertTrue(next(ws.iter_rows())[0].font.bold)
            self.assertEqual(next(ws.iter_rows(4, 2))[0].cached_value, 200)
            self.assertEqual(next(book['说明'].iter_rows(values_only=True)), ('普通', '富文本'))
            with self.fails('E_READ_ONLY'):
                ws.images[0].width = 99
            book.save(self.dst, projection='values', sheet=ws, formula_mode='cached')
            self.assertTrue(contents(self.dst).endswith(b',200,\r\n'))
        self.assertFalse(stream.closed)

    def test_shared_and_array_formula_groups(self):
        for mode in ('shared', 'array'):
            if mode == 'shared':
                master = b'<f t="shared" si="0" ref="D1:D2">B1+$A$1</f>'
                follower = b'<f t="shared" si="0"/>'
            else:
                master = b'<f t="array" ref="D1:D2">A1:A2*2</f>'
                follower = b''
            stream = modified(TEMPLATE, {SHEET: [
                (b'<c r="B1" s="1"/>', b'<c r="B1" s="1"/><c r="D1">' + master + b'<v>1</v></c>'),
                (b'<v>46386</v></c>', b'<v>46386</v></c><c r="D2">' + follower + b'<v>2</v></c>')]})
            with load(stream) as book:
                ws = book.active
                if mode == 'shared':
                    self.assertEqual(ws['D2'].formula, '=B2+$A$1')
                with self.fails('E_UNSUPPORTED'):
                    ws['D2'] = 1
                with self.fails('E_UNSUPPORTED'):
                    ws.insert_rows(2)
                ws['B2'] = 100
                if mode == 'array':
                    self.assertIsNone(ws['D2'].value)
                book.save(self.xlsx, overwrite=True)
            with load(self.xlsx) as book:
                self.assertEqual(book.active['D1'].cache_state, 'absent')
                if mode == 'array':
                    self.assertIsNone(book.active['D2'].value)
                with self.fails('E_UNSUPPORTED'):
                    book.active['D2'] = 3

    def test_rejects_bad_packages_and_unsafe_xml(self):
        for bad in [io.BytesIO(b'PK\x03\x04oops'), modified(TEMPLATE, removed=['xl/styles.xml']),
                    modified(TEMPLATE, added={'../outside.xml': b'<bad/>'}),
                    modified(TEMPLATE, added={'xl/WORKBOOK.xml': b'<bad/>'}),
                    modified(TEMPLATE, {SHEET: [(b's="1"', b's="555"')]}),
                    modified(TEMPLATE, {SHEET: [(b'<v>0</v>', b'<v>12345</v>')]}),
                    modified(TEMPLATE, {SHEET: [(b'r:id="rId1"', b'r:id="rId22"')]}),
                    modified(TEMPLATE, {'_rels/.rels': [(b'xl/workbook.xml', b'../xl/workbook.xml')]}),
                    modified(TEMPLATE, added={'evil.xml': b'<!DOCTYPE x [<!ENTITY a "ok">]><x>&a;</x>'}),
                    modified(TEMPLATE, added={'evil.xml': '<!DOCTYPE x><x/>'.encode('utf-16')})]:
            with self.fails('E_CORRUPT'):
                load(bad, format='xlsx')
            self.assertFalse(bad.closed)
        with self.fails('E_UNSUPPORTED'):
            load(modified(TEMPLATE, {'[Content_Types].xml': [(b'spreadsheetml.sheet.main+xml',
                                                             b'ms-excel.sheet.macroEnabled.main+xml')]}))
        with self.fails('E_UNSUPPORTED'):
            load(modified(TEMPLATE, added={'xl/vbaProject.bin': b'bad'}))
        self.assertEqual(os.listdir(self.directory), [])

    def test_limits_never_publish_incomplete_workbook(self):
        for key in ('max_parts', 'max_part_bytes', 'max_uncompressed_bytes', 'max_image_bytes',
                    'max_media_bytes', 'max_xml_depth', 'max_shared_strings', 'max_columns'):
            with self.fails('E_LIMIT'):
                load(TEMPLATE, limits={key: 1})
        put(self.xlsx, b'existing')
        for value, code in [(10 ** 18 + 1, 'E_LOSS'), ('a' * 32768, 'E_LIMIT')]:
            with Workbook() as book:
                book.active['B2'] = value
                plan = book.plan_save(self.xlsx, overwrite=True)
                self.assertEqual(plan.errors[0].cell, 'B2')
                with self.fails(code):
                    book.save(self.xlsx, overwrite=True)
        self.assertEqual(contents(self.xlsx), b'existing')
        self.assertEqual(len(os.listdir(self.directory)), 1)
