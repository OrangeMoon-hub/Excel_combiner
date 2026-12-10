"""Split exceptions are published once and remain traceable to source rows."""

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from excel_combiner import split_core
from excel_combiner.errors import InputError, ProcessingError
from excel_combiner.models import RowLayout, SplitRequest
from excel_combiner.split_window import centered_frame


REPORT = '异常记录_拆分依据为空.xlsx'


class SplitExceptionsTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.home = Path(temporary.name)
        self.source = self.home / 'source.xlsx'
        self.destination = self.home / 'out'

    def make_book(self, sheets):
        book = Workbook()
        book.remove(book.active)
        for name, rows in sheets.items():
            sheet = book.create_sheet(name)
            for row in rows:
                sheet.append(row)
        book.save(self.source)
        book.close()

    def request(self, configs, **options):
        return SplitRequest(self.source, self.destination, configs, **options)

    def cache_formulas(self, caches):
        with ZipFile(self.source) as original:
            parts = {name: original.read(name) for name in original.namelist()}
        part = 'xl/worksheets/sheet1.xml'
        root = ElementTree.fromstring(parts[part])
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        for coordinate, (kind, value) in caches.items():
            cell = root.find('.//%sc[@r="%s"]' % (ns, coordinate))
            cell.set('t', kind)
            cell.find(ns + 'v').text = value
        parts[part] = ElementTree.tostring(root)
        with ZipFile(self.source, 'w') as archive:
            for name, data in parts.items():
                archive.writestr(name, data)

    def test_exception_snapshots_keep_blank_basis_and_direct_and_indirect_cached_values(self):
        self.make_book({'表': [
            ('编号', '组', '复核', '基数', '间接复核', '无缓存', '布尔', '源错误', '文本'),
            ('001', '甲', '=D2+1', 10),
            ('002', '=IF(D3=10,"","甲")', '=D3+1', '=D2', '=C3+1', '=D3*2',
             '=D3=10', '=1/0', '="=D2"'),
        ]})
        self.cache_formulas({'B3': ('str', ''), 'C3': ('n', '11'), 'D3': ('n', '10'),
                             'E3': ('n', '12'), 'G3': ('b', '1'),
                             'H3': ('e', '#DIV/0!'), 'I3': ('str', '=D2')})
        log = []

        result = split_core.run_split(self.request({'表': '组'}, keep_split_column=True),
                                     logger=log.append)

        self.assertEqual((result.normal_rows, result.exception_rows), (1, 1))
        book = load_workbook(result.exception_file)
        self.addCleanup(book.close)
        sheet = book.active
        self.assertEqual(tuple(cell.value for cell in sheet[2]),
                         ('002', None, 11, 10, 12, None, True, '#DIV/0!', '=D2', 3))
        for column, kind in {'C': 'n', 'D': 'n', 'E': 'n', 'G': 'b', 'H': 'e', 'I': 's'}.items():
            self.assertEqual(sheet[column + '2'].data_type, kind)
        for source in ['B3', 'C3', 'D3', 'E3', 'F3', 'G3', 'H3', 'I3']:
            trace = sheet[source[0] + '2'].comment.text
            self.assertIn(source, trace)
            self.assertIn('原公式', trace)
        self.assertIn('=IF(D3=10,"","甲")', sheet['B2'].comment.text)
        self.assertIn('缺少', sheet['F2'].comment.text)
        self.assertTrue(any('F3' in line and '缺少' in line for line in log))
        normal = load_workbook(self.destination / '甲.xlsx')
        self.addCleanup(normal.close)
        self.assertEqual(normal.active['C2'].value, '=D2+1')

    def test_mixed_groups_reserve_report_name_and_keep_original_excel_rows_and_types(self):
        day = datetime(2026, 12, 10, 9)
        self.make_book({
            '一': [('标题',), ('编号', '组', '日期', '布尔', '金额', '安全', '不安全'),
                  ('a', 0, None, None, 12), (), ('001', None, day, False, 5, '=E5*2', '=E3'),
                  ('b', REPORT[:-5]), (None, '  ')],
            '二': [('编号', '组', '错误'), ('002', None, '#DIV/0!')],
        })
        self.cache_formulas({'F5': ('n', '10'), 'G5': ('n', '12')})
        original = self.source.read_bytes()
        log = []
        result = split_core.run_split(self.request({'一':'组','二':'组'},
                                      row_layouts={'一': RowLayout(2, 3)}), logger=log.append)
        self.assertEqual((result.normal_rows, result.exception_rows), (2, 2))
        self.assertEqual(self.source.read_bytes(), original)
        self.assertEqual({path.name for path in result.output_files},
                         {'0.xlsx', REPORT, REPORT[:-5] + '_2.xlsx'})
        book = load_workbook(self.destination / REPORT)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ['一','二'])
        first = book['一']
        self.assertEqual(tuple(first.iter_rows(min_row=3, max_row=3, values_only=True))[0],
                         ('001', None, day, False, 5, 10, 12, 5))
        self.assertIn('=E5*2', first['F3'].comment.text)
        self.assertIn('=E3', first['G3'].comment.text)
        self.assertEqual(first['H2'].value, '来源行号')
        self.assertEqual(book['二']['C2'].data_type, 'e')
        self.assertEqual(book['二']['D2'].value, 2)
        self.assertTrue(any('上次保存' in line for line in log))

    def test_exception_only_succeeds_and_normal_only_has_no_report(self):
        self.make_book({'表': [('编号','组'), ('001',None)]})
        result = split_core.run_split(self.request({'表':'组'}, keep_split_column=False))
        self.assertEqual([file.name for file in result.output_files], [REPORT])
        self.assertEqual((result.normal_rows, result.exception_rows), (0, 1))
        self.destination = self.home / 'other'
        self.make_book({'表': [('编号','组'), ('001','甲'), ()]})
        result = split_core.run_split(self.request({'表':'组'}))
        self.assertEqual([file.name for file in result.output_files], ['甲.xlsx'])

    def test_missing_group_formula_cache_fails_whole_task(self):
        self.make_book({'表': [('编号','组'), ('001','甲'), ('002','=IF(A3="","",1)')]})
        with self.assertRaisesRegex(InputError, 'B3.*缺少公式缓存'):
            split_core.run_split(self.request({'表':'组'}))
        self.assertFalse(list(self.home.glob('out*')))

    def test_failed_exception_write_never_publishes_normal_group(self):
        self.make_book({'表': [('编号','组'), ('001','甲'), ('002',None)]})
        original = self.source.read_bytes()
        with patch.object(split_core, '_write_exception_report', side_effect=OSError('写出失败'),
                          create=True):
            with self.assertRaises(ProcessingError):
                split_core.run_split(self.request({'表':'组'}))
        self.assertFalse(list(self.home.glob('out*')))
        self.assertEqual(self.source.read_bytes(), original)

    def test_explicit_empty_formula_result_is_distinct_from_a_missing_value_element(self):
        self.make_book({'表': [('编号', '组'), ('001', '=""')]})
        with ZipFile(self.source) as original:
            parts = {name: original.read(name) for name in original.namelist()}
        part = 'xl/worksheets/sheet1.xml'
        root = ElementTree.fromstring(parts[part])
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        cell = root.find('.//%sc[@r="B2"]' % ns)
        cell.set('t', 'str')
        for has_empty_cache in (True, False):
            if not has_empty_cache:
                cell.remove(cell.find(ns + 'v'))
            parts[part] = ElementTree.tostring(root)
            with ZipFile(self.source, 'w') as archive:
                for name, content in parts.items():
                    archive.writestr(name, content)
            if has_empty_cache:
                result = split_core.run_split(self.request({'表': '组'}))
                self.assertEqual((result.normal_rows, result.exception_rows), (0, 1))
                book = load_workbook(result.exception_file)
                try:
                    self.assertIsNone(book.active['B2'].value)
                    self.assertIn('=""', book.active['B2'].comment.text)
                    self.assertNotIn('缺少', book.active['B2'].comment.text)
                finally:
                    book.close()
                self.destination = self.home / 'missing'
            else:
                with self.assertRaisesRegex(InputError, 'B2.*缺少公式缓存'):
                    split_core.run_split(self.request({'表': '组'}))
                self.assertFalse(self.destination.exists())


class SplitWindowTests(unittest.TestCase):
    def test_current_monitor_work_area_including_negative_origin(self):
        self.assertEqual(centered_frame((-1600, 120, 0, 1000), 660, 620),
                         (-1130, 250, 660, 620))

    def test_high_scaling_requested_frame_is_limited_to_current_work_area(self):
        for area in [(0, 0, 720, 440), (1920, -200, 2520, 280), (-1280, -800, 0, -80)]:
            with self.subTest(area=area):
                x, y, width, height = centered_frame(area, 1280, 1100)
                self.assertEqual((x, y, x + width, y + height), area)
