"""File and CLI regressions for direct cross-Sheet formula choices."""

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl


ROOT = Path(__file__).resolve().parents[1]


class SplitCrossSheetTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.source = self.folder / 'source.xlsx'
        self.output = self.folder / 'result'
        self.workbook = openpyxl.Workbook()
        self.addCleanup(self.workbook.close)
        self.detail = self.workbook.active
        self.detail.title = '明细'
        for row in [
                ['组别', '数量', '复核', '本组计算'],
                ['甲', 2, "=B2*'查找 参数'!$B$2", '=B2*3'],
                ['乙', 4, "=B3*'查找 参数'!$B$3", '=B3*3'],
                ['甲', 5, "=B4*'查找 参数'!$B$3", '=B4*3']]:
            self.detail.append(row)
        self.parameters = self.workbook.create_sheet('查找 参数')
        for row in [['名称', '倍率'], ['小', 10], ['大', 20]]:
            self.parameters.append(row)
        self.workbook.create_sheet('未选择').append(['不要复制'])

    def run_cli(self, *arguments):
        return subprocess.run(
            [sys.executable, '-m', 'excel_combiner', 'split', '--source', str(self.source),
             '--output-dir', str(self.output), '--sheet', '明细=组别', *arguments],
            cwd=ROOT, env=dict(os.environ, PYTHONUTF8='1'),
            capture_output=True, text=True, encoding='utf-8', timeout=30,
        )

    def add_caches(self, caches, sheet_number=1):
        with ZipFile(self.source) as original:
            parts = {name: original.read(name) for name in original.namelist()}
        name = 'xl/worksheets/sheet%d.xml' % sheet_number
        root = ElementTree.fromstring(parts[name])
        namespace = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        for coordinate, (data_type, value) in caches.items():
            cell = root.find(".//s:c[@r='%s']" % coordinate, namespace)
            cell.set('t', data_type)
            cell.find('s:v', namespace).text = str(value)
        parts[name] = ElementTree.tostring(root)
        with ZipFile(self.source, 'w') as updated:
            for name, content in parts.items():
                updated.writestr(name, content)

    def assert_safe_failure(self, result, *messages):
        self.assertEqual(result.returncode, 3, result.stderr)
        for message in messages:
            self.assertIn(message, result.stderr)
        self.assertNotIn('拆分完成', result.stdout)
        self.assertFalse(list(self.folder.glob('result*')))

    def test_keep_cross_sheet_lookup_and_relocate_only_local_coordinates(self):
        self.detail['C4'] = "=B4*SUM('查找 参数'!$B:$B)"
        self.workbook.save(self.source)
        original = self.source.read_bytes()

        result = self.run_cli('--retain-sheet', '查找 参数', '--rename-sheet')

        self.assertEqual(result.returncode, 0, result.stderr)
        for group, expected in (
                ('甲', [("=A2*'查找 参数'!$B$2", '=A2*3'),
                       ("=A3*SUM('查找 参数'!$B:$B)", '=A3*3')]),
                ('乙', [("=A2*'查找 参数'!$B$3", '=A2*3')])):
            book = openpyxl.load_workbook(self.output / (group + '.xlsx'))
            self.addCleanup(book.close)
            self.assertEqual(book.sheetnames, [group, '查找 参数'])
            self.assertEqual(list(book['查找 参数'].values),
                             [('名称', '倍率'), ('小', 10), ('大', 20)])
            self.assertEqual([row[1:] for row in list(book[group].values)[1:]], expected)
        self.assertEqual(self.source.read_bytes(), original)

    def test_default_requires_explicit_retention_and_reports_both_sheet_names(self):
        self.workbook.save(self.source)
        self.assert_safe_failure(self.run_cli(), '跨 Sheet', '明细', '查找 参数', 'C2')
        self.assert_safe_failure(
            self.run_cli('--sheet', '查找 参数=名称'), '查找 参数', '原样保留')

    def test_values_require_opt_in_and_keep_cache_types_and_local_formulas(self):
        self.workbook.save(self.source)
        self.add_caches({'C2': ('n', 999), 'C3': ('str', '=literal'), 'C4': ('b', 0)})
        original = self.source.read_bytes()
        self.assert_safe_failure(self.run_cli(), '跨 Sheet')

        result = self.run_cli('--cross-sheet-values')

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('固定值', result.stdout)
        self.assertIn('旧值', result.stdout)
        for group, expected in (('甲', [(999, 'n'), (False, 'b')]),
                                ('乙', [('=literal', 's')])):
            book = openpyxl.load_workbook(self.output / (group + '.xlsx'))
            self.addCleanup(book.close)
            self.assertEqual(book.sheetnames, ['明细'])
            sheet = book.active
            for number, pair in enumerate(expected, 2):
                self.assertEqual((sheet[f'B{number}'].value, sheet[f'B{number}'].data_type), pair)
                self.assertEqual(sheet[f'C{number}'].value, '=A%d*3' % number)
        self.assertEqual(self.source.read_bytes(), original)

    def test_missing_cache_in_second_group_leaves_no_results(self):
        self.workbook.save(self.source)
        self.add_caches({'C2': ('n', 20), 'C4': ('n', 100)})
        original = self.source.read_bytes()
        self.assert_safe_failure(self.run_cli('--cross-sheet-values'), 'C3', '缓存')
        self.assertEqual(self.source.read_bytes(), original)

    def test_retained_sheet_must_keep_its_own_dependency(self):
        self.parameters['B2'] = "='额外参数'!A1"
        self.workbook.create_sheet('额外参数')['A1'] = 12
        self.workbook.save(self.source)
        self.assert_safe_failure(
            self.run_cli('--retain-sheet', '查找 参数'), '查找 参数', '额外参数', 'B2')
        result = self.run_cli('--retain-sheet', '查找 参数', '--retain-sheet', '额外参数')
        self.assertEqual(result.returncode, 0, result.stderr)
        book = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(book.close)
        self.assertEqual(book['查找 参数']['B2'].value, "='额外参数'!A1")
        self.assertEqual(book['额外参数']['A1'].value, 12)

    def test_rename_conflict_between_group_and_retained_sheet_aborts(self):
        self.detail['A2'] = '查找 参数'
        self.workbook.save(self.source)
        self.assert_safe_failure(self.run_cli('--retain-sheet', '查找 参数', '--rename-sheet'),
                                 '查找 参数', '重名')

    def test_unrelated_dynamic_formula_is_not_implicitly_converted(self):
        self.detail['D2'] = '=INDIRECT("B2")'
        self.workbook.save(self.source)
        self.add_caches({'C2': ('n', 20), 'C3': ('n', 80), 'C4': ('n', 100),
                         'D2': ('n', 2)})
        self.assert_safe_failure(self.run_cli('--cross-sheet-values'), 'D2', '动态引用')

    def test_cross_sheet_formula_in_kept_group_column_uses_v173_policy(self):
        for row in (2, 3, 4):
            self.detail[f'A{row}'] = "='查找 参数'!A%d" % (3 if row == 3 else 2)
        self.workbook.save(self.source)
        self.assert_safe_failure(self.run_cli('--keep-split-column', '--cross-sheet-values'),
                                 'A2', '缺少公式缓存')
        self.add_caches({f'A{row}': ('str', value) for row, value in ((2, '小'), (3, '大'), (4, '小'))})
        self.add_caches({'C2': ('n', 20), 'C3': ('n', 80), 'C4': ('n', 100)})
        result = self.run_cli('--keep-split-column', '--retain-sheet', '查找 参数')
        self.assertEqual(result.returncode, 0, result.stderr)
        book = openpyxl.load_workbook(self.output / '小.xlsx')
        self.addCleanup(book.close)
        self.assertEqual(book['明细']['A3'].value, "='查找 参数'!A2")
        self.assertEqual(book['明细']['C3'].value, "=B3*'查找 参数'!$B$3")
        self.assertEqual(book['明细']['D3'].value, '=B3*3')

        self.output = self.folder / 'values'
        result = self.run_cli('--keep-split-column', '--cross-sheet-values')
        self.assertEqual(result.returncode, 0, result.stderr)
        book = openpyxl.load_workbook(self.output / '小.xlsx')
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ['明细'])
        self.assertEqual(tuple(cell.value for cell in book.active[3]), ('小', 5, 100, '=B3*3'))

    def test_two_detail_sheets_share_retained_lookup_in_groups_and_cache_in_report(self):
        self.detail.append([None, 7, "=B5*'查找 参数'!$B$2"])
        second = self.workbook.create_sheet('明细二')
        second.append(['组别', '数量', '计算'])
        second.append(['甲', 9, "=B2*'查找 参数'!$B$3"])
        second.append([None, 6, "=B3*'查找 参数'!$B$2"])
        self.workbook.save(self.source)
        self.add_caches({'C5': ('n', 70)})
        self.add_caches({'C3': ('n', 60)}, sheet_number=4)

        result = self.run_cli('--sheet', '明细二=组别', '--retain-sheet', '查找 参数',
                              '--keep-split-column')

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('正常明细: 4 行，异常明细: 2 行', result.stdout)
        group = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(group.close)
        self.assertEqual(set(group.sheetnames), {'明细', '明细二', '查找 参数'})
        self.assertEqual(group['明细二']['C2'].value, "=B2*'查找 参数'!$B$3")
        self.assertEqual(group['查找 参数']['B3'].value, 20)

        report = openpyxl.load_workbook(self.output / '异常记录_拆分依据为空.xlsx')
        self.addCleanup(report.close)
        self.assertEqual(report.sheetnames, ['明细', '明细二'])
        self.assertEqual(report['明细']['C2'].value, 70)
        self.assertEqual(report['明细二']['C2'].value, 60)
        self.assertIn("=B3*'查找 参数'!$B$2", report['明细二']['C2'].comment.text)
