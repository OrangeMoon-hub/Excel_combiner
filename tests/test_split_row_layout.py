"""Behavior contracts for custom split rows and the shared split entry point."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from excel_combiner import split_core
from excel_combiner.errors import ProcessingError
from excel_combiner.models import RowLayout, SplitRequest


ROOT = Path(__file__).resolve().parents[1]


class SplitRowLayoutTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.source = self.directory / 'source.xlsx'
        self.output = self.directory / 'split'
        self.layout = self.directory / 'rows.json'

    def run_cli(self, *arguments):
        return subprocess.run(
            [sys.executable, '-m', 'excel_combiner', 'split', '--source', str(self.source),
             '--output-dir', str(self.output), *arguments], cwd=ROOT,
            env=dict(os.environ, PYTHONUTF8='1'), capture_output=True,
            text=True, encoding='utf-8', timeout=30,
        )

    def make_source(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '报送'
        for row in [
                ['地区费用明细'], ['保留说明'], ['工号', '部门', '金额', '复核'],
                ['单位：元'], ['00123', '华东', 120, '=C5*2'],
                ['00456', '华南', 80, '=C6*2'], [],
                ['00789', '华东', 30, '=$C8+SUM(C8:C8)+$C$5'],
                ['00999', None, 50, '=C9*2']]:
            sheet.append(row)
        sheet.row_dimensions[4].height = 25
        sheet.freeze_panes = 'C5'
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({'报送': {'header_row': 3, 'data_start_row': 5}}),
                               encoding='utf-8')

    def test_custom_rows_preserve_prefix_and_relocate_sparse_formulas(self):
        self.make_source()
        original = self.source.read_bytes()
        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('第 9 行', result.stdout)
        self.assertEqual(self.source.read_bytes(), original)
        groups = {}
        for output in self.output.glob('*.xlsx'):
            if output.name == '异常记录_拆分依据为空.xlsx':
                continue
            workbook = openpyxl.load_workbook(output)
            self.addCleanup(workbook.close)
            groups[output.stem] = workbook['报送']
        self.assertEqual(set(groups), {'华东', '华南'})
        for sheet in groups.values():
            self.assertEqual([sheet.cell(row, 1).value for row in range(1, 5)],
                             ['地区费用明细', '保留说明', '工号', '单位：元'])
            self.assertEqual(sheet['B3'].value, '金额')
            self.assertEqual(sheet['C3'].value, '复核')
            self.assertEqual(sheet.row_dimensions[4].height, 25)
            self.assertEqual(sheet.freeze_panes, 'B5')
        east = groups['华东']
        south = groups['华南']
        self.assertEqual([east[f'A{row}'].value for row in (5, 6)], ['00123', '00789'])
        self.assertEqual([east[f'B{row}'].value for row in (5, 6)], [120, 30])
        self.assertEqual(east['C5'].value, '=B5*2')
        self.assertEqual(east['C6'].value, '=$B6+SUM(B6:B6)+$B$5')
        self.assertEqual((south['A5'].value, south['B5'].value, south['C5'].value),
                         ('00456', 80, '=B5*2'))

    def test_unsafe_prefix_reference_leaves_no_partial_products(self):
        self.make_source()
        workbook = openpyxl.load_workbook(self.source)
        workbook['报送']['D2'] = '=SUM(C5:C8)'
        workbook.save(self.source)
        workbook.close()
        original = self.source.read_bytes()

        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))

        self.assertEqual(result.returncode, 3, result.stderr)
        self.assertIn('D2', result.stderr)
        self.assertNotIn('拆分完成', result.stdout)
        self.assertEqual(list(self.directory.glob('split*')), [])
        self.assertEqual(self.source.read_bytes(), original)

    def test_multiple_layouts_keep_empty_participating_sheet_and_omit_unselected_sheet(self):
        self.make_source()
        workbook = openpyxl.load_workbook(self.source)
        other = workbook.create_sheet('核算')
        for row in [['独立标题'], ['组别', '凭证'], ['华南', '0001']]:
            other.append(row)
        other.add_table(Table(displayName='Vouchers', ref='A2:B3'))
        workbook.create_sheet('不参与').append(['不要输出'])
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({
            '报送': {'header_row': 3, 'data_start_row': 5},
            '核算': {'header_row': 2},
        }), encoding='utf-8')

        result = self.run_cli('--sheet', '报送=部门', '--sheet', '核算=组别',
                              '--row-layout', str(self.layout))

        self.assertEqual(result.returncode, 3, result.stderr)
        self.assertIn('A1', result.stderr)
        self.assertFalse(self.output.exists())
        workbook = openpyxl.load_workbook(self.source)
        other = workbook['核算']
        other['A1'] = None
        other['B1'] = '独立标题'
        workbook.save(self.source)
        workbook.close()
        result = self.run_cli('--sheet', '报送=部门', '--sheet', '核算=组别',
                              '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 0, result.stderr)
        for name, expected_rows in (('华东', 2), ('华南', 3)):
            workbook = openpyxl.load_workbook(self.output / (name + '.xlsx'))
            self.addCleanup(workbook.close)
            self.assertEqual(workbook.sheetnames, ['报送', '核算'])
            sheet = workbook['核算']
            self.assertEqual(sheet['A1'].value, '独立标题')
            self.assertEqual(sheet['A2'].value, '凭证')
            self.assertEqual(sheet.max_row, expected_rows)
            self.assertEqual(bool(sheet.tables), name == '华南')

    def test_custom_table_rules_chart_and_prefix_merge_follow_mapped_coordinates(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '报送'
        for row in [['合成标题'], [None, None, 40, '=C2*2'],
                    ['编号', '部门', '金额', '核对'], ['01', '甲', 10, '=C4'],
                    ['02', '乙', 20, '=C5'], ['03', '甲', 30, '=C6']]:
            sheet.append(row)
        sheet.merge_cells('A1:D1')
        sheet.add_table(Table(displayName='Amounts', ref='A3:D6'))
        sheet.conditional_formatting.add('C4:C6', FormulaRule(formula=['$C$2>0']))
        validation = DataValidation(type='decimal', operator='lessThan', formula1='$C$2')
        validation.add('C4:C6')
        sheet.add_data_validation(validation)
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=3, min_row=3, max_row=6), titles_from_data=True)
        sheet.add_chart(chart, 'F2')
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({'报送': {'header_row': 3}}), encoding='utf-8')

        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))

        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(workbook.close)
        sheet = workbook['报送']
        self.assertIn('A1:C1', sheet.merged_cells)
        self.assertEqual(sheet['C2'].value, '=B2*2')
        self.assertEqual(sheet.tables['Amounts'].ref, 'A3:C5')
        self.assertEqual(sheet.tables['Amounts'].autoFilter.ref, 'A3:C5')
        self.assertEqual(sheet._charts[0].series[0].val.numRef.f, "'报送'!B4:B5")
        rule = next(iter(sheet.conditional_formatting))
        self.assertEqual(str(rule.sqref), 'B4:B5')
        self.assertEqual(sheet.conditional_formatting[rule][0].formula, ['$B$2>0'])
        self.assertEqual(sheet.data_validations.dataValidation[0].formula1, '$B$2')

    def test_custom_standalone_filter_moves_and_overlap_is_rejected(self):
        self.make_source()
        workbook = openpyxl.load_workbook(self.source)
        sheet = workbook['报送']
        sheet.auto_filter.ref = 'A3:D9'
        workbook.save(self.source)
        workbook.close()
        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = openpyxl.load_workbook(self.output / '华东.xlsx')
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.active.auto_filter.ref, 'A3:C6')

        workbook = openpyxl.load_workbook(self.source)
        workbook['报送'].add_table(Table(displayName='Overlap', ref='A3:D9'))
        workbook.save(self.source)
        workbook.close()
        self.output = self.directory / 'conflict'
        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 3, result.stderr)
        self.assertIn('普通筛选 A3:D9 与 Excel 表', result.stderr)
        self.assertFalse(list(self.directory.glob('conflict*')))

    def test_relative_rule_that_cannot_follow_every_surviving_cell_is_rejected(self):
        self.make_source()
        workbook = openpyxl.load_workbook(self.source)
        workbook['报送'].conditional_formatting.add('C5:C6', FormulaRule(formula=['C5>0']))
        workbook.save(self.source)
        workbook.close()
        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 3, result.stderr)
        self.assertIn('条件格式公式无法安全迁移', result.stderr)
        self.assertIn('C5:C6', result.stderr)
        self.assertFalse(self.output.exists())

    def test_keep_split_column_keeps_prefix_and_objects_at_original_columns(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '报送'
        for row in [['标题'], [None, '单位示例', 40, '=C2*2'],
                    ['编号', '部门', '金额', '核对'],
                    ['01', '甲', 10, '=IF(B4="甲",C4*2,0)'],
                    ['02', '乙', 20, '=C5'],
                    ['03', '甲', 30, '=IF(B6="甲",C6*2,0)']]:
            sheet.append(row)
        sheet.merge_cells('A1:D1')
        sheet.freeze_panes = 'C4'
        sheet.column_dimensions.group('B', 'C', outline_level=1)
        sheet.add_table(Table(displayName='Amounts', ref='A3:D6'))
        sheet.conditional_formatting.add('B4:B6', FormulaRule(formula=['$B$2="单位示例"']))
        validation = DataValidation(type='list', formula1='"甲,乙"')
        validation.add('B4:B6')
        sheet.add_data_validation(validation)
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=3, min_row=3, max_row=6), titles_from_data=True)
        chart.set_categories(Reference(sheet, min_col=2, min_row=4, max_row=6))
        sheet.add_chart(chart, 'F2')
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({'报送': {'header_row': 3}}), encoding='utf-8')
        original = self.source.read_bytes()

        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout),
                              '--keep-split-column')

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.source.read_bytes(), original)
        workbook = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(workbook.close)
        sheet = workbook['报送']
        self.assertIn('A1:D1', sheet.merged_cells)
        self.assertEqual(sheet['B2'].value, '单位示例')
        self.assertEqual(sheet['D2'].value, '=C2*2')
        self.assertEqual(tuple(cell.value for cell in sheet[3]), ('编号', '部门', '金额', '核对'))
        self.assertEqual(tuple(cell.value for cell in sheet[5]), ('03', '甲', 30, '=IF(B5="甲",C5*2,0)'))
        self.assertEqual(sheet.freeze_panes, 'C4')
        self.assertEqual((sheet.column_dimensions['B'].min, sheet.column_dimensions['B'].max), (2, 3))
        self.assertEqual(sheet.tables['Amounts'].ref, 'A3:D5')
        self.assertEqual(sheet.tables['Amounts'].autoFilter.ref, 'A3:D5')
        self.assertEqual([col.name for col in sheet.tables['Amounts'].tableColumns],
                         ['编号', '部门', '金额', '核对'])
        self.assertEqual(str(next(iter(sheet.conditional_formatting)).sqref), 'B4:B5')
        self.assertEqual(str(sheet.data_validations.dataValidation[0].sqref), 'B4:B5')
        self.assertEqual(sheet._charts[0].series[0].val.numRef.f, "'报送'!C4:C5")
        self.assertEqual(sheet._charts[0].series[0].cat.numRef.f, "'报送'!B4:B5")

    def test_keep_split_column_in_csv_preserves_leading_zero_and_explicit_output(self):
        self.source = self.directory / 'source.csv'
        self.source.write_text('编号,地区,值\n001,甲,005\n002,乙,006\n', encoding='utf-8')
        result = self.run_cli('--sheet', 'Sheet1=地区', '--keep-split-column')
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual({path.name for path in self.output.glob('*.xlsx')}, {'甲.xlsx', '乙.xlsx'})
        workbook = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(workbook.close)
        self.assertEqual(list(workbook.active.values), [('编号', '地区', '值'), ('001', '甲', '005')])

    def test_invalid_layouts_and_column_names_leave_output_untouched(self):
        self.make_source()
        configurations = [
            ({'报送': {'header_row': True}}, '部门', '表头行'),
            ({'报送': {'header_row': 7}}, '部门', '第 7 行没有字段'),
            ({'报送': {'header_row': 3, 'data_start_row': 2}}, '部门', '明细起始行'),
            ({'报送': {'header_row': 3, 'data_start_row': 50}}, '部门', '明细起始行'),
            ({'报送': {'header_row': 3}}, '未知', '第 3 行未找到拆分列'),
            ({'其它': {'header_row': 3}}, '部门', '未参与拆分'),
            ({'报送': {'start': 3}}, '部门', '只能设置'),
        ]
        for layout, column, expected in configurations:
            with self.subTest(layout=layout, column=column):
                self.layout.write_text(json.dumps(layout), encoding='utf-8')
                result = self.run_cli('--sheet', '报送=' + column,
                                      '--row-layout', str(self.layout))
                self.assertEqual(result.returncode, 3, result.stderr)
                self.assertIn(expected, result.stderr)
                self.assertFalse(list(self.directory.glob('split*')))
        workbook = openpyxl.load_workbook(self.source)
        workbook['报送']['D3'] = ' 部门 '
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({'报送': {'header_row': 3, 'data_start_row': 5}}),
                               encoding='utf-8')
        result = self.run_cli('--sheet', '报送=部门', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 3, result.stderr)
        self.assertIn('第 3 行存在同名拆分列', result.stderr)
        self.assertFalse(self.output.exists())

    def test_second_output_write_failure_removes_staging_without_touching_existing_files(self):
        self.make_source()
        original = self.source.read_bytes()
        existing = self.directory / 'previous.xlsx'
        existing.write_bytes(b'previous output')
        request = SplitRequest(self.source, self.output, {'报送': '部门'},
                               row_layouts={'报送': RowLayout(3, 5)})
        original_write = split_core._write_preserved_xlsx

        def fail_second(source, destination, group, *args, **kwargs):
            if group.group_value == '华南':
                raise PermissionError('simulated write failure')
            return original_write(source, destination, group, *args, **kwargs)

        with patch.object(split_core, '_write_preserved_xlsx', side_effect=fail_second):
            with self.assertRaisesRegex(ProcessingError, 'simulated write failure'):
                split_core.run_split(request)
        self.assertFalse(list(self.directory.glob('split*')))
        self.assertEqual(self.source.read_bytes(), original)
        self.assertEqual(existing.read_bytes(), b'previous output')

    def test_csv_keeps_physical_rows_and_literal_text(self):
        self.source = self.directory / 'source.csv'
        self.source.write_text('合成标题\n\n编号,地区,金额\n单位：元\n'
                               '001,甲,30\n\n002,,40\n003,甲,=1+1\n', encoding='utf-8')
        self.layout.write_text(json.dumps({'Sheet1': {'header_row': 3, 'data_start_row': 5}}),
                               encoding='utf-8')
        result = self.run_cli('--sheet', 'Sheet1=地区', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('第 7 行', result.stdout)
        workbook = openpyxl.load_workbook(self.output / '甲.xlsx')
        self.addCleanup(workbook.close)
        sheet = workbook.active
        self.assertIsNone(sheet['A2'].value)
        self.assertEqual([sheet['A5'].value, sheet['B5'].value, sheet['A6'].value],
                         ['001', '30', '003'])
        self.assertEqual((sheet['B6'].value, sheet['B6'].data_type), ('=1+1', 's'))

    def test_s07_splits_expected_merge_intermediate_without_merge_dependency(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '明细'
        for row in [['合成地区报表'], ['说明'], ['工号', '部门', '金额'], ['单位：元'],
                    ['00123', '华东', 120], ['00456', '华南', 80], ['00789', '华东', 30]]:
            sheet.append(row)
        workbook.save(self.source)
        workbook.close()
        self.layout.write_text(json.dumps({'明细': {'header_row': 3, 'data_start_row': 5}}),
                               encoding='utf-8')
        result = self.run_cli('--sheet', '明细=部门', '--row-layout', str(self.layout))
        self.assertEqual(result.returncode, 0, result.stderr)
        groups = {}
        for file in self.output.glob('*.xlsx'):
            workbook = openpyxl.load_workbook(file)
            self.addCleanup(workbook.close)
            sheet = workbook['明细']
            self.assertEqual(sheet['A1'].value, '合成地区报表')
            self.assertEqual(sheet['A4'].value, '单位：元')
            self.assertEqual(sheet['B3'].value, '金额')
            self.assertEqual(sheet['A5'].data_type, 's')
            groups[file.stem] = list(sheet.iter_rows(min_row=5, values_only=True))
        self.assertEqual(groups, {'华东': [('00123', 120), ('00789', 30)], '华南': [('00456', 80)]})
