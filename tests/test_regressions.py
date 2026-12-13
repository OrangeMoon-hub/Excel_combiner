"""File-based data-integrity regressions; only GUI choices are simulated."""
import csv
import importlib.util
import io
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from excel_combiner import __version__ as package_version
from excel_combiner.errors import InputError
from excel_combiner.models import SplitRequest
from excel_combiner.split_core import run_split


ROOT = Path(__file__).resolve().parents[1]


def load_script(name, filename):
    spec = importlib.util.spec_from_file_location(name, ROOT / filename)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


merge = load_script('excel_merge', '合并脚本.py')
split = load_script('excel_split', '拆分脚本.py')


class VersionMetadataTests(unittest.TestCase):
    def test_release_version_is_synced_across_scripts_and_release_docs(self):
        version = merge.APP_VERSION
        self.assertRegex(version, r'^\d+\.\d+(?:\.\d+)?$')
        self.assertEqual(split.APP_VERSION, version)
        self.assertEqual(package_version, version)
        self.assertTrue((ROOT / 'README.md').read_text(encoding='utf-8').startswith(
            '# Excel 小表并大表 — 智能合并 & 拆分工具 V%s' % version))
        self.assertIn('> 版本: v%s' % version,
                      (ROOT / 'PRD_Excel小表并大表工具.md').read_text(encoding='utf-8'))
        self.assertIn('## %s —' % version,
                      (ROOT / 'CHANGELOG.md').read_text(encoding='utf-8'))
        self.assertIn('v%s' % version, (ROOT / ('docs/prd/v%s.md' % version))
                      .read_text(encoding='utf-8').splitlines()[0])


class FileTestCase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        merge._add_source_column = False
        merge._exceptions.clear()
        merge._cancelled_tables.clear()
        merge._log_lines.clear()
        split._log_lines.clear()
        capture = redirect_stdout(io.StringIO())
        capture.__enter__()
        self.addCleanup(capture.__exit__, None, None, None)
        for name in ('_dup_col_multi_dialog', '_extra_cols_dialog',
                     '_no_header_dialog', '_discarded_cols_dialog',
                     '_extra_sheet_map_dialog'):
            mock = patch.object(merge, name, side_effect=AssertionError('Unexpected dialog: ' + name))
            mock.start()
            self.addCleanup(mock.stop)
        warning = patch.object(merge.messagebox, 'showwarning')
        self.warning = warning.start()
        self.addCleanup(warning.stop)

    def workbook(self, filename, sheets):
        filepath = self.folder / filename
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for name, rows in sheets.items():
            ws = wb.create_sheet(name)
            for row in rows:
                ws.append(row)
        wb.save(filepath)
        wb.close()
        return str(filepath)

    def read_workbook(self, filepath):
        wb = openpyxl.load_workbook(filepath)
        self.addCleanup(wb.close)
        return wb

    def set_formula_cache(self, filepath, coordinate, cached_value, sheet_index=1):
        """Give an openpyxl-created formula a cached value without Excel.

        openpyxl writes the formula but leaves its cached ``<v>`` empty.  The
        merge path must consume Excel's last calculated value instead of
        copying a position-dependent formula into a differently ordered table.
        """
        source = Path(filepath)
        target_part = 'xl/worksheets/sheet%d.xml' % sheet_index
        with zipfile.ZipFile(source, 'r') as archive:
            members = {name: archive.read(name) for name in archive.namelist()}
        root = ET.fromstring(members[target_part])
        ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        cell = root.find(".//s:c[@r='%s']" % coordinate, ns)
        self.assertIsNotNone(cell)
        self.assertIsNotNone(cell.find('s:f', ns))
        value = cell.find('s:v', ns)
        if value is None:
            value = ET.SubElement(cell, '{%s}v' % ns['s'])
        value.text = str(cached_value)
        members[target_part] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
        rewritten = source.with_suffix('.rewritten.xlsx')
        with zipfile.ZipFile(rewritten, 'w', zipfile.ZIP_DEFLATED) as archive:
            for name, data in members.items():
                archive.writestr(name, data)
        rewritten.replace(source)

    def remove_calculation_properties(self, filepath):
        """Simulate a valid third-party workbook that omits workbook calcPr."""
        source = Path(filepath)
        target_part = 'xl/workbook.xml'
        with zipfile.ZipFile(source, 'r') as archive:
            members = {name: archive.read(name) for name in archive.namelist()}
        root = ET.fromstring(members[target_part])
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        calc_properties = root.find('{%s}calcPr' % ns)
        if calc_properties is not None:
            root.remove(calc_properties)
        members[target_part] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
        rewritten = source.with_suffix('.rewritten.xlsx')
        with zipfile.ZipFile(rewritten, 'w', zipfile.ZIP_DEFLATED) as archive:
            for name, data in members.items():
                archive.writestr(name, data)
        rewritten.replace(source)

    def merge_files(self, template, source, mapping):
        snapshot = merge._read_big_table(template)
        state = merge._merge_core.MergeTaskState(
            exceptions=merge._exceptions, cancelled_tables=merge._cancelled_tables)
        ok, rows = merge.process_small_table(
            source, Path(source).name, snapshot, mapping, state=state)
        self.assertTrue(ok)
        output = str(self.folder / 'output.xlsx')
        merge.write_result_with_template(template, output, rows, snapshot, state=state)
        return self.read_workbook(output)


class SheetMappingTests(FileTestCase):
    def test_reordered_sheets_to_one_target_are_aligned_before_appending(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名', '金额']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名', '金额'], ['张三', 1000]],
            '二组': [['金额', '姓名'], [2000, '李四']],
        })
        result = self.merge_files(template, source, {'一组': '汇总', '二组': '汇总'})
        self.assertEqual(list(result['汇总'].values),
                         [('姓名', '金额'), ('张三', 1000), ('李四', 2000)])

    def test_legacy_mapping_dialog_also_preserves_each_header(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名', '金额']]})
        source = self.workbook('source.xlsx', {
            '额外': [['金额', '姓名'], [2000, '李四']],
            '汇总': [['姓名', '金额'], ['张三', 1000]],
        })
        with patch.object(merge, '_extra_sheet_map_dialog', return_value={'额外': '汇总'}):
            result = self.merge_files(template, source, None)
        self.assertEqual(list(result['汇总'].values),
                         [('姓名', '金额'), ('李四', 2000), ('张三', 1000)])

    def test_different_column_sets_leave_missing_values_blank(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名', '金额', '备注']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名', '金额'], ['张三', 1000]],
            '二组': [['备注', '姓名'], ['补录', '李四']],
        })
        result = self.merge_files(template, source, {'一组': '汇总', '二组': '汇总'})
        self.assertEqual(list(result['汇总'].values)[1:],
                         [('张三', 1000, None), ('李四', None, '补录')])

    def test_extra_column_is_audited_against_original_source_sheet(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名', '金额']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名', '金额'], ['张三', 1000]],
            '二组': [['姓名', '内部备注'], ['李四', '待确认']],
        })
        with patch.object(merge, '_discarded_cols_dialog', return_value='ignore'):
            result = self.merge_files(template, source, {'一组': '汇总', '二组': '汇总'})
        self.assertEqual(list(result['汇总'].values)[2], ('李四', None))
        self.assertEqual([(ex['sheet'], ex['col_name']) for ex in merge._exceptions],
                         [('二组', '内部备注')])

    def test_explicitly_skipped_sheet_is_not_included(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名'], ['张三']], '二组': [['姓名'], ['李四']],
        })
        result = self.merge_files(template, source, {'一组': '汇总', '二组': None})
        self.assertEqual(list(result['汇总'].values), [('姓名',), ('张三',)])

    def test_cancel_later_sheet_discards_entire_source_file(self):
        source = self.workbook('source.xlsx', {
            '一组': [['姓名'], ['张三']], '二组': [['姓名', '额外'], ['李四', 'x']],
        })
        with patch.object(merge, '_discarded_cols_dialog', return_value='cancel_table'):
            ok, rows = merge.process_small_table(source, 'source.xlsx',
                {'汇总': [['姓名']]}, {'一组': '汇总', '二组': '汇总'})
        self.assertFalse(ok)
        self.assertIsNone(rows)

    def test_same_headers_and_multiple_targets_still_work(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名']], '另一表': [['姓名']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名'], ['张三']], '二组': [['姓名'], ['李四']],
            '三组': [['姓名'], ['王五']],
        })
        result = self.merge_files(template, source,
                                  {'一组': '汇总', '二组': '汇总', '三组': '另一表'})
        self.assertEqual(list(result['汇总'].values), [('姓名',), ('张三',), ('李四',)])
        self.assertEqual(list(result['另一表'].values), [('姓名',), ('王五',)])

    def test_source_labels_work_with_multiple_sheets(self):
        merge._add_source_column = True
        template = self.workbook('template.xlsx', {'汇总': [['表名', '姓名', '金额']]})
        source = self.workbook('source.xlsx', {
            '一组': [['姓名', '金额'], ['张三', 1000]],
            '二组': [['金额', '姓名'], [2000, '李四']],
        })
        result = self.merge_files(template, source, {'一组': '汇总', '二组': '汇总'})
        self.assertEqual(list(result['汇总'].values)[1:],
                         [('source', '张三', 1000), ('source', '李四', 2000)])

    def test_all_sheets_skipped_returns_no_rows(self):
        source = self.workbook('source.xlsx', {'人员': [['姓名'], ['张三']]})
        ok, rows = merge.process_small_table(source, 'source.xlsx',
            {'汇总': [['姓名']]}, {'人员': None})
        self.assertFalse(ok)
        self.assertIsNone(rows)
        self.warning.assert_called_once()

    def test_csv_bom_blank_lines_and_leading_zero_identifier(self):
        template = self.workbook('template.xlsx', {'Sheet1': [['姓名', '工号']]})
        source = self.folder / 'source.csv'
        with source.open('w', encoding='utf-8-sig', newline='') as f:
            csv.writer(f).writerows([['工号', '姓名'], [], ['00123', '张三']])
        result = self.merge_files(template, str(source), {'Sheet1': 'Sheet1'})
        self.assertEqual(list(result['Sheet1'].values), [('姓名', '工号'), ('张三', '00123')])


class TemplateWritingTests(FileTestCase):
    def test_merge_preserves_xlsx_cell_data_types_when_columns_are_reordered(self):
        template = self.workbook('template.xlsx', {
            '人员': [['金额', '数量', '启用', '日期', '标识']],
        })
        source = self.workbook('source.xlsx', {
            '人员': [
                ['标识', '日期', '启用', '数量', '金额'],
                ['00123', date(2026, 10, 5), True, 2, 100.5],
            ],
        })

        result = self.merge_files(template, source, {'人员': '人员'})
        row = list(result['人员'].values)[1]

        self.assertEqual(row, (100.5, 2, True, datetime(2026, 10, 5), '00123'))
        self.assertEqual([result['人员'].cell(2, column).data_type for column in range(1, 6)],
                         ['n', 'n', 'b', 'd', 's'])

    def test_merge_adds_calculation_properties_when_template_omits_them(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名']]})
        self.remove_calculation_properties(template)
        source = self.workbook('source.xlsx', {'人员': [['姓名'], ['张三']]})

        result = self.merge_files(template, source, {'人员': '人员'})

        self.assertEqual(result['人员']['A2'].value, '张三')
        self.assertEqual(result.calculation.calcMode, 'auto')
        self.assertTrue(result.calculation.fullCalcOnLoad)
        self.assertTrue(result.calculation.forceFullCalc)

    def test_merge_uses_cached_value_instead_of_reordered_formula(self):
        template = self.workbook('template.xlsx', {
            '人员': [['数量', '价格', '差额']],
        })
        source = self.workbook('source.xlsx', {
            '人员': [['价格', '数量', '差额'], [100, 3, '=A2-B2']],
        })
        self.set_formula_cache(source, 'C2', 97)

        result = self.merge_files(template, source, {'人员': '人员'})

        self.assertEqual(list(result['人员'].values)[1], (3, 100, 97))
        self.assertNotEqual(result['人员']['C2'].data_type, 'f')

    def test_merge_output_is_a_valid_openxml_package_after_formula_conversion(self):
        template = self.workbook('template.xlsx', {'人员': [['名称', '计算结果']]})
        source = self.workbook('source.xlsx', {
            '人员': [['计算结果', '名称'], ['=1+1', '测试']],
        })
        self.set_formula_cache(source, 'A2', 2)
        snapshot = merge._read_big_table(template)
        ok, rows = merge.process_small_table(source, Path(source).name, snapshot,
                                             {'人员': '人员'})
        self.assertTrue(ok)
        output = str(self.folder / 'formula-output.xlsx')
        merge.write_result_with_template(template, output, rows, snapshot)

        with zipfile.ZipFile(output) as archive:
            self.assertIsNone(archive.testzip())
        wb = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(wb.close)
        self.assertEqual(wb['人员']['B2'].value, 2)
        self.assertNotEqual(wb['人员']['B2'].data_type, 'f')

    def test_gui_wrappers_preserve_auxiliary_formula_when_source_label_already_exists(self):
        template = self.workbook('template.xlsx', {
            'Data': [
                ['表名', 'ID', 'Amount', None, '=SUM(C2:C9)'],
                [None, None, None, None, 17],
                [None, None, None, None, '=C2*2'],
            ],
        })
        self.set_formula_cache(template, 'E1', 0)
        source = self.workbook('source.xlsx', {
            'Data': [['Amount', 'ID'], ['=2+3', 'new']],
        })
        self.set_formula_cache(source, 'A2', 5)
        merge._add_source_column = True

        result = self.merge_files(template, source, {'Data': 'Data'})
        sheet = result['Data']
        self.assertEqual(tuple(cell.value for cell in sheet[1]),
                         ('表名', 'ID', 'Amount', None, '=SUM(C2:C9)'))
        self.assertEqual(tuple(cell.value for cell in sheet[2]), ('source', 'new', 5, None, 17))
        self.assertEqual(sheet['C2'].data_type, 'n')
        self.assertEqual(sheet['E3'].value, '=C2*2')

    def test_template_blank_header_columns_keep_their_existing_positions(self):
        template = self.workbook('template.xlsx', {
            'Data': [
                ['ID', None, 'Amount', None, None, '=SUM(C2:C9)'],
                ['old-1', None, 10, 'old unnamed value'],
                ['old-2', None, 20, 'old unnamed tail'],
            ],
        })
        source = self.workbook('source.xlsx', {'Data': [['Amount', 'ID'], [5, 'new']]})

        result = self.merge_files(template, source, {'Data': 'Data'})
        sheet = result['Data']
        self.assertEqual(sheet['C1'].value, 'Amount')
        self.assertEqual(sheet['A2'].value, 'new')
        self.assertEqual(sheet['C2'].value, 5)
        self.assertIsNone(sheet['B2'].value)
        self.assertIsNone(sheet['D2'].value)
        self.assertIsNone(sheet['D3'].value)
        self.assertEqual(sheet['F1'].value, '=SUM(C2:C9)')

    def test_template_with_separated_body_formulas_or_constants_preserves_them(self):
        for formula in ('=B2*2', 27):
            with self.subTest(formula=formula):
                template = self.workbook('template.xlsx', {
                    'Data': [
                        ['ID', 'Amount'],
                        ['old-1', 10, None, formula],
                        ['old-2', 20, None, 17],
                    ],
                })
                source = self.workbook('source.xlsx', {'Data': [['Amount', 'ID'], [5, 'new']]})

                result = self.merge_files(template, source, {'Data': 'Data'})
                sheet = result['Data']
                self.assertEqual(tuple(cell.value for cell in sheet[2][:2]), ('new', 5))
                self.assertIsNone(sheet['A3'].value)
                self.assertIsNone(sheet['B3'].value)
                self.assertEqual(sheet['D2'].value, formula)
                self.assertEqual(sheet['D3'].value, 17)

    def test_template_table_defines_both_edges_of_old_data(self):
        template = self.workbook('template.xlsx', {
            'Data': [
                ['ID', 'Amount', None, 'Check'],
                ['old-1', 10, None, '=B2*2'],
                ['old-2', 20, None, 17],
                ['outside the table', 31],
            ],
        })
        workbook = openpyxl.load_workbook(template)
        workbook['Data'].add_table(Table(displayName='Records', ref='A1:B3'))
        workbook.save(template)
        workbook.close()
        source = self.workbook('source.xlsx', {'Data': [['Amount', 'ID'], [5, 'new']]})

        result = self.merge_files(template, source, {'Data': 'Data'})
        sheet = result['Data']
        self.assertEqual(tuple(cell.value for cell in sheet[2][:2]), ('new', 5))
        self.assertEqual(tuple(cell.value for cell in sheet[3][:2]), (None, None))
        self.assertEqual(tuple(cell.value for cell in sheet[4][:2]), ('outside the table', 31))
        self.assertEqual(sheet['D1'].value, 'Check')
        self.assertEqual(sheet['D2'].value, '=B2*2')
        self.assertEqual(sheet['D3'].value, 17)
        self.assertEqual(sheet.tables['Records'].ref, 'A1:B3')

    def test_template_keeps_unmapped_isolated_constant_in_header_row(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount', None, 17]],
        })
        source = self.workbook('source.xlsx', {'Data': [['Amount', 'ID'], [5, 'new']]})

        result = self.merge_files(template, source, {'Data': 'Data'})
        self.assertEqual((result['Data']['D1'].value, result['Data']['D1'].data_type), (17, 'n'))
        self.assertEqual(result['Data']['B2'].value, 5)

    def test_shorter_update_clears_old_tail_without_changing_source_or_styles(self):
        template = self.workbook('template.xlsx', {
            '人员': [['姓名', '状态'], ['张三', '旧'], ['李四', '旧'], ['王五', '旧']],
            '说明': [['保留'], ['=1+1']],
        })
        wb = openpyxl.load_workbook(template)
        wb['人员']['A3'].fill = PatternFill('solid', fgColor='FFFF00')
        wb.save(template)
        wb.close()
        original = Path(template).read_bytes()
        source = self.workbook('source.xlsx', {'人员': [['姓名', '状态'], ['赵六', '新']]})
        result = self.merge_files(template, source, {'人员': '人员'})
        self.assertEqual([result['人员'].cell(r, c).value for r in (3, 4) for c in (1, 2)],
                         [None] * 4)
        self.assertEqual(result['人员']['A2'].value, '赵六')
        self.assertEqual(result['人员']['A3'].fill.fgColor.rgb, '00FFFF00')
        self.assertEqual(result['说明']['A2'].value, '=1+1')
        self.assertEqual(Path(template).read_bytes(), original)

    def test_longer_update_keeps_every_new_row(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名'], ['旧']]})
        source = self.workbook('source.xlsx', {'人员': [['姓名'], ['甲'], ['乙'], ['丙']]})
        result = self.merge_files(template, source, {'人员': '人员'})
        self.assertEqual(list(result['人员'].values), [('姓名',), ('甲',), ('乙',), ('丙',)])

    def test_explicit_none_clears_existing_cell(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名', '备注'], ['张三', '旧']]})
        output = str(self.folder / 'output.xlsx')
        merge.write_result_with_template(template, output, {'人员': [['张三', None]]},
                                         {'人员': [['姓名', '备注']]})
        self.assertIsNone(self.read_workbook(output)['人员']['B2'].value)

    def test_merged_cells_in_old_tail_can_be_cleared_without_losing_merge(self):
        template = self.workbook('template.xlsx', {
            '人员': [['姓名', '备注'], ['张三', '旧'], ['旧合并单元格', None]],
        })
        wb = openpyxl.load_workbook(template)
        wb['人员'].merge_cells('A3:B3')
        wb.save(template)
        wb.close()
        source = self.workbook('source.xlsx', {'人员': [['姓名', '备注'], ['李四', '新']]})
        result = self.merge_files(template, source, {'人员': '人员'})
        self.assertIsNone(result['人员']['A3'].value)
        self.assertIn('A3:B3', result['人员'].merged_cells)


class DuplicateColumnTests(FileTestCase):
    def duplicate_merge(self, small_header, values, big_header, **choice):
        template = self.workbook('template.xlsx', {'人员': [big_header]})
        source = self.workbook('source.xlsx', {'人员': [small_header, values]})
        if choice:
            with patch.object(merge, '_dup_col_multi_dialog', **choice):
                return self.merge_files(template, source, {'人员': '人员'})
        return self.merge_files(template, source, {'人员': '人员'})

    def test_ignore_duplicate_really_leaves_output_blank(self):
        result = self.duplicate_merge(['姓名', '备注', '备注'], ['张三', '同意', '不同意'],
                                      ['姓名', '备注'], return_value='ignore')
        self.assertEqual(result['人员']['A2'].value, '张三')
        self.assertIsNone(result['人员']['B2'].value)
        self.assertEqual({ex['col1_pos'] for ex in merge._exceptions}, {'B', 'C'})

    def test_selected_duplicate_column_is_written(self):
        result = self.duplicate_merge(['姓名', '备注', '备注'], ['张三', '同意', '不同意'],
                                      ['姓名', '备注'], return_value=2)
        self.assertEqual(result['人员']['B2'].value, '不同意')

    def test_first_column_index_zero_is_a_valid_choice(self):
        result = self.duplicate_merge(['备注', '备注', '姓名'], ['同意', '不同意', '张三'],
                                      ['姓名', '备注'], return_value=0)
        self.assertEqual(result['人员']['B2'].value, '同意')

    def test_ignore_and_selection_are_independent_per_target_column(self):
        result = self.duplicate_merge(['姓名', '备注', '备注', '备注'], ['张三', '甲', '乙', '丙'],
                                      ['姓名', '备注', '备注'], side_effect=['ignore', 3])
        self.assertEqual(list(result['人员'].values)[1], ('张三', None, '丙'))

    def test_identical_duplicate_values_fill_all_targets_without_dialog(self):
        result = self.duplicate_merge(['姓名', '备注', '备注'], ['张三', '同意', '同意'],
                                      ['姓名', '备注', '备注'])
        self.assertEqual(list(result['人员'].values)[1], ('张三', '同意', '同意'))

    def test_equal_duplicate_counts_keep_source_order_without_dialog(self):
        result = self.duplicate_merge(['姓名', '备注', '备注'], ['张三', '甲', '乙'],
                                      ['姓名', '备注', '备注'])
        self.assertEqual(list(result['人员'].values)[1], ('张三', '甲', '乙'))

    def test_cancel_duplicate_aborts_file(self):
        source = self.workbook('source.xlsx', {'人员': [['备注', '备注'], ['甲', '乙']]})
        with patch.object(merge, '_dup_col_multi_dialog', return_value='cancel_table'):
            ok, rows = merge.process_small_table(source, 'source.xlsx',
                {'人员': [['备注']]}, {'人员': '人员'})
        self.assertFalse(ok)
        self.assertIsNone(rows)


class SplitGroupingTests(FileTestCase):
    def test_gui_split_directory_uses_source_stem_and_avoids_existing_names(self):
        source = self.folder / '月报.修订.xlsx'
        first = self.folder / '月报.修订_拆分结果'
        self.assertEqual(split._available_split_directory(source), first)
        first.mkdir()
        (first.with_name(first.name + '_2')).write_text('已有文件', encoding='utf-8')
        self.assertEqual(split._available_split_directory(source),
                         first.with_name(first.name + '_3'))
        self.assertEqual(split._available_split_directory(self.folder / '另一张.csv'),
                         self.folder / '另一张_拆分结果')

    def test_gui_split_finishes_with_strict_gbk_stdout(self):
        source = Path(self.workbook('source.xlsx', {
            '数据': [['组别', '编号'], ['甲🧪', '001']],
        }))
        original = source.read_bytes()
        output = self.folder / 'source_拆分结果' / '甲🧪.xlsx'
        encoded = io.BytesIO()
        with io.TextIOWrapper(encoded, encoding='gbk', errors='strict') as stdout:
            with redirect_stdout(stdout), patch.object(split.os, 'getcwd', return_value=str(self.folder)), \
                    patch.object(split.tk, 'Tk') as root, \
                    patch.object(split, '_select_file_dialog', return_value=source.name), \
                    patch.object(split, '_configure_split_dialog',
                                 return_value=({'数据': '组别'}, False, {}, (), False, False)), \
                    patch.object(split.messagebox, 'showinfo') as completed, \
                    patch.object(split.messagebox, 'showerror') as failed:
                root.return_value.winfo_screenwidth.return_value = 800
                root.return_value.winfo_screenheight.return_value = 600
                split.main()
            stdout.flush()
            console = encoded.getvalue().decode('gbk')
            self.assertIn('共生成 1 个文件', console)
            self.assertIn(r'\u2705', console)
        completed.assert_called_once()
        self.assertEqual(completed.call_args[0][0], '拆分完成')
        failed.assert_not_called()
        root.return_value.destroy.assert_called_once()
        self.assertEqual(source.read_bytes(), original)
        self.assertEqual(self.read_workbook(output)['数据']['A2'].value, '001')
        log_text = (self.folder / '拆分日志.txt').read_text(encoding='utf-8')
        self.assertIn('✅ 甲🧪.xlsx', log_text)

    def test_run_split_preserves_cell_formats_table_chart_and_freeze_panes(self):
        source = Path(self.workbook('styled-source.xlsx', {
            '人员': [
                ['部门', '工号', '日期', '在岗', '金额'],
                ['研发', '00123', date(2026, 10, 5), True, 100.5],
                ['销售', '00007', date(2026, 10, 6), False, 88.0],
            ],
        }))
        workbook = openpyxl.load_workbook(source)
        worksheet = workbook['人员']
        worksheet.freeze_panes = 'A2'
        worksheet['B2'].number_format = '@'
        worksheet['C2'].number_format = 'yyyy-mm-dd'
        worksheet['E2'].number_format = '¥#,##0.00'
        worksheet['B1'].fill = PatternFill('solid', fgColor='1F4E78')
        table = Table(displayName='PeopleTable', ref='A1:E3')
        table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        worksheet.add_table(table)
        chart = BarChart()
        chart.add_data(Reference(worksheet, min_col=5, min_row=1, max_row=3), titles_from_data=True)
        chart.set_categories(Reference(worksheet, min_col=2, min_row=2, max_row=3))
        worksheet.add_chart(chart, 'G2')
        workbook.save(source)
        workbook.close()

        output_dir = self.folder / 'styled-output'
        result = run_split(SplitRequest(source, output_dir, {'人员': '部门'}))
        self.assertEqual(len(result.output_files), 2)
        output = openpyxl.load_workbook(output_dir / '研发.xlsx')
        self.addCleanup(output.close)
        result_sheet = output['人员']

        self.assertEqual(result_sheet.freeze_panes, 'A2')
        self.assertEqual(result_sheet['A2'].number_format, '@')
        self.assertEqual(result_sheet['B2'].number_format, 'yyyy-mm-dd')
        self.assertEqual(result_sheet['C2'].value, True)
        self.assertEqual(result_sheet['C2'].data_type, 'b')
        self.assertEqual(result_sheet['D2'].number_format, '¥#,##0.00')
        self.assertEqual(result_sheet['A1'].fill.fgColor.rgb, '001F4E78')
        self.assertEqual(len(result_sheet.tables), 1)
        self.assertEqual(next(iter(result_sheet.tables.values())).ref, 'A1:D2')
        self.assertEqual(len(result_sheet._charts), 1)

    def test_run_split_translates_conditional_format_and_validation_formulas(self):
        source = Path(self.workbook('rule-formulas.xlsx', {
            '数据': [
                ['部门', '上限', '数值'],
                ['甲', 10, 12],
                ['甲', 20, 18],
            ],
        }))
        workbook = openpyxl.load_workbook(source)
        worksheet = workbook['数据']
        worksheet.conditional_formatting.add(
            'C2:C3', FormulaRule(formula=['C2>B2'],
                                 fill=PatternFill('solid', fgColor='FFC7CE')))
        validation = DataValidation(type='list', formula1='$B$2:$B$3')
        validation.add('C2:C3')
        worksheet.add_data_validation(validation)
        workbook.save(source)
        workbook.close()

        output_dir = self.folder / 'rule-formulas-output'
        run_split(SplitRequest(source, output_dir, {'数据': '部门'}))

        output = openpyxl.load_workbook(output_dir / '甲.xlsx')
        self.addCleanup(output.close)
        result_sheet = output['数据']
        conditional, rules = next(iter(result_sheet.conditional_formatting._cf_rules.items()))
        self.assertEqual(str(conditional.sqref), 'B2:B3')
        self.assertEqual(rules[0].formula, ['B2>A2'])
        result_validation = result_sheet.data_validations.dataValidation[0]
        self.assertEqual(str(result_validation.sqref), 'B2:B3')
        self.assertEqual(result_validation.formula1, '$A$2:$A$3')

    def test_run_split_refuses_rule_formula_that_depends_on_another_group(self):
        source = Path(self.workbook('cross-group-rule.xlsx', {
            '数据': [
                ['部门', '选项', '数值'],
                ['甲', 'A', 1],
                ['乙', 'B', 2],
            ],
        }))
        workbook = openpyxl.load_workbook(source)
        worksheet = workbook['数据']
        validation = DataValidation(type='list', formula1='$B$2:$B$3')
        validation.add('C2:C3')
        worksheet.add_data_validation(validation)
        workbook.save(source)
        workbook.close()
        output_dir = self.folder / 'cross-group-rule-output'

        with self.assertRaisesRegex(InputError, '数据验证.*其他分组|其他分组.*数据验证'):
            run_split(SplitRequest(source, output_dir, {'数据': '部门'}))

        self.assertFalse(output_dir.exists())

    def test_run_split_refuses_cross_sheet_formula_without_partial_output(self):
        source = self.workbook('cross-sheet.xlsx', {
            '数据': [['部门', '金额', '结果'], ['甲', 100, '=B2*参数!B2']],
            '参数': [['名称', '值'], ['倍率', 1.15]],
        })
        output_dir = self.folder / 'cross-sheet-output'

        with self.assertRaisesRegex(InputError, '跨 Sheet'):
            run_split(SplitRequest(Path(source), output_dir, {'数据': '部门'}))

        self.assertFalse(output_dir.exists())

    def test_run_split_removes_invalid_table_from_header_only_sheet(self):
        source = Path(self.workbook('header-only-table.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '张三']],
            '项目': [['部门', '项目'], ['仅项目组', '专项']],
        }))
        workbook = openpyxl.load_workbook(source)
        worksheet = workbook['人员']
        worksheet.add_table(Table(displayName='PeopleTable', ref='A1:B2'))
        workbook.save(source)
        workbook.close()
        output_dir = self.folder / 'header-only-output'

        run_split(SplitRequest(
            source, output_dir, {'人员': '部门', '项目': '部门'}))

        output = openpyxl.load_workbook(output_dir / '仅项目组.xlsx')
        self.addCleanup(output.close)
        self.assertEqual(list(output['人员'].values), [('姓名',)])
        self.assertEqual(len(output['人员'].tables), 0)

    def test_run_split_refuses_formula_that_depends_on_another_group(self):
        source = self.workbook('cross-group.xlsx', {
            '数据': [
                ['部门', '金额', '结果'],
                ['甲', 100, '=B2*$B$3'],
                ['乙', 200, '=B3*$B$3'],
            ],
        })
        output_dir = self.folder / 'cross-group-output'

        with self.assertRaisesRegex(InputError, '其他分组'):
            run_split(SplitRequest(Path(source), output_dir, {'数据': '部门'}))

        self.assertFalse(output_dir.exists())

    def test_run_split_refuses_controls_instead_of_silently_flattening_them(self):
        source = Path(self.workbook('controls.xlsx', {
            '人员': [['部门', '在岗'], ['研发', True]],
        }))
        with zipfile.ZipFile(source, 'a', zipfile.ZIP_DEFLATED) as archive:
            archive.writestr('xl/ctrlProps/ctrlProp1.xml', '<formControlPr/>')
        output_dir = self.folder / 'controls-output'

        with self.assertRaisesRegex(InputError, '按钮|控件'):
            run_split(SplitRequest(source, output_dir, {'人员': '部门'}))

        self.assertFalse(output_dir.exists())

    def test_split_preserves_xlsx_cell_data_types_used_by_formula(self):
        source = self.workbook('source.xlsx', {
            '人员': [
                ['部门', '标识', '金额', '数量', '启用', '日期', '总额'],
                ['研发', '00123', 100.5, 2, True, date(2026, 10, 5), '=C2*D2'],
            ],
        })

        results = split.split_tables(source, {'人员': '部门'})
        output = self.folder / '研发.xlsx'
        split.write_xlsx(str(output), results['研发'])
        wb = self.read_workbook(output)
        row = list(wb['人员'].values)[1]

        self.assertEqual(row,
                         ('00123', 100.5, 2, True, datetime(2026, 10, 5), '=B2*C2'))
        self.assertEqual([wb['人员'].cell(2, column).data_type for column in range(1, 7)],
                         ['s', 'n', 'n', 'b', 'd', 'f'])

    def test_formula_moves_with_filtered_row_and_removed_split_column(self):
        source = self.workbook('source.xlsx', {
            '人员': [
                ['部门', '数量', '价格', '差额'],
                ['甲', 2, 10, '=C2-B2'],
                ['乙', 3, 20, '=C3-B3'],
            ],
        })

        results = split.split_tables(source, {'人员': '部门'})
        output = self.folder / '乙.xlsx'
        split.write_xlsx(str(output), results['乙'])
        wb = self.read_workbook(output)

        self.assertEqual(list(wb['人员'].values)[0], ('数量', '价格', '差额'))
        self.assertEqual(wb['人员']['C2'].value, '=B2-A2')
        self.assertEqual(wb['人员']['C2'].data_type, 'f')

    def test_formula_references_shift_on_both_sides_of_removed_column(self):
        source = self.workbook('source.xlsx', {
            '人员': [
                ['左侧公式', '部门', '数量', '价格', '右侧公式', '拆分列引用'],
                ['=D2-C2', '甲', 2, 10, '=SUM(C2:D2)+$C$1', '=B2'],
                ['=D3-C3', '乙', 3, 20, '=SUM(C3:D3)+$C$1', '=B3'],
            ],
        })

        results = split.split_tables(source, {'人员': '部门'})
        output = self.folder / '乙-公式边界.xlsx'
        split.write_xlsx(str(output), results['乙'])
        wb = self.read_workbook(output)

        self.assertEqual(wb['人员']['A2'].value, '=C2-B2')
        self.assertEqual(wb['人员']['D2'].value, '=SUM(B2:C2)+$B$1')
        self.assertEqual(wb['人员']['E2'].value, '=#REF!')
    def assert_independent_groups(self, values, rename=False):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名']] + [[v, '人' + str(i)] for i, v in enumerate(values)],
        })
        original = Path(source).read_bytes()
        results = split.split_tables(source, {'人员': '部门'}, rename_sheet=rename)
        self.assertEqual(len(results), len(values))
        self.assertEqual(len({name.casefold() for name in results}), len(values))
        names = []
        reserved = {'CON', 'PRN', 'AUX', 'NUL'}
        reserved.update('COM%d' % i for i in range(1, 10))
        reserved.update('LPT%d' % i for i in range(1, 10))
        for filename, sheets in results.items():
            self.assertLessEqual(len(filename), 31)
            self.assertNotIn(filename.split('.')[0].upper(), reserved)
            self.assertEqual(len(sheets['人员']), 2)
            names.append(sheets['人员'][1][0])
            # Exercise real output writes, including case-insensitive Windows paths.
            output = self.folder / (filename + '.xlsx')
            if rename:
                sheets = {filename: sheets['人员']}
            split.write_xlsx(str(output), sheets)
            wb = self.read_workbook(output)
            self.assertEqual(wb.worksheets[0]['A2'].value, names[-1])
        self.assertCountEqual(names, ['人' + str(i) for i in range(len(values))])
        self.assertEqual(len(list(self.folder.glob('*.xlsx'))), len(values) + 1)
        self.assertEqual(Path(source).read_bytes(), original)

    def test_replaced_characters_do_not_combine_different_groups(self):
        self.assert_independent_groups(['华东/一区', '华东:一区'])

    def test_truncated_names_remain_separate_and_valid_sheet_names(self):
        self.assert_independent_groups(['长' * 31 + '甲', '长' * 31 + '乙'], rename=True)

    def test_case_only_names_do_not_overwrite_files_on_windows(self):
        self.assert_independent_groups(['Sales', 'sales'])

    def test_existing_numeric_suffix_cannot_collide_with_generated_suffix(self):
        self.assert_independent_groups(['A/B', 'A:B', 'A_B_2', 'A_B'])

    def test_trailing_dots_do_not_combine_groups(self):
        self.assert_independent_groups(['部门', '部门.'])

    def test_windows_reserved_names_are_writable(self):
        self.assert_independent_groups(['CON', '_CON', 'NUL', 'COM1', 'LPT1.txt'])

    def test_same_original_value_across_sheets_goes_to_same_file(self):
        source = self.workbook('source.xlsx', {
            '甲表': [['部门', '姓名'], ['A/B', '张三'], ['A:B', '李四']],
            '乙表': [['部门', '姓名'], ['A:B', '王五'], ['A/B', '赵六']],
        })
        results = split.split_tables(source, {'甲表': '部门', '乙表': '部门'})
        self.assertEqual(len(results), 2)
        people = {tuple((sheets['甲表'][1][0], sheets['乙表'][1][0])) for sheets in results.values()}
        self.assertEqual(people, {('张三', '赵六'), ('李四', '王五')})

    def test_normal_groups_repeat_values_and_empty_values(self):
        source = self.workbook('source.xlsx', {
            '甲表': [['部门', '姓名'], ['研发', '张三'], ['研发', '李四'], ['', '跳过']],
            '乙表': [['部门', '姓名'], ['销售', '王五']],
        })
        results = split.split_tables(source, {'甲表': '部门', '乙表': '部门'})
        self.assertEqual(set(results), {'研发', '销售'})
        self.assertEqual(results['研发']['甲表'], [['姓名'], ['张三'], ['李四']])
        self.assertEqual(results['研发']['乙表'], [['姓名']])
        self.assertEqual(results['销售']['甲表'], [['姓名']])


if __name__ == '__main__':
    unittest.main()
