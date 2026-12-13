"""Black-box contracts for the v1.7 headless core and CLI."""
import ast
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table
from excel_combiner import __version__


ROOT = Path(__file__).resolve().parents[1]


class CliTestCase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)

    def workbook(self, filename, sheets):
        path = self.folder / filename
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        for sheet_name, rows in sheets.items():
            sheet = workbook.create_sheet(sheet_name)
            for row in rows:
                sheet.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def run_cli(self, *arguments):
        environment = os.environ.copy()
        environment['PYTHONPATH'] = str(ROOT)
        environment['PYTHONUTF8'] = '1'
        return subprocess.run(
            [sys.executable, '-m', 'excel_combiner', *map(str, arguments)],
            cwd=str(ROOT),
            env=environment,
            text=True,
            encoding='utf-8',
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=30,
        )

    def test_version_is_available_without_starting_gui(self):
        completed = self.run_cli('--version')
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(completed.stdout.strip(), 'Excel Combiner %s' % __version__)

    def test_gui_entry_versions_are_ascii_and_do_not_start_gui(self):
        environment = os.environ.copy()
        environment['PYTHONUTF8'] = '1'
        for script, expected in (
                ('合并脚本.py', 'Excel Combiner Merge %s' % __version__),
                ('拆分脚本.py', 'Excel Combiner Split %s' % __version__)):
            completed = subprocess.run(
                [sys.executable, str(ROOT / script), '--version'],
                cwd=str(ROOT), env=environment, text=True, encoding='utf-8',
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
            self.assertEqual(completed.returncode, 0, completed.stderr)
            self.assertEqual(completed.stdout.strip(), expected)

    def test_merge_command_writes_name_aligned_output(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名', '金额']]})
        source = self.workbook('source.xlsx', {'人员': [['金额', '姓名'], [100, '张三']]})
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli(
            'merge', '--template', template, '--input', source,
            '--output', output, '--sheet-map', '人员=人员',
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertTrue(output.exists())
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        self.assertEqual(list(workbook['人员'].values), [('姓名', '金额'), ('张三', 100)])
        self.assertIn(str(output), completed.stdout)

    def test_merge_preserves_separated_template_formulas_and_clears_old_records(self):
        template = self.workbook('template.xlsx', {
            'Data': [
                ['ID', 'Amount', None, '=SUM(B2:B9)'],
                ['old-1', 10],
                ['old-2', 20, None, '=B2*2'],
                [None, None, None, 17],
                ['old-3', 30],
            ],
        })
        source = self.workbook('source.xlsx', {'Data': [['Amount', 'ID'], [5, 'new']]})
        output = self.folder / 'merged.xlsx'
        original = template.read_bytes()

        completed = self.run_cli('merge', '--template', template, '--input', source,
                                 '--output', output, '--sheet-map', 'Data=Data')

        self.assertEqual(completed.returncode, 0, completed.stderr)
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        sheet = workbook['Data']
        self.assertEqual(tuple(cell.value for cell in sheet[2]), ('new', 5, None, None))
        self.assertEqual((sheet['D1'].value, sheet['D1'].data_type), ('=SUM(B2:B9)', 'f'))
        self.assertEqual((sheet['D3'].value, sheet['D3'].data_type), ('=B2*2', 'f'))
        self.assertEqual((sheet['D4'].value, sheet['D4'].data_type), (17, 'n'))
        self.assertEqual([sheet.cell(row, col).value for row in (3, 4, 5) for col in (1, 2)],
                         [None] * 6)
        self.assertEqual(template.read_bytes(), original)

    def test_merge_resolves_separated_literal_headers_using_mapped_inputs(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount', None, 'Status'],
                     ['old', 25, None, 'old status'], ['tail', 35, None, 'delete']],
        })
        first = self.workbook('first.xlsx', {'Source': [['ID', 'Amount'], ['first', 5]]})
        second = self.workbook('second.xlsx', {'Source': [['ID', 'Status'], ['second', 'ready']]})
        output = self.folder / 'merged.xlsx'

        ambiguous = self.run_cli('merge', '--template', template, '--input', first,
                                 '--output', output, '--sheet-map', 'Source=Data')
        self.assertEqual(ambiguous.returncode, 3, ambiguous.stderr)
        self.assertIn('D', ambiguous.stderr)
        self.assertFalse(output.exists())

        resolved = self.run_cli('merge', '--template', template, '--input', first, '--input',
                                second, '--output', output, '--sheet-map', 'Source=Data')
        self.assertEqual(resolved.returncode, 0, resolved.stderr)
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        self.assertEqual(list(workbook['Data'].values), [
            ('ID', 'Amount', None, 'Status'), ('first', 5, None, None),
            ('second', None, None, 'ready'),
        ])

    def test_merge_rejects_unmapped_template_content_without_clear_bounds(self):
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        cases = [
            ([['ID', 'Amount', 'Summary'], ['old', 10, '=SUM(B2:B3)'],
              ['tail', 99, 17]], 'C2'),
            ([['ID', 'Flag', 'Amount'], ['old', None, 10], ['tail', False, 99]], 'B3'),
            ([['ID', 'Amount'], ['old', 10, 0]], 'C2'),
            ([['ID', None, 'Amount'], ['old', '=C2*2', 10]], 'B2'),
            ([['ID', None, 'Amount'], ['old', None, 10], [None, 17]], 'B3'),
        ]
        for index, (rows, conflict) in enumerate(cases):
            with self.subTest(conflict=conflict):
                template = self.workbook('template.xlsx', {'Data': rows})
                original = template.read_bytes()
                output = self.folder / ('merged-%d.xlsx' % index)

                completed = self.run_cli(
                    'merge', '--template', template, '--input', source, '--output', output)

                self.assertEqual(completed.returncode, 3, completed.stdout)
                self.assertIn(conflict, completed.stderr)
                self.assertIn('A1', completed.stderr)
                self.assertNotIn('合并完成', completed.stdout)
                self.assertEqual(list(self.folder.glob(output.stem + '*')), [])
                self.assertEqual(template.read_bytes(), original)

    def test_merge_allows_missing_fields_when_empty_or_inside_explicit_table(self):
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        for is_table in (False, True):
            with self.subTest(is_table=is_table):
                template = self.workbook('template-%s.xlsx' % is_table, {
                    'Data': [
                        ['ID', 'Optional', 'Amount', 'Check'],
                        ['old', 'erase' if is_table else None, 10, '=SUM(C2:C3)' if is_table else None],
                        ['tail', 'erase' if is_table else None, 99, 17 if is_table else None],
                    ],
                })
                if is_table:
                    workbook = openpyxl.load_workbook(template)
                    workbook['Data'].add_table(Table(displayName='Records', ref='A1:C3'))
                    workbook.save(template)
                    workbook.close()
                output = self.folder / ('merged-%s.xlsx' % is_table)

                completed = self.run_cli(
                    'merge', '--template', template, '--input', source, '--output', output)

                self.assertEqual(completed.returncode, 0, completed.stderr)
                workbook = openpyxl.load_workbook(output, data_only=False)
                self.addCleanup(workbook.close)
                sheet = workbook['Data']
                self.assertEqual(tuple(cell.value for cell in sheet[2][:3]), ('new', None, 5))
                self.assertEqual(tuple(cell.value for cell in sheet[3][:3]), (None, None, None))
                self.assertEqual(sheet['B1'].value, 'Optional')
                self.assertEqual(sheet['D2'].value, '=SUM(C2:C3)' if is_table else None)
                self.assertEqual(sheet['D3'].value, 17 if is_table else None)

    def test_merge_does_not_convert_an_unmapped_first_row_constant_to_text(self):
        template = self.workbook('template.xlsx', {'Data': [['ID', 'Amount', 17]]})
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli('merge', '--template', template, '--input', source, '--output', output)

        self.assertEqual(completed.returncode, 0, completed.stderr)
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        sheet = workbook['Data']
        self.assertEqual((sheet['C1'].value, sheet['C1'].data_type), (17, 'n'))
        self.assertEqual((sheet['A2'].value, sheet['B2'].value), ('new', 5))

    def test_merge_refuses_source_column_shift_with_template_references(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount']],
            'Summary': [['Total'], ['=SUM(Data!B2:B9)']],
        })
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli('merge', '--template', template, '--input', source,
                                 '--output', output, '--add-source-column')

        self.assertEqual(completed.returncode, 3, completed.stderr)
        self.assertIn('Summary!A2', completed.stderr)
        self.assertIn('表名', completed.stderr)
        self.assertFalse(output.exists())
        self.assertEqual(list(self.folder.glob('merged*')), [])

    def test_merge_refuses_source_column_shift_on_excel_table(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount'], ['old', 10]],
        })
        workbook = openpyxl.load_workbook(template)
        workbook['Data'].add_table(Table(displayName='Records', ref='A1:B2'))
        workbook.save(template)
        workbook.close()
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli('merge', '--template', template, '--input', source,
                                 '--output', output, '--add-source-column')

        self.assertEqual(completed.returncode, 3, completed.stderr)
        self.assertIn('Records', completed.stderr)
        self.assertFalse(output.exists())

    def test_merge_refuses_to_overwrite_data_below_excel_table(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount'], ['old', 10], ['outside', '=SUM(B2:B2)']],
        })
        workbook = openpyxl.load_workbook(template)
        workbook['Data'].add_table(Table(displayName='Records', ref='A1:B2'))
        workbook.save(template)
        workbook.close()
        source = self.workbook('source.xlsx', {
            'Data': [['ID', 'Amount'], ['new-1', 5], ['new-2', 7]],
        })
        output = self.folder / 'merged.xlsx'
        original = template.read_bytes()

        completed = self.run_cli('merge', '--template', template, '--input', source, '--output', output)

        self.assertEqual(completed.returncode, 3, completed.stderr)
        self.assertIn('A3', completed.stderr)
        self.assertFalse(output.exists())
        self.assertEqual(template.read_bytes(), original)

    def test_merge_allows_source_column_with_unrelated_formula(self):
        template = self.workbook('template.xlsx', {
            'Data': [['ID', 'Amount']],
            'Notes': [['Input', 'Double'], [50, '=A2*2']],
        })
        source = self.workbook('source.xlsx', {'Data': [['ID', 'Amount'], ['new', 5]]})
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli('merge', '--template', template, '--input', source,
                                 '--output', output, '--add-source-column')

        self.assertEqual(completed.returncode, 0, completed.stderr)
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        self.assertEqual(list(workbook['Data'].values),
                         [('表名', 'ID', 'Amount'), ('source', 'new', 5)])
        self.assertEqual(workbook['Notes']['B2'].value, '=A2*2')

    def test_merge_refuses_to_overwrite_existing_output(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名']]})
        source = self.workbook('source.xlsx', {'人员': [['姓名'], ['新数据']]})
        output = self.workbook('existing.xlsx', {'旧结果': [['不可覆盖']]})
        original = output.read_bytes()

        completed = self.run_cli(
            'merge', '--template', template, '--input', source,
            '--output', output, '--sheet-map', '人员=人员',
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('输出文件已存在', completed.stderr)
        self.assertEqual(output.read_bytes(), original)

    def test_merge_reports_formula_without_cached_value(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名', '结果']]})
        source = self.workbook('source.xlsx', {
            '人员': [['姓名', '结果'], ['张三', '=1+1']],
        })
        output = self.folder / 'merged.xlsx'

        completed = self.run_cli(
            'merge', '--template', template, '--input', source,
            '--output', output, '--sheet-map', '人员=人员',
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn('警告', completed.stdout)
        self.assertIn('没有缓存计算值', completed.stdout)
        workbook = openpyxl.load_workbook(output, data_only=False)
        self.addCleanup(workbook.close)
        self.assertIsNone(workbook['人员']['B2'].value)

    def test_split_command_writes_one_file_per_group(self):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '张三'], ['销售', '李四']],
        })
        output_dir = self.folder / 'split-output'

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '人员=部门',
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(sorted(path.name for path in output_dir.glob('*.xlsx')),
                         ['研发.xlsx', '销售.xlsx'])
        workbook = openpyxl.load_workbook(output_dir / '研发.xlsx', data_only=False)
        self.addCleanup(workbook.close)
        self.assertEqual(list(workbook['人员'].values), [('姓名',), ('张三',)])

    def test_split_reports_rows_skipped_for_empty_group_value(self):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '保留'], ['', '跳过']],
        })
        output_dir = self.folder / 'split-output'

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '人员=部门',
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn('Sheet「人员」', completed.stdout)
        self.assertIn('异常明细: 1 行', completed.stdout)

    def test_split_failure_never_prints_completion_message(self):
        source = self.workbook('cross-group-rule.xlsx', {
            '数据': [
                ['部门', '选项', '数值'],
                ['甲', 'A', 1],
                ['乙', 'B', 2],
            ],
        })
        workbook = openpyxl.load_workbook(source)
        worksheet = workbook['数据']
        validation = DataValidation(type='list', formula1='$B$2:$B$3')
        validation.add('C2:C3')
        worksheet.add_data_validation(validation)
        workbook.save(source)
        workbook.close()
        output_dir = self.folder / 'should-not-exist'

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '数据=部门',
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('数据验证公式无法安全迁移', completed.stderr)
        self.assertNotIn('完成', completed.stdout)
        self.assertNotIn('已生成', completed.stdout)
        self.assertFalse(output_dir.exists())

    def test_missing_input_returns_input_error_without_partial_output(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名']]})
        output = self.folder / 'should-not-exist.xlsx'

        completed = self.run_cli(
            'merge', '--template', template,
            '--input', self.folder / 'missing.xlsx', '--output', output,
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('不存在', completed.stderr)
        self.assertFalse(output.exists())

    def test_unmatched_sheet_requires_explicit_mapping(self):
        template = self.workbook('template.xlsx', {'汇总': [['姓名']]})
        source = self.workbook('source.xlsx', {'人员': [['姓名'], ['张三']]})
        output = self.folder / 'should-not-exist.xlsx'

        completed = self.run_cli(
            'merge', '--template', template, '--input', source, '--output', output,
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('Sheet 映射', completed.stderr)
        self.assertFalse(output.exists())

    def test_merge_refuses_unconfirmed_discarded_columns(self):
        template = self.workbook('template.xlsx', {'人员': [['姓名']]})
        source = self.workbook('source.xlsx', {
            '人员': [['姓名', '未配置列'], ['张三', '待确认']],
        })
        output = self.folder / 'should-not-exist.xlsx'

        completed = self.run_cli(
            'merge', '--template', template, '--input', source, '--output', output,
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('列不在模板中', completed.stderr)
        self.assertFalse(output.exists())

    def test_split_missing_input_returns_input_error_without_output_dir(self):
        output_dir = self.folder / 'should-not-exist'

        completed = self.run_cli(
            'split', '--source', self.folder / 'missing.xlsx',
            '--output-dir', output_dir, '--sheet', '人员=部门',
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('不存在', completed.stderr)
        self.assertFalse(output_dir.exists())

    def test_split_refuses_unknown_column_without_partial_files(self):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '张三']],
        })
        output_dir = self.folder / 'should-not-contain-files'

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '人员=不存在的列',
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('未找到拆分列', completed.stderr)
        self.assertFalse(output_dir.exists())

    def test_split_can_rename_a_single_output_sheet(self):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '张三']],
        })
        output_dir = self.folder / 'split-output'

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '人员=部门', '--rename-sheet',
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        workbook = openpyxl.load_workbook(output_dir / '研发.xlsx', data_only=False)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ['研发'])

    def test_split_refuses_existing_output_directory(self):
        source = self.workbook('source.xlsx', {
            '人员': [['部门', '姓名'], ['研发', '张三']],
        })
        output_dir = self.folder / 'existing'
        output_dir.mkdir()
        marker = output_dir / 'keep.txt'
        marker.write_text('unchanged', encoding='utf-8')

        completed = self.run_cli(
            'split', '--source', source, '--output-dir', output_dir,
            '--sheet', '人员=部门',
        )

        self.assertEqual(completed.returncode, 3)
        self.assertIn('输出目录已存在', completed.stderr)
        self.assertEqual(marker.read_text(encoding='utf-8'), 'unchanged')
        self.assertEqual(list(output_dir.glob('*.xlsx')), [])

    def test_help_is_available_without_starting_gui(self):
        completed = self.run_cli('--help')
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn('merge', completed.stdout)
        self.assertIn('split', completed.stdout)


class HeadlessCoreStructureTests(unittest.TestCase):
    def test_core_modules_do_not_import_tkinter(self):
        package = ROOT / 'excel_combiner'
        core_files = [package / 'merge_core.py', package / 'split_core.py']
        for path in core_files:
            tree = ast.parse(path.read_text(encoding='utf-8'), filename=str(path))
            imported = {
                alias.name
                for node in ast.walk(tree)
                if isinstance(node, ast.Import)
                for alias in node.names
            }
            imported.update(
                node.module or ''
                for node in ast.walk(tree)
                if isinstance(node, ast.ImportFrom)
            )
            self.assertFalse(any(name == 'tkinter' or name.startswith('tkinter.')
                                 for name in imported), path)

    def test_core_modules_have_no_mutable_task_globals(self):
        package = ROOT / 'excel_combiner'
        for path in (package / 'merge_core.py', package / 'split_core.py'):
            tree = ast.parse(path.read_text(encoding='utf-8'), filename=str(path))
            mutable_assignments = []
            for node in tree.body:
                if isinstance(node, (ast.Assign, ast.AnnAssign)):
                    value = node.value
                    if isinstance(value, (ast.List, ast.Dict, ast.Set,
                                          ast.ListComp, ast.DictComp, ast.SetComp)):
                        mutable_assignments.append(node.lineno)
            self.assertEqual(mutable_assignments, [], path)


if __name__ == '__main__':
    unittest.main()
