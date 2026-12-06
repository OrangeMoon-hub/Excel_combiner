"""Headless merge engine shared by GUI and CLI entry points."""

import csv
import os
import tempfile
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional, Set

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import range_boundaries
from openpyxl.workbook.properties import CalcProperties

from .errors import DecisionRequired, InputError, ProcessingError
from .models import MergeRequest, MergeRunResult


Logger = Optional[Callable[[str], None]]


def _emit(logger: Logger, message: str) -> None:
    if logger is not None:
        logger(message)


def _requires_decision(message):
    raise DecisionRequired(message)


@dataclass
class MergeDecisions:
    """Callbacks supplied by a UI; strict defaults refuse to guess."""

    extra_sheet_map: Callable = lambda filename, sheets, targets: _requires_decision(
        '%s 需要明确的 Sheet 映射: %s' % (filename, ', '.join(sheets)))
    extra_columns: Callable = lambda filename, sheet, header_len, rows: _requires_decision(
        '%s / %s 存在超出表头的数据列' % (filename, sheet))
    no_header: Callable = lambda filename, sheet, column: _requires_decision(
        '%s / %s 存在无列名的数据列' % (filename, sheet))
    discarded_columns: Callable = lambda filename, sheet, columns: _requires_decision(
        '%s / %s 的列不在模板中: %s' % (filename, sheet, ', '.join(columns)))
    duplicate_column: Callable = lambda *args: _requires_decision(
        '存在无法自动判断的同名列，请在 GUI 中确认或调整输入')
    warning: Callable[[str, str], None] = lambda title, message: None


@dataclass
class MergeTaskState:
    exceptions: List[dict] = field(default_factory=list)
    cancelled_tables: List[dict] = field(default_factory=list)
    source_headers: Dict[str, Set[str]] = field(default_factory=dict)


def read_csv(filepath):
    with open(filepath, 'r', encoding='utf-8-sig') as source:
        rows = [row for row in csv.reader(source) if row]
    return {'Sheet1': rows} if rows else {}


def read_xlsx(filepath, logger=None):
    """Read formulas as their last calculated values for position-safe merge."""
    formula_wb = openpyxl.load_workbook(filepath, data_only=False, read_only=True)
    value_wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    try:
        result = {}
        converted = 0
        missing_cache = 0
        for worksheet in formula_wb.worksheets:
            value_ws = value_wb[worksheet.title]
            rows = []
            for row_number, row in enumerate(worksheet.iter_rows(values_only=True), 1):
                values = []
                for column_number, value in enumerate(row, 1):
                    formula_cell = worksheet.cell(row=row_number, column=column_number)
                    if formula_cell.data_type == 'f':
                        converted += 1
                        value = value_ws.cell(row=row_number, column=column_number).value
                        if value is None:
                            missing_cache += 1
                    if value is None:
                        value = ''
                    elif row_number == 1:
                        # Column matching is text based, but data rows must keep
                        # their original Excel types (number, date, boolean, text).
                        value = str(value)
                    values.append(value)
                if any(value != '' for value in values):
                    rows.append(values)
            result[worksheet.title] = rows
        if converted:
            _emit(logger, '  %s: %d 个公式按缓存计算值合并，不复制公式' %
                  (Path(filepath).name, converted))
        if missing_cache:
            _emit(logger, '  警告: %s 有 %d 个公式没有缓存计算值，合并时留空' %
                  (Path(filepath).name, missing_cache))
        return result
    finally:
        formula_wb.close()
        value_wb.close()


def read_table(filepath, logger=None):
    return read_csv(filepath) if str(filepath).lower().endswith('.csv') else read_xlsx(filepath, logger)


def read_big_table(filepath, add_source_column=False, logger=None):
    sheets = read_table(filepath)
    if not sheets:
        raise InputError('模板没有任何 Sheet')
    for sheet_name, data in sheets.items():
        if not data or not data[0]:
            raise InputError('Sheet「%s」表头为空' % sheet_name)
    snapshot = {name: [list(data[0])] for name, data in sheets.items()}
    if add_source_column:
        for sheet_name in snapshot:
            header = snapshot[sheet_name][0]
            if not header or header[0] != '表名':
                snapshot[sheet_name][0] = ['表名'] + header
                _emit(logger, '  Sheet「%s」计划在首列插入“表名”列' % sheet_name)
    _emit(logger, '模板快照已读取: %s' % filepath)
    return snapshot


def _basename_no_ext(filename):
    return os.path.splitext(os.path.basename(filename))[0]


def _column_letter(index):
    return openpyxl.utils.get_column_letter(index + 1)


def _sample_values(values, maximum=5):
    return ','.join(str(value) if value not in ('', None) else '' for value in values[:maximum])


def _resolve_duplicates(small_header, rows, duplicate_names, big_header, big_groups,
                        filename, sheet_name, state, decisions, logger):
    big_to_small = {}
    for column_name, small_indexes in duplicate_names.items():
        big_indexes = big_groups.get(column_name, [])
        if not big_indexes:
            continue
        columns = []
        first_values = None
        all_same = True
        for small_index in small_indexes:
            values = [row[small_index] if small_index < len(row) else '' for row in rows]
            columns.append((small_index, values))
            if first_values is None:
                first_values = values
            elif values != first_values:
                all_same = False
        if all_same:
            for big_index in big_indexes:
                big_to_small[big_index] = small_indexes[0]
            continue
        if len(small_indexes) == len(big_indexes):
            for big_index, small_index in zip(big_indexes, small_indexes):
                big_to_small[big_index] = small_index
            continue
        choices = [(index, values, _column_letter(index)) for index, values in columns]
        for position, big_index in enumerate(big_indexes, 1):
            choice = decisions.duplicate_column(
                column_name, position, len(big_indexes), len(small_indexes), choices,
                filename, sheet_name)
            if choice == 'cancel_table':
                return None, True
            if isinstance(choice, int):
                big_to_small[big_index] = choice
            elif choice == 'ignore':
                big_to_small[big_index] = None
        used = {value for key, value in big_to_small.items() if key in big_indexes}
        for small_index in small_indexes:
            if small_index not in used:
                values = [row[small_index] if small_index < len(row) else '' for row in rows]
                state.exceptions.append({
                    'filename': filename, 'sheet': sheet_name, 'row_num': '-',
                    'col_name': column_name, 'col1_pos': _column_letter(small_index),
                    'col1_val': _sample_values(values) + ' (共%d行)' % len(rows),
                    'col2_pos': '-', 'col2_val': '-', 'exc_type': '同名列未选择',
                    'action': '忽略',
                })
    return big_to_small, False


def process_small_table(filepath, filename, big_snapshot, sheet_mapping=None,
                        add_source_column=False, state=None, decisions=None, logger=None):
    state = state if state is not None else MergeTaskState()
    decisions = decisions if decisions is not None else MergeDecisions()
    try:
        small_sheets = read_table(filepath, logger)
    except Exception as exc:
        raise InputError('读取 %s 失败: %s' % (filename, exc))
    big_names = set(big_snapshot)
    small_names = set(small_sheets)
    mapped_sheets = []
    if sheet_mapping is None:
        mapping = {name: name for name in small_sheets}
        extra_sheets = sorted(small_names - big_names)
        if extra_sheets:
            extra_mapping = decisions.extra_sheet_map(filename, extra_sheets, big_names)
            if extra_mapping is None:
                state.cancelled_tables.append({'filename': filename, 'reason': '用户取消合并'})
                return False, None
            mapping.update(extra_mapping)
    else:
        mapping = dict(sheet_mapping)
    for source_sheet, data in small_sheets.items():
        default_target = source_sheet if source_sheet in big_names else None
        target = mapping[source_sheet] if source_sheet in mapping else default_target
        if target not in big_names:
            _emit(logger, '  %s: Sheet「%s」已跳过' % (filename, source_sheet))
            continue
        mapped_sheets.append((source_sheet, target, data))
    matched = {target for _, target, _ in mapped_sheets}
    if not matched:
        state.cancelled_tables.append({'filename': filename, 'reason': 'Sheet名称不匹配'})
        state.exceptions.append({
            'filename': filename, 'sheet': '-', 'row_num': '-', 'col_name': '-',
            'col1_pos': '-', 'col1_val': '-', 'col2_pos': '-', 'col2_val': '-',
            'exc_type': 'Sheet名称不匹配', 'action': '取消合并',
        })
        decisions.warning('Sheet 不匹配', '小表 %s 的 Sheet 名称与模板不一致，已跳过。' % filename)
        return False, None
    row_cache = {name: [] for name in big_snapshot if name in matched}
    source_headers = {}
    for source_sheet, target_sheet, data in mapped_sheets:
        big_header = big_snapshot[target_sheet][0]
        if not data or not data[0]:
            _emit(logger, '  %s / %s: 无表头，跳过' % (filename, source_sheet))
            continue
        small_header = data[0]
        rows = data[1:]
        if not rows:
            continue
        header_len = len(small_header)
        extra_rows = [(number, len(row), row[header_len:])
                      for number, row in enumerate(rows, 2) if len(row) > header_len]
        if extra_rows:
            if decisions.extra_columns(filename, source_sheet, header_len, extra_rows) == 'cancel_table':
                state.cancelled_tables.append({'filename': filename, 'reason': '用户取消合并'})
                return False, None
            maximum = max(len(extra) for _, _, extra in extra_rows)
            for offset in range(maximum):
                values = [str(extra[offset]) if offset < len(extra) else ''
                          for _, _, extra in extra_rows]
                state.exceptions.append({
                    'filename': filename, 'sheet': source_sheet, 'row_num': '全部行',
                    'col_name': '超表头列数', 'col1_pos': _column_letter(header_len + offset),
                    'col1_val': _sample_values(values) + ' (共%d行)' % len(extra_rows),
                    'col2_pos': '-', 'col2_val': '-', 'exc_type': '超表头列数',
                    'action': '忽略多余列',
                })
        for column_index, header in enumerate(small_header):
            if header != '':
                continue
            if decisions.no_header(filename, source_sheet, column_index) == 'cancel_table':
                state.cancelled_tables.append({'filename': filename, 'reason': '用户取消合并'})
                return False, None
            values = [row[column_index] if column_index < len(row) else '' for row in rows]
            state.exceptions.append({
                'filename': filename, 'sheet': source_sheet, 'row_num': '-',
                'col_name': '数据异常，无列名', 'col1_pos': _column_letter(column_index),
                'col1_val': _sample_values(values) + ' (共%d行)' % len(rows),
                'col2_pos': '-', 'col2_val': '-', 'exc_type': '无列名', 'action': '忽略',
            })
        big_groups = {}
        for index, name in enumerate(big_header):
            big_groups.setdefault(name, []).append(index)
        small_groups = {}
        for index, name in enumerate(small_header):
            if name != '':
                small_groups.setdefault(name, []).append(index)
        discarded = [name for name in small_header if name != '' and name not in big_groups]
        if discarded:
            if decisions.discarded_columns(filename, source_sheet, discarded) == 'cancel_table':
                state.cancelled_tables.append({'filename': filename, 'reason': '用户取消合并'})
                return False, None
            for column_name in discarded:
                small_index = small_header.index(column_name)
                values = [row[small_index] if small_index < len(row) else '' for row in rows]
                state.exceptions.append({
                    'filename': filename, 'sheet': source_sheet, 'row_num': '-',
                    'col_name': column_name, 'col1_pos': _column_letter(small_index),
                    'col1_val': _sample_values(values) + ' (共%d行)' % len(rows),
                    'col2_pos': '-', 'col2_val': '-', 'exc_type': '列名不存在于大表',
                    'action': '忽略并继续',
                })
        duplicates = {name: indexes for name, indexes in small_groups.items()
                      if len(indexes) > 1}
        big_to_small, cancelled = _resolve_duplicates(
            small_header, rows, duplicates, big_header, big_groups,
            filename, source_sheet, state, decisions, logger)
        if cancelled:
            state.cancelled_tables.append({'filename': filename, 'reason': '用户取消合并'})
            return False, None
        source_headers.setdefault(target_sheet, set()).update(small_groups)
        for row in rows:
            output_row = []
            for big_index, column_name in enumerate(big_header):
                if add_source_column and column_name == '表名':
                    output_row.append(_basename_no_ext(filename))
                elif big_index in big_to_small:
                    small_index = big_to_small[big_index]
                    output_row.append(row[small_index] if small_index is not None and small_index < len(row) else '')
                elif column_name in small_groups:
                    small_index = small_groups[column_name][0]
                    output_row.append(row[small_index] if small_index < len(row) else '')
                else:
                    output_row.append('')
            row_cache[target_sheet].append(output_row)
    for target_sheet, headers in source_headers.items():
        state.source_headers.setdefault(target_sheet, set()).update(headers)
    return True, row_cache


def _ambiguous_data_area(worksheet, column):
    raise InputError(
        'Sheet「%s」从 %s 列起无法区分数据列和模板辅助区。'
        '请将数据区定义为从 A1 开始的 Excel 表，或把辅助区移到单独的工作表。'
        % (worksheet.title, openpyxl.utils.get_column_letter(column)))


def _template_data_area(worksheet, header, matched_headers):
    """Return the writable column count and last row containing old records."""
    known_headers = matched_headers if matched_headers is not None else set()
    for table in worksheet.tables.values():
        first_col, first_row, last_col, last_row = range_boundaries(table.ref)
        if (first_col, first_row) != (1, 1):
            continue
        outside_headers = set(header[last_col:]) - set(header[:last_col])
        if (list(header[:last_col]) != table.column_names or table.headerRowCount != 1
                or table.totalsRowCount or table.totalsRowShown
                or outside_headers & known_headers):
            raise InputError(
                'Sheet「%s」的 Excel 表「%s」与合并字段不一致或含汇总行。'
                '请核对表头，将参与合并的字段纳入表范围，并移除汇总行后重试。'
                % (worksheet.title, table.displayName))
        return last_col, last_row

    width = _plain_template_data_width(worksheet, header, known_headers)
    if matched_headers is not None:
        _check_unmapped_template_columns(
            worksheet, header[:width], known_headers, bounded_on_right=width < len(header))
    return width, worksheet.max_row


def _plain_template_data_width(worksheet, header, matched_headers):
    header_cells = worksheet[1][:len(header)]
    if not any(cell.value in (None, '') for cell in header_cells):
        return len(header)
    body = {
        column for row in worksheet.iter_rows(min_row=2, max_col=len(header), values_only=True)
        for column, value in enumerate(row, 1) if value not in (None, '')
    }
    occupied = sorted(body | {cell.column for cell in header_cells if cell.value not in (None, '')})
    gaps = [(left, right) for left, right in zip(occupied, occupied[1:])
            if right > left + 1 and any(header[:left])]
    width = len(header)
    for index, (left, right) in enumerate(gaps):
        end = gaps[index + 1][0] if index + 1 < len(gaps) else len(header)
        block_header = header[right - 1:end]
        names = set(header[right - 1:]) & matched_headers
        block_cells = header_cells[right - 1:end]
        literal_headers = {str(cell.value) for cell in block_cells
                           if cell.value not in (None, '') and cell.data_type != 'f'}
        has_records = any(right <= column <= end for column in body)
        has_header_formula = any(cell.data_type == 'f' for cell in block_cells)
        if names:
            block_matches = names & set(block_header)
            if (not block_matches <= literal_headers or block_matches & set(header[:left])
                    or (not block_matches and (has_records or has_header_formula))):
                _ambiguous_data_area(worksheet, right)
            continue
        if literal_headers and (has_records or has_header_formula):
            _ambiguous_data_area(worksheet, right)
        if width == len(header):
            if not (set(header[:left]) & matched_headers):
                _ambiguous_data_area(worksheet, right)
            # Keep unmatched header-only cells in place as well. Rewriting
            # them could change a numeric constant into a text heading.
            width = left
    return width


def _check_unmapped_template_columns(worksheet, header, matched_headers, *, bounded_on_right):
    matched_columns = [column for column, name in enumerate(header, 1)
                       if name in matched_headers]
    first_matched = min(matched_columns, default=0)
    last_matched = max(matched_columns, default=0)
    last_row = worksheet.max_row
    for column, name in enumerate(header, 1):
        if name in matched_headers:
            continue
        # Keep legacy cleanup for unnamed cells inside an identified record.
        # A formula or a standalone note can still be outside the record.
        unnamed_spacer = (not name and first_matched < column
                          and (column < last_matched or bounded_on_right)
                          and worksheet.cell(row=1, column=column).value in (None, ''))
        for row in range(1, last_row + 1):
            cell = worksheet.cell(row=row, column=column)
            if cell.data_type != 'f':
                if row == 1 or cell.value in (None, ''):
                    continue
                if unnamed_spacer and any(
                        worksheet.cell(row=row, column=mapped).value not in (None, '')
                        for mapped in matched_columns):
                    continue
            raise InputError(
                'Sheet「%s」的 %s 所在列没有对应的来源字段，合并会覆盖已有内容。'
                '请将数据区定义为从 A1 开始的 Excel 表，补齐来源字段，'
                '或把辅助区移到单独的工作表。'
                % (worksheet.title, cell.coordinate))


def _uses_shifted_columns(formula, local_sheet, shifted_sheet):
    if not isinstance(formula, str):
        return True
    try:
        for token in Tokenizer(formula).items:
            if (token.type == 'FUNC' and token.subtype == 'OPEN'
                    and token.value[:-1].split('.')[-1].upper() in ('INDIRECT', 'OFFSET')):
                return True
            if token.type != 'OPERAND' or token.subtype != 'RANGE':
                continue
            sheet, separator, reference = token.value.rpartition('!')
            target = sheet.strip("'").replace("''", "'") if separator else local_sheet
            if target.casefold() == shifted_sheet.casefold() or ':' in sheet or '[' in sheet:
                return True
            min_col, min_row, _, _ = range_boundaries(reference)
            if (min_col is None or min_row is None) and ':' not in reference:
                return True
    except (TokenizerError, ValueError):
        return True
    return False


def _check_source_column_shift(workbook, worksheet):
    reason = ''
    if worksheet.tables:
        reason = 'Excel 表「%s」的表头会错位' % next(iter(worksheet.tables))
    elif worksheet['A1'].data_type == 'f':
        reason = '首列表头由公式生成，无法确认插列后的字段位置'
    elif worksheet.auto_filter.ref or workbook.defined_names or any(
            sheet.defined_names for sheet in workbook.worksheets):
        reason = '模板含筛选范围或已定义名称，无法保证插列后的引用'
    elif (worksheet.conditional_formatting or worksheet.data_validations.dataValidation
          or worksheet._charts):
        reason = '模板页含条件格式、数据验证或图表，无法保证插列后的引用'
    else:
        dependency = next((
            cell for sheet in workbook.worksheets for row in sheet.iter_rows() for cell in row
            if cell.data_type == 'f' and _uses_shifted_columns(
                cell.value, sheet.title, worksheet.title)
        ), None)
        if dependency is not None:
            reason = '公式 %s!%s 的引用可能错位' % (
                dependency.parent.title, dependency.coordinate)
    if reason:
        raise InputError(
            'Sheet「%s」无法安全插入「表名」列：%s。'
            '请关闭「标注数据来源」，或在 Excel 中先准备好首列「表名」再重试。'
            % (worksheet.title, reason))


def _write_template_sheet(worksheet, rows, header, width, old_last_row, *, mapped_headers=None):
    last_written_row = len(rows) + 1
    for table in worksheet.tables.values():
        first_col, first_row, _, _ = range_boundaries(table.ref)
        if ((first_col, first_row) != (1, 1) and first_col <= width
                and first_row <= max(last_written_row, old_last_row)):
            raise InputError(
                'Sheet「%s」的 Excel 表「%s」与待写入或清理的区域重叠。'
                '请将目标数据表从 A1 开始布置，并把其他表移出合并区域。'
                % (worksheet.title, table.displayName))
    for row_number, values in enumerate(rows, 2):
        if row_number > old_last_row:
            for column in range(1, width + 1):
                cell = worksheet.cell(row=row_number, column=column)
                if cell.value not in (None, '') or isinstance(cell, openpyxl.cell.cell.MergedCell):
                    raise InputError(
                        'Sheet「%s」的 %s 位于 Excel 表数据范围外，新记录会覆盖它。'
                        '请将该单元格移出写入区，或在 Excel 中确认并调整数据表范围。'
                        % (worksheet.title, cell.coordinate))
        for column, value in enumerate(values[:width], 1):
            worksheet.cell(row=row_number, column=column).value = value
    for column, value in enumerate(header[:width], 1):
        if mapped_headers is None or value in mapped_headers:
            worksheet.cell(row=1, column=column).value = value
    for row_number in range(last_written_row + 1, old_last_row + 1):
        for column in range(1, width + 1):
            cell = worksheet.cell(row=row_number, column=column)
            if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                cell.value = None


def write_result_with_template(template_path, output_path, row_data, snapshot, *,
                               state=None, add_source_column=False):
    keep_vba = str(template_path).lower().endswith('.xlsm')
    workbook = openpyxl.load_workbook(template_path, data_only=False, keep_vba=keep_vba)
    written = []
    try:
        for sheet_name, rows in (row_data or {}).items():
            if not rows:
                continue
            if sheet_name in workbook.sheetnames:
                worksheet = workbook[sheet_name]
                header = snapshot.get(sheet_name, [[]])[0]
                mapped_headers = None
                if header:
                    inserted = add_source_column and worksheet['A1'].value != '表名'
                    if inserted:
                        _check_source_column_shift(workbook, worksheet)
                    matched = state.source_headers.get(sheet_name, set()) if state else None
                    if matched is not None and add_source_column:
                        matched = matched | {'表名'}
                    width, old_max = _template_data_area(worksheet, header[int(inserted):], matched)
                    width += int(inserted)
                    if not inserted:
                        mapped_headers = matched
                else:
                    width = max((len(row) for row in rows), default=0)
                    old_max = worksheet.max_row
                _write_template_sheet(
                    worksheet, rows, header, width, old_max, mapped_headers=mapped_headers)
            else:
                worksheet = workbook.create_sheet(title=sheet_name)
                for values in rows:
                    worksheet.append(values)
            written.append(sheet_name)
        if workbook.calculation is None:
            workbook.calculation = CalcProperties()
        workbook.calculation.calcMode = 'auto'
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.save(output_path)
        return written, list(workbook.sheetnames)
    finally:
        workbook.close()


def _audit_sheets(result, state):
    if state.exceptions:
        header = ['文件名', 'Sheet', '行号', '列名', '列1位置', '列1值',
                  '列2位置(若同名)', '列2值(若同名)', '异常类型', '用户操作']
        result['异常记录'] = [header] + [[
            item.get('filename', ''), item.get('sheet', ''), item.get('row_num', ''),
            item.get('col_name', ''), item.get('col1_pos', ''), item.get('col1_val', ''),
            item.get('col2_pos', ''), item.get('col2_val', ''),
            item.get('exc_type', ''), item.get('action', '')] for item in state.exceptions]
    if state.cancelled_tables:
        result['取消合并的表名'] = [['被取消的表名', '取消原因']] + [
            [item['filename'], item['reason']] for item in state.cancelled_tables]


def run_merge(request: MergeRequest, logger=None) -> MergeRunResult:
    template = Path(request.template)
    inputs = [Path(path) for path in request.inputs]
    output = Path(request.output)
    if not template.is_file():
        raise InputError('模板文件不存在: %s' % template)
    if not inputs:
        raise InputError('至少需要一个 --input 输入文件')
    for path in inputs:
        if not path.is_file():
            raise InputError('输入文件不存在: %s' % path)
    if output.exists() and output.resolve() in [template.resolve()] + [path.resolve() for path in inputs]:
        raise InputError('输出路径不能覆盖模板或输入文件: %s' % output)
    if output.exists():
        raise InputError('输出文件已存在，请指定一个新文件名: %s' % output)
    state = MergeTaskState()
    try:
        snapshot = read_big_table(template, request.add_source_column, logger)
        result = OrderedDict((name, []) for name in snapshot)
        for path in inputs:
            mapping = request.sheet_mapping if request.sheet_mapping else None
            ok, rows = process_small_table(
                path, path.name, snapshot, mapping, request.add_source_column,
                state, MergeDecisions(), logger)
            if not ok:
                raise InputError('%s 未产生可合并数据' % path.name)
            for sheet_name, values in rows.items():
                result[sheet_name].extend(values)
        output_sheets = OrderedDict((name, rows) for name, rows in result.items() if rows)
        _audit_sheets(output_sheets, state)
        if not output_sheets:
            raise InputError('没有数据可写入')
        output.parent.mkdir(parents=True, exist_ok=True)
        suffix = output.suffix or '.xlsx'
        descriptor, temporary_name = tempfile.mkstemp(
            prefix=output.stem + '-', suffix=suffix, dir=str(output.parent))
        os.close(descriptor)
        temporary = Path(temporary_name)
        try:
            written, _ = write_result_with_template(
                template, temporary, output_sheets, snapshot, state=state,
                add_source_column=request.add_source_column)
            temporary.replace(output)
        finally:
            if temporary.exists():
                temporary.unlink()
        return MergeRunResult(output, written, state.exceptions, state.cancelled_tables)
    except (InputError, DecisionRequired):
        raise
    except Exception as exc:
        raise ProcessingError('合并失败: %s' % exc)
