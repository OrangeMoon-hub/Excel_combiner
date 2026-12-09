"""Headless split engine. This module has no GUI or task-global state."""

import csv
import re
import tempfile
import zipfile
from collections import OrderedDict
from copy import copy, deepcopy
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Callable, Optional
from xml.etree import ElementTree

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils import (column_index_from_string, coordinate_to_tuple,
                            get_column_letter, range_boundaries)
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange

from .errors import InputError, ProcessingError
from .models import RowLayout, SplitRequest, SplitRunResult


Logger = Optional[Callable[[str], None]]
EXCEPTION_STEM = '异常记录_拆分依据为空'
_SHEET_XML = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def _emit(logger: Logger, message: str) -> None:
    if logger is not None:
        logger(message)


@dataclass(frozen=True)
class FormulaCell:
    """Formula plus enough source context to relocate it during splitting."""

    formula: str
    origin: str
    sheet_name: str
    cached_value: object = None
    removed_column: int = None
    cached_type: Optional[str] = None


class SplitGroup(dict):
    """Backward-compatible sheet mapping with the original business group value."""

    def __init__(self, group_value):
        super().__init__()
        self.group_value = group_value
        self.sheet_plans = {}


class SplitPlan(dict):
    def __init__(self):
        super().__init__()
        self.exception_sheets = {}
        self.normal_rows = 0


def read_csv(filepath):
    with open(filepath, 'r', encoding='utf-8-sig') as source:
        rows = list(csv.reader(source))
    return {'Sheet1': rows} if rows else {}


def _empty_text_cache_coordinates(workbook, worksheet):
    # Excel writes an empty string result as t="str" with an explicitly empty <v>.
    # openpyxl's data-only view also returns None for a missing <v>.
    result = set()
    with workbook._archive.open(worksheet._worksheet_path) as xml:
        for _, element in ElementTree.iterparse(xml):
            if element.tag == _SHEET_XML + 'c' and element.get('t') == 'str':
                value = element.find(_SHEET_XML + 'v')
                if (element.find(_SHEET_XML + 'f') is not None
                        and value is not None and not value.text):
                    result.add(element.get('r'))
            elif element.tag == _SHEET_XML + 'row':
                element.clear()
    return result


def read_xlsx(filepath):
    formula_wb = openpyxl.load_workbook(filepath, data_only=False, read_only=True)
    value_wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    try:
        result = {}
        for worksheet in formula_wb.worksheets:
            value_ws = value_wb[worksheet.title]
            sheet_data = []
            empty_text_cache = None
            for cells, cached in zip(worksheet.iter_rows(), value_ws.iter_rows()):
                row_values = []
                for cell, cached_cell in zip(cells, cached):
                    value = cell.value
                    if cell.data_type == 'f':
                        cached_value = cached_cell.value
                        if cached_value is None and cached_cell.data_type == 'str':
                            if empty_text_cache is None:
                                empty_text_cache = _empty_text_cache_coordinates(value_wb, value_ws)
                            if cell.coordinate in empty_text_cache:
                                cached_value = ''
                        value = FormulaCell(
                            formula=value if str(value).startswith('=') else '=' + str(value),
                            origin=cell.coordinate,
                            sheet_name=worksheet.title,
                            cached_value=cached_value,
                            cached_type=cached_cell.data_type,
                        )
                    elif value is None:
                        value = ''
                    row_values.append(value)
                sheet_data.append(row_values)
            result[worksheet.title] = sheet_data
        return result
    finally:
        formula_wb.close()
        value_wb.close()


def read_table(filepath):
    return read_csv(filepath) if str(filepath).lower().endswith('.csv') else read_xlsx(filepath)


_A1_CELL_RE = re.compile(r'^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$')


def _unquote_sheet_name(value):
    if value.startswith("'") and value.endswith("'"):
        return value[1:-1].replace("''", "'")
    return value


def _translate_formula_reference(reference, formula_cell, destination):
    prefix = ''
    coordinate = reference
    if '!' in reference:
        sheet_part, coordinate = reference.rsplit('!', 1)
        if _unquote_sheet_name(sheet_part).casefold() != formula_cell.sheet_name.casefold():
            return reference
        prefix = sheet_part + '!'
    endpoints = coordinate.split(':')
    if len(endpoints) > 2:
        return reference
    parsed = [_A1_CELL_RE.match(endpoint) for endpoint in endpoints]
    if not all(parsed):
        return reference
    origin_match = _A1_CELL_RE.match(formula_cell.origin)
    destination_match = _A1_CELL_RE.match(destination)
    if origin_match is None or destination_match is None:
        return reference
    row_delta = int(destination_match.group(4)) - int(origin_match.group(4))
    translated = []
    for match in parsed:
        column_absolute, letters, row_absolute, row_text = match.groups()
        column_number = column_index_from_string(letters)
        if formula_cell.removed_column:
            if column_number == formula_cell.removed_column:
                return '#REF!'
            if column_number > formula_cell.removed_column:
                column_number -= 1
        row_number = int(row_text)
        if not row_absolute:
            row_number += row_delta
            if row_number < 1:
                return '#REF!'
        translated.append('%s%s%s%d' % (
            column_absolute, get_column_letter(column_number), row_absolute, row_number))
    return prefix + ':'.join(translated)


def _translate_split_formula(formula_cell, destination, logger=None):
    try:
        pieces = []
        for token in Tokenizer(formula_cell.formula).items:
            value = token.value
            if token.type == 'OPERAND' and token.subtype == 'RANGE':
                value = _translate_formula_reference(value, formula_cell, destination)
            pieces.append(value)
        return '=' + ''.join(pieces)
    except Exception as exc:
        _emit(logger, '  警告: 公式 %s 无法安全调整，将使用缓存值: %s' %
              (formula_cell.origin, exc))
        return None


def write_xlsx(filepath, sheets_data, logger=None, *, literal_text=False):
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    translated_count = 0
    cached_count = 0
    for sheet_name, rows in sheets_data.items():
        worksheet = workbook.create_sheet(title=sheet_name)
        for row_index, row in enumerate(rows, 1):
            for column_index, value in enumerate(row, 1):
                cell = worksheet.cell(row=row_index, column=column_index)
                if isinstance(value, FormulaCell):
                    formula = _translate_split_formula(value, cell.coordinate, logger)
                    if formula is not None:
                        cell.value = formula
                        translated_count += 1
                    elif value.cached_value is not None:
                        cell.value = value.cached_value
                        cached_count += 1
                    else:
                        cell.value = ''
                else:
                    cell.value = '' if value is None else value
                    if literal_text and isinstance(value, str):
                        cell.data_type = 's'
    workbook.calculation.calcMode = 'auto'
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.save(filepath)
    workbook.close()
    if translated_count:
        _emit(logger, '  已保护并调整 %d 个公式引用' % translated_count)
    if cached_count:
        _emit(logger, '  %d 个无法调整的公式已改用缓存计算值' % cached_count)


def sanitize_filename(name):
    name = str(name).strip()
    for character in '/\\:*?"<>|[]':
        name = name.replace(character, '_')
    name = name.strip('. ')
    if len(name) > 31:
        name = name[:31]
    if not name:
        name = '_空值_'
    reserved = {'CON', 'PRN', 'AUX', 'NUL'}
    reserved.update('COM%d' % number for number in range(1, 10))
    reserved.update('LPT%d' % number for number in range(1, 10))
    if name.split('.')[0].upper() in reserved:
        name = '_' + name
    return name[:31].rstrip('. ')


def _plain_cell_value(value):
    if isinstance(value, FormulaCell):
        return value.cached_value if value.cached_value is not None else ''
    return value


def _split_output_value(value, removed_column):
    if isinstance(value, FormulaCell):
        return replace(value, removed_column=removed_column)
    # Keep the source workbook's cell type. Converting numeric operands to text
    # makes formulas such as SUMPRODUCT calculate as zero after splitting.
    return value if value is not None else ''


@dataclass(frozen=True)
class SplitSheetPreview:
    header_row: int
    data_start_row: int
    headers: tuple
    split_column: Optional[int]
    first_record_row: Optional[int]
    first_group: Optional[str]


def _has_data(row):
    return any(value not in ('', None) and (not isinstance(value, str) or value.strip())
               for value in row)


def _group_value(row, column):
    value = _plain_cell_value(row[column - 1]) if column <= len(row) else None
    return str(value).strip() if value is not None else ''


def inspect_split_sheet(filepath, sheet_name, rows, layout=RowLayout(), split_name=None):
    """Resolve physical row numbers and the selected column for preview and execution."""
    location = '%s / Sheet「%s」' % (Path(filepath).name, sheet_name)
    header = layout.header_row
    start = layout.data_start_row
    if type(header) is not int or not 1 <= header <= min(len(rows), 1048576):
        raise InputError('%s 的表头行 %s 无效，请输入文件内的正整数行号。' % (location, header))
    start = header + 1 if start is None else start
    if (type(start) is not int or not header < start <= min(len(rows) + 1, 1048576)
            or (start == len(rows) + 1 and header != len(rows))):
        raise InputError('%s 的明细起始行 %s 无效，请选择表头第 %d 行之后的可读行。'
                         % (location, start, header))
    headers = tuple('' if _plain_cell_value(cell) is None else str(_plain_cell_value(cell)).strip()
                    for cell in rows[header - 1])
    if not any(headers):
        raise InputError('%s 第 %d 行没有字段，请重新选择表头行。' % (location, header))
    column = None
    if split_name is not None:
        matches = [index for index, name in enumerate(headers, 1)
                   if name and name == split_name.strip()]
        if len(matches) != 1:
            reason = '存在同名拆分列' if matches else '未找到拆分列'
            raise InputError('%s 第 %d 行%s「%s」，请在表头中选择一个唯一字段。'
                             % (location, header, reason, split_name))
        column = matches[0]
    first = next((number for number in range(start, len(rows) + 1)
                  if _has_data(rows[number - 1])), None)
    group = _group_value(rows[first - 1], column) if first and column else None
    if first and column and column <= len(rows[first - 1]):
        field = rows[first - 1][column - 1]
        if isinstance(field, FormulaCell) and field.cached_value is None:
            group = None
    return SplitSheetPreview(header, start, headers, column, first, group)


def split_tables(filepath, sheet_configs, rename_sheet=False, logger=None, *, row_layouts=None,
                 keep_split_column=False):
    filename = Path(filepath).name
    _emit(logger, '正在读取大表: %s' % filename)
    layouts = row_layouts or {}
    unused = layouts.keys() - sheet_configs.keys()
    if unused:
        raise InputError('%s 的行号配置包含未参与拆分的 Sheet：%s。请检查 --sheet 配置。'
                         % (filename, '、'.join(sorted(unused))))
    try:
        all_sheets = read_table(filepath)
    except Exception as exc:
        raise InputError('读取 %s 失败: %s' % (filename, exc))
    if not all_sheets:
        raise InputError('文件无数据: %s' % filename)

    plans = {}
    sheet_groups = {}
    group_values = {}
    result = SplitPlan()
    for sheet_name, split_name in sheet_configs.items():
        if sheet_name not in all_sheets:
            raise InputError('%s 中没有 Sheet「%s」，请更正参与 Sheet。' % (filename, sheet_name))
        rows = all_sheets[sheet_name]
        preview = inspect_split_sheet(filepath, sheet_name, rows,
                                      layouts.get(sheet_name, RowLayout()), split_name)
        plans[sheet_name] = preview
        sheet_groups[sheet_name] = {}
        exceptional = []
        for number in range(preview.data_start_row, len(rows) + 1):
            row = rows[number - 1]
            if not _has_data(row):
                continue
            value = _group_value(row, preview.split_column)
            if not value:
                column = preview.split_column - 1
                field = row[column] if column < len(row) else None
                if isinstance(field, FormulaCell) and field.cached_value is None:
                    raise InputError('%s / Sheet「%s」的拆分依据 %s 缺少公式缓存，无法分组。'
                                     '请在 Excel 重算并保存来源文件。'
                                     % (filename, sheet_name, field.origin))
                if not _has_data(row[:column]) and not _has_data(row[column + 1:]):
                    continue
                exceptional.append(number)
                _emit(logger, '  %s / Sheet「%s」第 %d 行：拆分依据为空，已列入异常记录'
                      % (filename, sheet_name, number))
                continue
            sheet_groups[sheet_name].setdefault(value, []).append(number)
            group_values[value] = None
        count = sum(map(len, sheet_groups[sheet_name].values()))
        result.normal_rows += count
        if exceptional:
            result.exception_sheets[sheet_name] = (preview, exceptional, rows)
        _emit(logger, '  Sheet「%s」: 表头第 %d 行，明细从第 %d 行，正常 %d 行，异常 %d 行' % (
            sheet_name, preview.header_row, preview.data_start_row, count, len(exceptional)))

    used_filenames = {EXCEPTION_STEM.casefold()} if result.exception_sheets else set()
    for value in group_values:
        base = sanitize_filename(value)
        safe_value = base
        counter = 2
        while safe_value.casefold() in used_filenames:
            suffix = '_%d' % counter
            safe_value = base[:31 - len(suffix)] + suffix
            counter += 1
        used_filenames.add(safe_value.casefold())
        group = SplitGroup(value)
        for sheet_name, preview in plans.items():
            records = sheet_groups[sheet_name].get(value, [])
            source_rows = all_sheets[sheet_name]
            group.sheet_plans[sheet_name] = (preview, records, source_rows)
            retained = list(range(1, preview.data_start_row)) + records
            removed_column = None if keep_split_column else preview.split_column
            # The flat row representation is used by CSV and the legacy adapter.
            group[sheet_name] = [
                [_split_output_value(cell, removed_column)
                 for index, cell in enumerate(source_rows[number - 1], 1)
                 if index != removed_column]
                for number in retained
            ]
        result[safe_value] = group
    _emit(logger, '拆分分组统计：正常 %d 行，异常 %d 行，%d 个非空分组'
          % (result.normal_rows, sum(len(rows) for _, rows, _ in result.exception_sheets.values()),
             len(result)))
    return result


def _formula_reference_parts(reference, current_sheet):
    sheet_name = current_sheet
    coordinate = reference
    explicit_sheet = False
    if '!' in reference:
        sheet_part, coordinate = reference.rsplit('!', 1)
        if '[' in sheet_part or ']' in sheet_part:
            return None
        sheet_name = _unquote_sheet_name(sheet_part)
        explicit_sheet = True
    endpoints = coordinate.split(':')
    if len(endpoints) > 2:
        return None
    parsed = [_A1_CELL_RE.match(endpoint) for endpoint in endpoints]
    if not all(parsed):
        return None
    return sheet_name, explicit_sheet, parsed


def _static_reference_sheet(reference, current_sheet):
    """Recognize direct worksheet addresses, including whole-column/row ranges."""
    name, separator, address = reference.rpartition('!')
    sheet = _unquote_sheet_name(name) if separator else current_sheet
    if not sheet or any(character in sheet for character in '[]:'):
        return None
    if ':' not in address and not _A1_CELL_RE.fullmatch(address):
        return None
    try:
        min_col, min_row, max_col, max_row = range_boundaries(address)
    except ValueError:
        return None
    if ((min_col is None and min_row is None)
            or (max_col is not None and not 1 <= min_col <= max_col <= 16384)
            or (max_row is not None and not 1 <= min_row <= max_row <= 1048576)):
        return None
    return sheet


def _is_range_token(token):
    return token.type == 'OPERAND' and token.subtype == 'RANGE'


def _cross_sheet_targets(formula, sheet_name):
    if not isinstance(formula, str) or '!' not in formula:
        return ()
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return ()
    targets = (_static_reference_sheet(token.value, sheet_name)
               for token in tokens if _is_range_token(token))
    return tuple(dict.fromkeys(name for name in targets
                               if name and name.casefold() != sheet_name.casefold()))


def index_split_dependencies(sheets):
    """Index source rows, columns and direct dependencies for the split dialog."""
    actual_names = {name.casefold(): name for name in sheets}
    result = {}
    for name, rows in sheets.items():
        references = []
        for number, row in enumerate(rows, 1):
            for column, cell in enumerate(row, 1):
                if not isinstance(cell, FormulaCell):
                    continue
                targets = _cross_sheet_targets(cell.formula, name)
                if targets:
                    references.append((number, column, tuple(
                        actual_names.get(target.casefold(), target) for target in targets)))
        if references:
            result[name] = references
    return result


def split_dependency_targets(rows, preview, indexed, *, keep_split_column=False):
    result = {}
    for row, column, targets in indexed:
        if column == preview.split_column and not keep_split_column:
            continue
        if row < preview.data_start_row or _group_value(rows[row - 1], preview.split_column):
            result.update(dict.fromkeys(targets))
    return tuple(result)


def _check_unsupported_package_features(source):
    """Stop before openpyxl can silently discard controls, shapes, OLE or VBA."""
    if source.suffix.lower() == '.xlsm':
        raise InputError('宏工作簿暂不支持拆分；为避免静默丢失 VBA，已停止处理')
    if source.suffix.lower() != '.xlsx':
        return
    try:
        with zipfile.ZipFile(source) as archive:
            names = archive.namelist()
            lowered = [name.lower() for name in names]
            unsupported_paths = (
                'xl/ctrlprops/', 'xl/controls/', 'xl/embeddings/',
                'xl/richdata/', 'xl/vbaproject.bin',
            )
            if any(any(name.startswith(prefix) for prefix in unsupported_paths)
                   for name in lowered):
                raise InputError('工作簿包含宏按钮、复选框、OLE 或富数据控件；当前版本无法可靠保留，已停止拆分')
            for name in names:
                lower_name = name.lower()
                if not lower_name.endswith(('.xml', '.rels', '.vml')):
                    continue
                data = archive.read(name)
                lower_data = data.lower()
                if (b'/control' in lower_data or b'/oleobject' in lower_data or
                        b'objecttype="button"' in lower_data or
                        b'objecttype="checkbox"' in lower_data or
                        b'<xdr:sp>' in lower_data or b'<xdr:grpsp>' in lower_data):
                    raise InputError('工作簿包含当前版本不能可靠保留的按钮、控件或形状；已停止拆分')
    except zipfile.BadZipFile as exc:
        raise InputError('Excel 文件结构无效: %s' % exc)


def validate_split_source(filepath):
    source = Path(filepath)
    if not source.is_file():
        raise InputError('输入文件不存在: %s' % source)
    _check_unsupported_package_features(source)


def _output_column(source_column, removed_column):
    return source_column - (removed_column is not None and source_column > removed_column)


def _translated_output_range(reference, removed_column, row_mapping):
    min_column, min_row, max_column, max_row = range_boundaries(reference)
    if min_column == max_column == removed_column:
        return None
    translated_min_column = _output_column(min_column, removed_column)
    translated_max_column = _output_column(max_column, removed_column)
    mapped_rows = [destination for source, destination in row_mapping.items()
                   if min_row <= source <= max_row]
    if not mapped_rows:
        return None
    return '%s%d:%s%d' % (
        get_column_letter(translated_min_column), min(mapped_rows),
        get_column_letter(translated_max_column), max(mapped_rows))


def _translate_preserved_formula(formula, sheet_name, destination_sheet_name,
                                  removed_column, row_mapping, retained=()):
    if not isinstance(formula, str):
        raise InputError('数组公式或数据表公式无法安全迁移')
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError as exc:
        raise InputError('无法安全解析公式: %s' % exc)
    pieces = []
    for token in tokens:
        value = token.value
        if (token.type == 'FUNC' and token.subtype == 'OPEN'
                and value[:-1].split('.')[-1].upper() in ('OFFSET', 'INDIRECT')):
            raise InputError('公式含动态引用「%s」' % value[:-1])
        if _is_range_token(token):
            target = _static_reference_sheet(value, sheet_name)
            if target and target.casefold() != sheet_name.casefold():
                if target.casefold() not in retained:
                    raise InputError('跨 Sheet 公式依赖「%s」，请将该 Sheet 原样保留'
                                     '（--retain-sheet），或明确选择按值拆分（--cross-sheet-values）'
                                     % target)
                pieces.append(value)
                continue
            parts = _formula_reference_parts(value, sheet_name)
            if parts is None:
                raise InputError('公式含无法安全调整的复杂引用「%s」' % value)
            referenced_sheet, explicit_sheet, parsed = parts
            if referenced_sheet.casefold() != sheet_name.casefold():
                raise InputError('公式含跨 Sheet 引用「%s」' % value)
            columns = [column_index_from_string(match.group(2)) for match in parsed]
            if removed_column is not None and min(columns) <= removed_column <= max(columns):
                raise InputError('公式引用了将被删除的拆分列')
            referenced_rows = [int(match.group(4)) for match in parsed]
            for row in range(min(referenced_rows), max(referenced_rows) + 1):
                if row not in row_mapping:
                    raise InputError('公式引用了其他分组或已删除行 %d' % row)
            translated = []
            for match, column_number, source_row in zip(parsed, columns, referenced_rows):
                column_absolute, _, row_absolute, _ = match.groups()
                column_number = _output_column(column_number, removed_column)
                translated.append('%s%s%s%d' % (
                    column_absolute, get_column_letter(column_number),
                    row_absolute, row_mapping[source_row]))
            value = ':'.join(translated)
            if explicit_sheet:
                escaped = destination_sheet_name.replace("'", "''")
                value = "'%s'!%s" % (escaped, value)
        pieces.append(value)
    return '=' + ''.join(pieces)


def _translate_rule_formula(formula, sheet_name, destination_sheet_name,
                            removed_column, row_mapping, rule_name, rule_range):
    """Move formula-bearing worksheet rules or reject unsafe dependencies."""
    if formula is None or not isinstance(formula, str) or not formula.strip():
        return formula
    stripped = formula.strip()
    if len(stripped) >= 2 and stripped[0] == stripped[-1] == '"':
        return formula
    has_equals = stripped.startswith('=')
    candidate = stripped if has_equals else '=' + stripped
    try:
        translated = _translate_preserved_formula(
            candidate, sheet_name, destination_sheet_name,
            removed_column, row_mapping)
        _check_relative_rule_references(candidate, rule_range, sheet_name, removed_column, row_mapping)
    except InputError as exc:
        raise InputError('%s无法安全迁移（%s）：%s。请调整引用或移除该规则。'
                         % (rule_name, rule_range, exc))
    return translated if has_equals else translated[1:]


def _check_relative_rule_references(formula, rule_range, sheet_name, removed_column, row_mapping):
    """A copied relative rule must mean the same thing at every retained cell."""
    references = []
    for token in Tokenizer(formula).items:
        if token.type == 'OPERAND' and token.subtype == 'RANGE':
            _, _, endpoints = _formula_reference_parts(token.value, sheet_name)
            references.extend(match.groups() for match in endpoints if not (match[1] and match[3]))
    if not references:
        return
    areas = MultiCellRange(str(rule_range)).ranges
    if len(areas) != 1:
        raise InputError('含相对引用的规则跨多个区域')
    area = next(iter(areas))
    if area.min_row not in row_mapping or area.min_col == removed_column:
        raise InputError('相对引用的区域起点会被删除')

    def mapped_col(column):
        return _output_column(column, removed_column)

    for col_absolute, letters, row_absolute, row_text in references:
        ref_col = column_index_from_string(letters)
        ref_row = int(row_text)
        if not row_absolute:
            for row, target in row_mapping.items():
                if area.min_row <= row <= area.max_row:
                    actual = row_mapping.get(ref_row + row - area.min_row)
                    expected = row_mapping[ref_row] + target - row_mapping[area.min_row]
                    if actual != expected:
                        raise InputError('相对行引用在筛选后会错位')
        if not col_absolute:
            for column in range(area.min_col, area.max_col + 1):
                if column == removed_column:
                    continue
                original = ref_col + column - area.min_col
                expected = mapped_col(ref_col) + mapped_col(column) - mapped_col(area.min_col)
                if original == removed_column or original > 16384 or mapped_col(original) != expected:
                    raise InputError('相对列引用在删列后会错位')


def _translate_multicell_range(value, removed_column, row_mapping):
    translated = []
    for cell_range in MultiCellRange(str(value)).ranges:
        new_range = _translated_output_range(str(cell_range), removed_column, row_mapping)
        if new_range:
            translated.append(new_range)
    return ' '.join(translated)


def _translate_chart_formula(formula, worksheet_name, destination_sheet_name,
                             removed_column, row_mapping):
    parts = _formula_reference_parts(formula, worksheet_name)
    if parts is None:
        raise InputError('图表含无法安全调整的数据引用「%s」' % formula)
    referenced_sheet, _, parsed = parts
    if referenced_sheet.casefold() != worksheet_name.casefold():
        raise InputError('图表含跨 Sheet 数据引用「%s」，已停止拆分' % formula)
    coordinate = ':'.join(match.group(0) for match in parsed)
    translated = _translated_output_range(coordinate, removed_column, row_mapping)
    if translated is None:
        return None
    escaped = destination_sheet_name.replace("'", "''")
    return "'%s'!%s" % (escaped, translated)


def _update_chart_references(worksheet, destination_sheet_name, removed_column, row_mapping):
    for chart in worksheet._charts:
        for series in chart.series:
            for attribute in ('val', 'cat', 'xVal', 'yVal', 'bubbleSize', 'tx'):
                parent = getattr(series, attribute, None)
                if parent is None:
                    continue
                for ref_attribute in ('numRef', 'strRef'):
                    reference = getattr(parent, ref_attribute, None)
                    if reference is None or not getattr(reference, 'f', None):
                        continue
                    translated = _translate_chart_formula(
                        reference.f, worksheet.title, destination_sheet_name,
                        removed_column, row_mapping)
                    if translated is None:
                        raise InputError('图表引用「%s」没有可保留的单元格' % reference.f)
                    reference.f = translated
                    for cache in ('numCache', 'strCache'):
                        if hasattr(reference, cache):
                            setattr(reference, cache, None)


def _preserve_dimensions(worksheet, removed_column, row_mapping,
                         source_column_dimensions, source_row_dimensions):
    if removed_column is not None:
        worksheet.column_dimensions.clear()
        for source_index, dimension in source_column_dimensions.items():
            if source_index == removed_column:
                continue
            destination_index = source_index - (1 if source_index > removed_column else 0)
            destination_letter = get_column_letter(destination_index)
            copied = copy(dimension)
            copied.index = destination_letter
            copied.min = destination_index
            copied.max = destination_index
            worksheet.column_dimensions[destination_letter] = copied
    worksheet.row_dimensions.clear()
    for source_row, destination_row in row_mapping.items():
        if source_row not in source_row_dimensions:
            continue
        copied = copy(source_row_dimensions[source_row])
        copied.index = destination_row
        worksheet.row_dimensions[destination_row] = copied


def _filter_worksheet(worksheet, preview, keep_rows, destination_sheet_name, *,
                      retained=(), cache_rows=None, keep_split_column=False):
    removed_column = None if keep_split_column else preview.split_column
    start = preview.data_start_row
    row_mapping = {row: row for row in range(1, start)}
    row_mapping.update((source, destination)
                       for destination, source in enumerate(keep_rows, start))
    if removed_column is not None:
        for row in range(1, start):
            cell = worksheet.cell(row, removed_column)
            if row != preview.header_row and cell.value not in (None, ''):
                raise InputError('前置区 %s 位于将删除的拆分列，请将前置内容移到保留列。'
                                 % cell.coordinate)

    formulas = []
    fixed_values = []
    for source_row, destination_row in row_mapping.items():
        for source_column in range(1, worksheet.max_column + 1):
            if source_column == removed_column:
                continue
            cell = worksheet.cell(row=source_row, column=source_column)
            if cell.data_type != 'f' or not cell.value:
                continue
            destination_column = _output_column(source_column, removed_column)
            if cache_rows is not None and _cross_sheet_targets(cell.value, worksheet.title):
                cache = cache_rows[source_row - 1][source_column - 1]
                if (not isinstance(cache, FormulaCell) or cache.formula != cell.value
                        or cache.cached_value is None):
                    raise InputError('单元格 %s 没有可用的来源公式缓存。请在 Excel 重算并保存后重试。'
                                     % cell.coordinate)
                fixed_values.append((destination_row, destination_column, cache))
                continue
            try:
                formula = _translate_preserved_formula(
                    cell.value, worksheet.title, destination_sheet_name, removed_column, row_mapping,
                    retained)
            except InputError as exc:
                raise InputError('单元格 %s 无法迁移：%s。请调整引用后重试。'
                                 % (cell.coordinate, exc))
            formulas.append((destination_row, destination_column, formula))

    table_state = {
        name: (worksheet.tables[name].ref,
               list(worksheet.tables[name].tableColumns))
        for name in worksheet.tables
    }
    source_column_dimensions = {
        column_index_from_string(letter): copy(dimension)
        for letter, dimension in worksheet.column_dimensions.items()
    }
    source_row_dimensions = {
        index: copy(dimension) for index, dimension in worksheet.row_dimensions.items()
    }
    source_merges = [str(cell_range) for cell_range in worksheet.merged_cells.ranges]
    freeze_panes = worksheet.freeze_panes
    conditional_rules = list(worksheet.conditional_formatting._cf_rules.items())
    data_validations = list(worksheet.data_validations.dataValidation)
    auto_filter_ref = worksheet.auto_filter.ref
    if auto_filter_ref:
        filter_range = CellRange(auto_filter_ref)
        for name, (source_ref, _) in table_state.items():
            if not filter_range.isdisjoint(CellRange(source_ref)):
                raise InputError('普通筛选 %s 与 Excel 表「%s」(%s) 重叠，请先移除普通筛选。'
                                 % (auto_filter_ref, name, source_ref))

    for row_number in range(worksheet.max_row, start - 1, -1):
        if row_number not in row_mapping:
            worksheet.delete_rows(row_number)
    if removed_column is not None:
        worksheet.delete_cols(removed_column)

    for destination_row, destination_column, formula in formulas:
        worksheet.cell(destination_row, destination_column).value = formula
    for destination_row, destination_column, cache in fixed_values:
        _write_cached_value(worksheet.cell(destination_row, destination_column), cache)

    _preserve_dimensions(
        worksheet, removed_column, row_mapping,
        source_column_dimensions, source_row_dimensions)

    worksheet.merged_cells.ranges = set()
    for source_range in source_merges:
        translated = _translated_output_range(source_range, removed_column, row_mapping)
        if translated:
            min_col, min_row, _, _ = range_boundaries(source_range)
            if min_row not in row_mapping or min_col == removed_column:
                raise InputError('合并区域 %s 的左上角会被删除，请先调整合并区域。'
                                 % source_range)
            first_cell, last_cell = translated.split(':')
            if first_cell != last_cell:
                worksheet.merge_cells(translated)

    for name, (source_ref, source_columns) in table_state.items():
        table = worksheet.tables[name]
        min_column, first_row, max_column, last_row = range_boundaries(source_ref)
        if (first_row != preview.header_row or start != first_row + 1
                or table.headerRowCount != 1 or table.totalsRowCount or table.totalsRowShown
                or any(column.calculatedColumnFormula for column in source_columns)
                or (table.autoFilter and (table.autoFilter.filterColumn or table.autoFilter.sortState))):
            raise InputError('Excel 表「%s」区域 %s 与行号配置冲突或含无法迁移的设置。'
                             '请对齐表头与明细行，或调整该表后重试。' % (name, source_ref))
        if not any(first_row < row <= last_row for row in keep_rows):
            del worksheet.tables[name]
            continue
        translated_ref = _translated_output_range(source_ref, removed_column, row_mapping)
        if translated_ref is None:
            del worksheet.tables[name]
            continue
        if removed_column is not None and min_column <= removed_column <= max_column:
            columns = list(source_columns)
            del columns[removed_column - min_column]
            for index, table_column in enumerate(columns, 1):
                table_column.id = index
            table.tableColumns = columns
        table.ref = translated_ref
        if table.autoFilter is not None:
            table.autoFilter.ref = translated_ref

    rebuilt_rules = OrderedDict()
    for conditional_formatting, rules in conditional_rules:
        translated = _translate_multicell_range(
            conditional_formatting.sqref, removed_column, row_mapping)
        if not translated:
            continue
        copied = deepcopy(conditional_formatting)
        copied.sqref = MultiCellRange(translated)
        copied_rules = []
        for rule in rules:
            copied_rule = deepcopy(rule)
            if copied_rule.formula:
                copied_rule.formula = [
                    _translate_rule_formula(
                        formula, worksheet.title, destination_sheet_name,
                        removed_column, row_mapping, '条件格式公式', conditional_formatting.sqref)
                    for formula in copied_rule.formula
                ]
            copied_rules.append(copied_rule)
        rebuilt_rules[copied] = copied_rules
    worksheet.conditional_formatting._cf_rules = rebuilt_rules

    kept_validations = []
    for validation in data_validations:
        translated = _translate_multicell_range(validation.sqref, removed_column, row_mapping)
        if translated:
            copied_validation = deepcopy(validation)
            copied_validation.sqref = MultiCellRange(translated)
            copied_validation.formula1 = _translate_rule_formula(
                validation.formula1, worksheet.title, destination_sheet_name,
                removed_column, row_mapping, '数据验证公式', validation.sqref)
            copied_validation.formula2 = _translate_rule_formula(
                validation.formula2, worksheet.title, destination_sheet_name,
                removed_column, row_mapping, '数据验证公式', validation.sqref)
            kept_validations.append(copied_validation)
    worksheet.data_validations.dataValidation = kept_validations

    if auto_filter_ref:
        if worksheet.auto_filter.filterColumn or worksheet.auto_filter.sortState:
            raise InputError('筛选范围 %s 含筛选或排序条件，请先清除条件。' % auto_filter_ref)
        worksheet.auto_filter.ref = _translated_output_range(
            auto_filter_ref, removed_column, row_mapping)
    if freeze_panes:
        freeze_coordinate = (freeze_panes.coordinate
                             if hasattr(freeze_panes, 'coordinate') else str(freeze_panes))
        freeze_row, source_freeze_column = coordinate_to_tuple(freeze_coordinate)
        freeze_column = _output_column(source_freeze_column, removed_column)
        destination_freeze_row = 1 + sum(row < freeze_row for row in row_mapping)
        worksheet.freeze_panes = '%s%d' % (
            get_column_letter(max(1, freeze_column)), destination_freeze_row)

    if keep_rows:
        _update_chart_references(worksheet, destination_sheet_name, removed_column, row_mapping)
    else:
        worksheet._charts = []
    return len(fixed_values)


def _check_retained_dependencies(workbook, retained_sheets):
    allowed = {name.casefold() for name in retained_sheets}
    worksheet_names = {sheet.title for sheet in workbook.worksheets}
    for name in retained_sheets:
        if name not in worksheet_names:
            raise InputError('找不到要原样保留的工作表「%s」，请检查名称。' % name)
        sheet = workbook[name]
        if (sheet._charts or sheet._images or sheet._pivots or sheet.defined_names
                or sheet.conditional_formatting or sheet.data_validations.dataValidation
                or any(column.calculatedColumnFormula or column.totalsRowFormula
                       for table in sheet.tables.values() for column in table.tableColumns)):
            raise InputError('依赖 Sheet「%s」含无法确认依赖关系的对象或规则。'
                             '请使用普通数据工作表，或对明细选择按值拆分且取消保留该表。' % name)
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type != 'f':
                    continue
                try:
                    tokens = Tokenizer(cell.value).items if isinstance(cell.value, str) else None
                except TokenizerError:
                    tokens = None
                location = '依赖 Sheet「%s」的 %s' % (name, cell.coordinate)
                if tokens is None:
                    raise InputError('%s 含无法确认的公式。请检查公式或取消原样保留。' % location)
                for token in tokens:
                    if (token.type == 'FUNC' and token.subtype == 'OPEN'
                            and token.value[:-1].split('.')[-1].upper() in
                            ('INDIRECT', 'OFFSET', 'SHEET', 'SHEETS')):
                        raise InputError('%s 含无法确认的动态引用。请检查公式或取消原样保留。'
                                         % location)
                    if _is_range_token(token):
                        target = _static_reference_sheet(token.value, name)
                        if not target:
                            raise InputError('%s 含不支持的引用「%s」。请检查公式或取消原样保留。'
                                             % (location, token.value))
                        if target.casefold() not in allowed:
                            raise InputError('%s 引用了「%s」。请也将该 Sheet 原样保留，'
                                             '或取消保留「%s」。' % (location, target, name))


def _write_preserved_xlsx(source, filepath, group, rename_sheet=False, logger=None, *,
                          retained_sheets=(), cross_sheet_values=False, keep_split_column=False):
    workbook = openpyxl.load_workbook(source, data_only=False)
    try:
        _check_retained_dependencies(workbook, retained_sheets)
        retained = {name.casefold() for name in retained_sheets}
        for worksheet in list(workbook.worksheets):
            if worksheet.title not in group.sheet_plans and worksheet.title not in retained_sheets:
                workbook.remove(worksheet)
        only_sheet = next(iter(group.sheet_plans)) if len(group.sheet_plans) == 1 else None
        for sheet_name, (preview, keep_rows, source_rows) in group.sheet_plans.items():
            worksheet = workbook[sheet_name]
            destination_sheet_name = (sanitize_filename(group.group_value)
                                      if rename_sheet and only_sheet == sheet_name
                                      else sheet_name)
            if destination_sheet_name.casefold() in retained:
                raise InputError('输出 Sheet 名「%s」与原样保留的依赖表重名，请关闭以分组值重命名。'
                                 % destination_sheet_name)
            try:
                converted = _filter_worksheet(
                    worksheet, preview, keep_rows, destination_sheet_name, retained=retained,
                    cache_rows=source_rows if cross_sheet_values else None,
                    keep_split_column=keep_split_column)
            except InputError as exc:
                raise InputError('%s / Sheet「%s」：%s' % (source.name, sheet_name, exc))
            if converted:
                _emit(logger, '  Sheet「%s」有 %d 个跨 Sheet 公式取来源上次保存的结果，'
                      '成为固定值且不会联动，可能是旧值。' % (sheet_name, converted))
            if destination_sheet_name != worksheet.title:
                worksheet.title = destination_sheet_name
        if workbook.calculation is None:
            workbook.calculation = CalcProperties()
        workbook.calculation.calcMode = 'auto'
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.save(filepath)
    finally:
        workbook.close()
    _emit(logger, '  已保留源单元格样式、日期格式、表格、图表与冻结窗格')


def _write_cached_value(cell, cache):
    cell.value = cache.cached_value
    if cache.cached_type in ('s', 'inlineStr', 'str'):
        cell.data_type = 's'
    elif cache.cached_type == 'e':
        cell.data_type = 'e'


def _write_exception_cell(cell, original, extracted, sheet_name, row_mapping,
                          request, retained, is_basis_cell, logger):
    if original.data_type != 'f':
        cell.value = original.value
        cell.data_type = original.data_type
        return
    location = '%s / Sheet「%s」%s' % (Path(request.source).name, sheet_name, original.coordinate)
    if request.cross_sheet_values and _cross_sheet_targets(original.value, sheet_name):
        if not isinstance(extracted, FormulaCell) or extracted.cached_value is None:
            raise InputError('%s 没有可用的来源公式缓存。请在 Excel 重算并保存后重试。' % location)
        _write_cached_value(cell, extracted)
        _emit(logger, '  %s：异常记录内已按值拆分，使用上次保存的结果，可能是旧值。' % location)
        return
    try:
        cell.value = _translate_preserved_formula(
            original.value, sheet_name, sheet_name, None, row_mapping, retained)
    except InputError as exc:
        formula = original.value if isinstance(original.value, str) else getattr(
            original.value, 'text', '[数据表公式]')
        if is_basis_cell:
            cell.comment = Comment('来源坐标 %s\n公式文本：%s\n%s' %
                                   (original.coordinate, formula, exc), 'Excel Combiner')
            _emit(logger, '  %s：空依据列保留为空，原公式文本写入批注。%s' % (location, exc))
        else:
            cell.value = formula
            cell.data_type = 's'
            _emit(logger, '  %s：异常记录内保留原公式文本，未执行。%s' % (location, exc))


def _write_exception_report(source, filepath, exception_sheets, request, logger):
    source_book = openpyxl.load_workbook(source) if source.suffix.lower() == '.xlsx' else None
    report = source_book if request.retained_sheets else openpyxl.Workbook()
    try:
        originals = {name: source_book[name] for name in exception_sheets} if source_book else {}
        if request.retained_sheets:
            _check_retained_dependencies(report, request.retained_sheets)
            for name in list(report.sheetnames):
                if name not in request.retained_sheets:
                    report.remove(report[name])
        else:
            report.remove(report.active)
        retained = {name.casefold() for name in request.retained_sheets}
        for sheet_name, (preview, records, rows) in exception_sheets.items():
            sheet = report.create_sheet(sheet_name)
            row_mapping = {number: number for number in range(1, preview.data_start_row)}
            row_mapping.update(zip(records, range(preview.data_start_row,
                                                  preview.data_start_row + len(records))))
            trace_column = max(len(rows[number - 1]) for number in row_mapping) + 1
            if trace_column > 16384:
                raise InputError('Sheet「%s」已用满 Excel 列，无法追加来源行号。' % sheet_name)
            trace_title = '来源行号'
            number = 2
            while trace_title in preview.headers:
                trace_title = '来源行号_%d' % number
                number += 1
            original_sheet = originals.get(sheet_name)
            for source_row, destination_row in row_mapping.items():
                for column, extracted in enumerate(rows[source_row - 1], 1):
                    cell = sheet.cell(destination_row, column)
                    if original_sheet is None:
                        if extracted not in ('', None):
                            cell.value = extracted
                            cell.data_type = 's'
                        continue
                    original = original_sheet.cell(source_row, column)
                    if original.value is None:
                        continue
                    cell.number_format = original.number_format
                    _write_exception_cell(
                        cell, original, extracted, sheet_name, row_mapping, request, retained,
                        source_row >= preview.data_start_row and column == preview.split_column,
                        logger)
                if source_row >= preview.data_start_row:
                    sheet.cell(destination_row, trace_column, source_row)
            sheet.cell(preview.header_row, trace_column, trace_title)
        if report.calculation is None:
            report.calculation = CalcProperties()
        report.calculation.calcMode = 'auto'
        report.calculation.fullCalcOnLoad = True
        report.calculation.forceFullCalc = True
        report.save(filepath)
    finally:
        report.close()
        if source_book is not None and source_book is not report:
            source_book.close()


def _validate_output_workbook(path):
    with zipfile.ZipFile(path) as package:
        if package.testzip() is not None:
            raise ProcessingError('输出文件 %s 的内部结构校验失败' % path.name)
    checked = openpyxl.load_workbook(path, read_only=True)
    checked.close()


def run_split(request: SplitRequest, logger=None) -> SplitRunResult:
    source = Path(request.source)
    output_dir = Path(request.output_dir)
    if not request.sheet_configs:
        raise InputError('至少需要一个 --sheet Sheet名=拆分列 配置')
    if output_dir.exists() or output_dir.is_symlink():
        raise InputError('输出目录已存在，请指定一个新目录: %s' % output_dir)
    overlap = request.sheet_configs.keys() & set(request.retained_sheets)
    if overlap:
        raise InputError('Sheet「%s」不能同时参与拆分并原样保留。请选择一种用途。'
                         % '、'.join(sorted(overlap)))
    if source.suffix.lower() != '.xlsx' and (request.retained_sheets or request.cross_sheet_values):
        raise InputError('依赖 Sheet 和跨 Sheet 按值选项只用于 .xlsx 工作簿。')
    try:
        validate_split_source(source)
        groups = split_tables(source, request.sheet_configs, request.rename_sheet,
                              logger, row_layouts=request.row_layouts,
                              keep_split_column=request.keep_split_column)
        if not groups and not groups.exception_sheets:
            raise InputError('%s 没有可输出的明细，请检查明细起点和拆分列。'
                             % source.name)
        output_dir.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(
                prefix=output_dir.name + '-', dir=str(output_dir.parent)) as temporary_name:
            temporary_dir = Path(temporary_name)
            names = []
            for safe_value, sheets in groups.items():
                filename = safe_value + '.xlsx'
                temporary_file = temporary_dir / filename
                if source.suffix.lower() == '.xlsx':
                    _write_preserved_xlsx(
                        source, temporary_file, sheets, request.rename_sheet, logger,
                        retained_sheets=request.retained_sheets,
                        cross_sheet_values=request.cross_sheet_values,
                        keep_split_column=request.keep_split_column)
                else:
                    output_sheets = sheets
                    if request.rename_sheet and len(request.sheet_configs) == 1:
                        only_sheet = next(iter(request.sheet_configs))
                        output_sheets = OrderedDict([(safe_value, sheets[only_sheet])])
                    write_xlsx(temporary_file, output_sheets, logger, literal_text=True)
                _validate_output_workbook(temporary_file)
                names.append(filename)
            exception_file = None
            if groups.exception_sheets:
                filename = EXCEPTION_STEM + '.xlsx'
                _write_exception_report(source, temporary_dir / filename, groups.exception_sheets,
                                        request, logger)
                _validate_output_workbook(temporary_dir / filename)
                exception_file = output_dir / filename
                names.append(filename)
            if output_dir.exists() or output_dir.is_symlink():
                raise InputError('输出目录已存在，请指定一个新目录: %s' % output_dir)
            temporary_dir.replace(output_dir)
        return SplitRunResult(
            [output_dir / filename for filename in names], groups.normal_rows,
            sum(len(rows) for _, rows, _ in groups.exception_sheets.values()), exception_file)
    except (InputError, ProcessingError):
        raise
    except Exception as exc:
        raise ProcessingError('拆分 %s 失败: %s。请检查输出目录权限及工作簿对象。'
                              % (source.name, exc))
