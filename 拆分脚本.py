#!/usr/bin/env python3
"""
大表拆分工具 v1.7.5 — 按指定列值将大表拆分为多个小表。
每个 Sheet 独立选择拆分依据列，输出文件名=列值，Sheet名=原始Sheet名。
使用 openpyxl 生成有效工作簿并调整拆分后的公式引用。独立运行，不依赖合并脚本。
"""

import os, sys, time, traceback, re
from pathlib import Path
from dataclasses import dataclass, replace
import tkinter as tk
from tkinter import messagebox, ttk
from collections import Counter, OrderedDict

APP_VERSION = '1.7.5'

try:
    import openpyxl
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import column_index_from_string, get_column_letter
except ImportError:
    openpyxl = None
    Tokenizer = None

@dataclass(frozen=True)
class FormulaCell:
    """Formula plus enough source context to relocate it during splitting."""

    formula: str
    origin: str
    sheet_name: str
    cached_value: object = None
    removed_column: int = None


# ══════════════════════════════════════════════════════════════════
#  文件读取
# ══════════════════════════════════════════════════════════════════

def read_csv(filepath):
    import csv
    with open(filepath, 'r', encoding='utf-8-sig') as f:
        reader = csv.reader(f)
        rows = [row for row in reader if row]
    if not rows:
        return {}
    return {'Sheet1': rows}


def read_xlsx(filepath):
    """读取工作簿，同时保留公式、原坐标和最后计算缓存值。"""
    if openpyxl is None:
        raise RuntimeError('拆分含公式的工作簿需要 openpyxl。请先安装：pip install openpyxl')

    formula_wb = openpyxl.load_workbook(filepath, data_only=False, read_only=True)
    value_wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    result = {}
    for ws in formula_wb.worksheets:
        value_ws = value_wb[ws.title]
        sheet_data = []
        for row_number, cells in enumerate(ws.iter_rows(), 1):
            row_values = []
            for column_number, cell in enumerate(cells, 1):
                value = cell.value
                if cell.data_type == 'f':
                    value = FormulaCell(
                        formula=value if str(value).startswith('=') else '=' + str(value),
                        origin=cell.coordinate,
                        sheet_name=ws.title,
                        cached_value=value_ws.cell(row=row_number, column=column_number).value,
                    )
                elif value is None:
                    value = ''
                row_values.append(value)
            if any(v != '' and v is not None for v in row_values):
                sheet_data.append(row_values)
        result[ws.title] = sheet_data
    formula_wb.close()
    value_wb.close()
    return result


def read_table(filepath):
    if filepath.lower().endswith('.csv'):
        return read_csv(filepath)
    return read_xlsx(filepath)


# ══════════════════════════════════════════════════════════════════
#  xlsx 写入
# ══════════════════════════════════════════════════════════════════

_A1_CELL_RE = re.compile(r'^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)$')


def _unquote_sheet_name(value):
    if value.startswith("'") and value.endswith("'"):
        return value[1:-1].replace("''", "'")
    return value


def _translate_formula_reference(reference, formula_cell, destination):
    """Translate a local A1 reference after filtering rows and deleting a column.

    Named ranges, structured references and references to another sheet are left
    unchanged. Relative row references follow the formula to its new output row;
    absolute rows remain fixed. Deleting the split column shifts references on
    its right and turns a direct reference to that column into ``#REF!``.
    """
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
        column_absolute, column_letters, row_absolute, row_text = match.groups()
        column_number = column_index_from_string(column_letters)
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
            column_absolute,
            get_column_letter(column_number),
            row_absolute,
            row_number,
        ))
    return prefix + ':'.join(translated)


def _translate_split_formula(formula_cell, destination):
    try:
        tokenizer = Tokenizer(formula_cell.formula)
        pieces = []
        for token in tokenizer.items:
            value = token.value
            if token.type == 'OPERAND' and token.subtype == 'RANGE':
                value = _translate_formula_reference(value, formula_cell, destination)
            pieces.append(value)
        return '=' + ''.join(pieces)
    except Exception as exc:
        log('  警告: 公式 %s 无法安全调整，将使用缓存值: %s' %
            (formula_cell.origin, exc))
        return None


def write_xlsx(filepath, sheets_data):
    """用 openpyxl 生成拆分结果，并按新行列位置调整公式引用。"""
    if openpyxl is None:
        raise RuntimeError('拆分含公式的工作簿需要 openpyxl。请先安装：pip install openpyxl')

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    translated_count = 0
    cached_count = 0
    for sheet_name, rows in sheets_data.items():
        ws = wb.create_sheet(title=sheet_name)
        for row_index, row in enumerate(rows, 1):
            for column_index, value in enumerate(row, 1):
                cell = ws.cell(row=row_index, column=column_index)
                if isinstance(value, FormulaCell):
                    formula = _translate_split_formula(value, cell.coordinate)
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
    wb.calculation.calcMode = 'auto'
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(filepath)
    wb.close()
    if translated_count:
        log('  已保护并调整 %d 个公式引用' % translated_count)
    if cached_count:
        log('  %d 个无法调整的公式已改用缓存计算值' % cached_count)


# ══════════════════════════════════════════════════════════════════
#  tkinter 工具
# ══════════════════════════════════════════════════════════════════

def _dialog_font():
    import platform
    if platform.system() == 'Windows':
        return ('Microsoft YaHei', 10)
    return ('Sans', 10)


def _show_dialog_root():
    try:
        _root.update()
        _root.lift()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════
#  日志
# ══════════════════════════════════════════════════════════════════

_log_lines = []

def log(msg):
    ts = time.strftime('%H:%M:%S')
    line = f'[{ts}] {msg}'
    _log_lines.append(line)
    if sys.stdout is None:
        return
    try:
        print(line, flush=True)
    except UnicodeEncodeError as exc:
        # Keep the original Unicode in the UTF-8 file log and escape only the console copy.
        printable = line.encode(exc.encoding, errors='backslashreplace').decode(exc.encoding)
        print(printable, flush=True)

def write_log(filepath):
    with open(filepath, 'w', encoding='utf-8') as f:
        f.write('\n'.join(_log_lines) + '\n')
    log(f'日志已保存: {filepath}')


# ══════════════════════════════════════════════════════════════════
#  文件名清理
# ══════════════════════════════════════════════════════════════════

def sanitize_filename(name):
    name = str(name).strip()
    for ch in '/\\:*?"<>|[]':
        name = name.replace(ch, '_')
    name = name.strip('. ')
    if len(name) > 31:
        name = name[:31]
    if not name:
        name = '_空值_'
    # Windows 设备名即使带扩展名也不能用作普通文件名。
    reserved = {'CON', 'PRN', 'AUX', 'NUL'}
    reserved.update('COM%d' % i for i in range(1, 10))
    reserved.update('LPT%d' % i for i in range(1, 10))
    if name.split('.')[0].upper() in reserved:
        name = '_' + name
    name = name[:31].rstrip('. ')
    return name


# ══════════════════════════════════════════════════════════════════
#  文件扫描
# ══════════════════════════════════════════════════════════════════

def _scan_work_dir(work_dir):
    files = []
    for f in os.listdir(work_dir):
        if f.startswith('~$'):
            continue
        low = f.lower()
        if low.endswith('.xlsx') or low.endswith('.csv'):
            files.append(f)
    return sorted(files)


# ══════════════════════════════════════════════════════════════════
#  UI 对话框
# ══════════════════════════════════════════════════════════════════

_root = None


def _select_file_dialog(files):
    """单选大表文件对话框"""
    global _root
    _show_dialog_root()
    result = {'value': None}

    dlg = tk.Toplevel(_root)
    dlg.withdraw()
    dlg.title('选择大表文件')
    dlg.resizable(False, True)
    dlg.transient(_root)
    try:
        dlg.attributes('-topmost', True)
    except Exception:
        pass

    tk.Label(dlg, text='选择大表文件', font=(_dialog_font()[0], 12, 'bold')
             ).pack(padx=20, pady=15)
    tk.Label(dlg, text='选择需要拆分的大表文件。\n默认第 1 行为表头，第 2 行起读取明细。',
             font=(_dialog_font()[0], 9), fg='#666'
             ).pack(padx=20, pady=0)

    list_frame = tk.Frame(dlg)
    list_frame.pack(padx=20, pady=10, fill=tk.BOTH, expand=True)
    listbox = tk.Listbox(list_frame, font=(_dialog_font()[0], 10),
                         selectmode=tk.SINGLE, height=min(12, len(files)),
                         exportselection=False)
    for f in files:
        listbox.insert(tk.END, f)
    if files:
        listbox.selection_set(0)
    listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll = tk.Scrollbar(list_frame, command=listbox.yview)
    listbox.configure(yscrollcommand=scroll.set)
    scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def _on_ok():
        sel = listbox.curselection()
        if sel:
            result['value'] = files[sel[0]]
            dlg.destroy()

    listbox.bind('<Double-Button-1>', lambda e: _on_ok())

    btn_frame = tk.Frame(dlg)
    btn_frame.pack(pady=10)
    tk.Button(btn_frame, text='下一步 →', width=14, command=_on_ok,
              bg='#2e86c1', fg='white', font=(_dialog_font()[0], 10, 'bold')
              ).pack()

    _show_centered(dlg)
    dlg.grab_set()
    try:
        dlg.focus_force()
    except Exception:
        pass
    dlg.wait_window()
    return result['value']


def _entry_row_number(text):
    try:
        return int(text)
    except ValueError:
        return text.strip() or '空白'


class _SplitSheetForm:
    def __init__(self, parent, filepath, sheet_name, rows, saved, on_toggle, can_retain=False):
        self.filepath = filepath
        self.sheet_name = sheet_name
        self.rows = rows
        self.frame = tk.LabelFrame(parent, text='Sheet「%s」' % sheet_name, padx=8, pady=5)
        self.frame.pack(fill=tk.X, pady=4)
        saved = saved or {}
        try:
            default = _split_core.inspect_split_sheet(filepath, sheet_name, rows)
        except InputError:
            default = None
        self.checked = tk.BooleanVar(
            value=saved.get('checked', default is not None and default.first_record_row is not None))
        self.retained = tk.BooleanVar(value=can_retain and saved.get('retained', False))
        if self.retained.get():
            self.checked.set(False)
        self.header = tk.StringVar(value=saved.get('header', '1'))
        self.start = tk.StringVar(value=saved.get('start', '2'))
        self.column = tk.StringVar(value=saved.get('column', ''))
        self.follows_header = saved.get('follows_header', True)
        self._adjusting_start = False
        self._lost_column = ''

        fields = tk.Frame(self.frame)
        fields.pack(fill=tk.X)

        def toggle_split():
            if self.checked.get():
                self.retained.set(False)
            on_toggle()

        def toggle_retained():
            if self.retained.get():
                self.checked.set(False)
            on_toggle()

        tk.Checkbutton(fields, text='参与拆分', variable=self.checked,
                       command=toggle_split).pack(side=tk.LEFT)
        if can_retain:
            tk.Checkbutton(fields, text='原样保留', variable=self.retained,
                           command=toggle_retained).pack(side=tk.LEFT)
        tk.Label(fields, text='表头行').pack(side=tk.LEFT, padx=4)
        self.header_entry = tk.Entry(fields, width=6, textvariable=self.header)
        self.header_entry.pack(side=tk.LEFT)
        tk.Label(fields, text='从第几行读取').pack(side=tk.LEFT, padx=4)
        self.start_entry = tk.Entry(fields, width=6, textvariable=self.start)
        self.start_entry.pack(side=tk.LEFT)
        self.follow_button = tk.Button(fields, text='跟随表头', command=self._follow_header)
        self.follow_button.pack(side=tk.LEFT, padx=4)

        selector = tk.Frame(self.frame)
        selector.pack(fill=tk.X, pady=4)
        tk.Label(selector, text='拆分依据列').pack(side=tk.LEFT, padx=4)
        self.dropdown = ttk.Combobox(selector, width=28, textvariable=self.column, state='readonly')
        self.dropdown.pack(side=tk.LEFT)
        self.preview = tk.Label(self.frame, anchor=tk.W, justify=tk.LEFT, wraplength=590)
        self.preview.pack(fill=tk.X)
        self.header.trace_add('write', self._header_changed)
        self.start.trace_add('write', self._start_changed)
        self.dropdown.bind('<<ComboboxSelected>>', self._column_changed)
        if default is not None and not saved:
            first = next((name for name in default.headers if name), '')
            if first and default.headers.count(first) == 1:
                self.column.set(first)
        self.refresh()

    def layout(self):
        return RowLayout(_entry_row_number(self.header.get()),
                         None if self.follows_header else _entry_row_number(self.start.get()))

    def save(self):
        return dict(checked=self.checked.get(), header=self.header.get(), start=self.start.get(),
                    column=self.column.get(), follows_header=self.follows_header,
                    retained=self.retained.get())

    def _header_changed(self, *_):
        if self.follows_header:
            self._follow_header()
        else:
            self.refresh()

    def _start_changed(self, *_):
        if not self._adjusting_start:
            self.follows_header = False
            self.refresh()

    def _follow_header(self):
        self.follows_header = True
        number = _entry_row_number(self.header.get())
        self._adjusting_start = True
        try:
            self.start.set(str(number + 1) if isinstance(number, int) else '')
        finally:
            self._adjusting_start = False
        self.refresh()

    def _column_changed(self, _event):
        self._lost_column = ''
        self.refresh()

    def refresh(self):
        enabled = self.checked.get()
        for widget in (self.header_entry, self.start_entry, self.follow_button):
            widget.configure(state=tk.NORMAL if enabled else tk.DISABLED)
        if self.retained.get():
            self.dropdown.configure(state=tk.DISABLED)
            self.preview.configure(text='整张工作表将原样带入每个结果，无需选择拆分列。', fg='#444')
            return
        try:
            preview = _split_core.inspect_split_sheet(
                self.filepath, self.sheet_name, self.rows, self.layout())
        except InputError as exc:
            self.dropdown.configure(values=(), state=tk.DISABLED)
            self.preview.configure(text=str(exc), fg='#a12525')
            return

        if self.column.get() and preview.headers.count(self.column.get()) != 1:
            self._lost_column = self.column.get()
            self.column.set('')
        counts = Counter(preview.headers)
        fields = [name for name, count in counts.items() if name and count == 1]
        self.dropdown.configure(values=fields, state='readonly' if enabled and fields else tk.DISABLED)
        names = [name for name in preview.headers if name]
        shown = '、'.join(names[:12])
        if len(names) > 12:
            shown += ' …（共 %d 列）' % len(names)
        position = '表头第 %d 行，结果从第 %d 行排明细（%s）' % (
            preview.header_row, preview.data_start_row, '跟随表头' if self.follows_header else '手动起点')
        if self.column.get():
            selected = self.selection()
            detail = ('首笔明细第 %d 行，分组值：%s' %
                      (selected.first_record_row,
                       '缺少公式缓存（请重算并保存）' if selected.first_group is None
                       else selected.first_group or '空白（写入异常记录）')
                      if selected.first_record_row else '此明细范围没有记录')
        elif self._lost_column:
            detail = '原拆分列「%s」已缺失或重名，请重选。' % self._lost_column
        else:
            detail = '请选择一个有唯一名称的拆分列。'
        self.preview.configure(text='识别字段：%s\n%s。%s' % (shown, position, detail),
                               fg='#444' if self.column.get() else '#a12525')

    def selection(self):
        if not self.column.get():
            preview = _split_core.inspect_split_sheet(
                self.filepath, self.sheet_name, self.rows, self.layout())
            raise InputError('%s / Sheet「%s」：请从表头第 %d 行选择一个唯一的拆分列。'
                             % (os.path.basename(self.filepath), self.sheet_name, preview.header_row))
        return _split_core.inspect_split_sheet(self.filepath, self.sheet_name, self.rows,
                                               self.layout(), self.column.get())


def _configure_split_dialog(filepath, output_dir, draft):
    """Collect a per-sheet row layout and split field before invoking the shared engine."""
    _show_dialog_root()
    try:
        _split_core.validate_split_source(filepath)
        sheets = _split_core.read_table(filepath)
    except Exception as exc:
        messagebox.showerror('读取失败', '无法读取 %s：\n%s' % (os.path.basename(filepath), exc))
        return None
    if not sheets:
        messagebox.showerror('读取失败', '文件没有任何可读的 Sheet。')
        return None

    dependencies = _split_core.index_split_dependencies(sheets)
    can_retain = {target for references in dependencies.values()
                  for _, _, targets in references for target in targets}
    result = {'value': None}
    dlg = tk.Toplevel(_root)
    dlg.withdraw()
    dlg.title('Sheet 拆分配置')
    dlg.transient(_root)
    dlg.minsize(540, 340)
    tk.Label(dlg, text='勾选参与拆分的 Sheet，再确认表头、明细起点和拆分列。',
             font=(_dialog_font()[0], 10)).pack(padx=14, pady=8)
    tk.Label(dlg, text='来源：%s' % os.path.basename(filepath)).pack(padx=14, anchor=tk.W)

    scroll_area = tk.Frame(dlg)
    scroll_area.pack(fill=tk.BOTH, expand=True, padx=14, pady=6)
    canvas = tk.Canvas(scroll_area, highlightthickness=0, width=620, height=355)
    canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scrollbar = ttk.Scrollbar(scroll_area, orient=tk.VERTICAL, command=canvas.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    canvas.configure(yscrollcommand=scrollbar.set)
    inner = tk.Frame(canvas)
    window = canvas.create_window((0, 0), window=inner, anchor=tk.NW)
    inner.bind('<Configure>', lambda _event: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<Configure>', lambda event: canvas.itemconfigure(window, width=event.width))

    rename = tk.BooleanVar(value=draft.get('rename', False))
    rename_check = tk.Checkbutton(
        dlg, variable=rename, text='以分组值重命名 Sheet（仅参与一个 Sheet 时可用）')
    rename_check.pack(padx=14, anchor=tk.W)
    keep_split_column = tk.BooleanVar(value=draft.get('keep_split_column', False))
    keep_check = tk.Checkbutton(
        dlg, variable=keep_split_column, text='保留拆分依据列')
    keep_check.pack(padx=14, anchor=tk.W)
    tk.Label(dlg, text='输出目录：%s' % output_dir, wraplength=610, justify=tk.LEFT
             ).pack(padx=14, anchor=tk.W)
    tk.Label(dlg, text='每组生成一份 .xlsx，文件名用分组值。例如「华东」生成华东.xlsx。'
                      '不允许的字符换成下划线，重名时加 _2、_3。',
             wraplength=610, justify=tk.LEFT).pack(padx=14, anchor=tk.W)
    forms = {}
    cross_values = tk.BooleanVar(value=draft.get('cross_values', False))
    formula_panel = tk.LabelFrame(dlg, text='跨 Sheet 公式')
    formula_text = tk.Label(formula_panel, anchor=tk.W, justify=tk.LEFT, wraplength=590)
    formula_text.pack(fill=tk.X, padx=7, pady=3)
    choices = tk.Frame(formula_panel)
    choices.pack(anchor=tk.W)

    def retained_names():
        return tuple(name for name, form in forms.items() if form.retained.get())

    def refresh_dependencies():
        retained = set(retained_names())
        lines = []
        missing = False
        for name, references in dependencies.items():
            form = forms[name]
            if name in retained:
                targets = tuple(dict.fromkeys(target for _, _, names in references
                                               for target in names))
            elif form.checked.get():
                try:
                    preview = form.selection()
                except InputError:
                    continue
                targets = _split_core.split_dependency_targets(
                    form.rows, preview, references, keep_split_column=keep_split_column.get())
            else:
                continue
            if not targets:
                continue
            lines.append('「%s」引用「%s」。' % (name, '」「'.join(targets)))
            absent = [target for target in targets if target not in retained]
            if absent and (not cross_values.get() or name in retained):
                missing = True
                available = [target for target in absent if target in forms]
                unavailable = [target for target in absent if target not in forms]
                if available:
                    lines.append('请勾选「%s」的「原样保留」。依赖表需保持原行列，不能同时拆分。'
                                 % '」「'.join(available))
                if unavailable:
                    lines.append('文件缺少「%s」，无法保留该引用。' % '」「'.join(unavailable))
        if lines:
            lines.append('按值拆分会使用来源上次保存的结果，成为固定值且不会联动，可能取到旧值。')
            if cross_values.get():
                lines.append('不需要带入的依赖 Sheet 可以取消勾选。')
            formula_text.configure(text='\n'.join(lines), fg='#a12525' if missing else '#444')
            if not formula_panel.winfo_manager():
                formula_panel.pack(fill=tk.X, padx=14, pady=4, before=buttons)
        else:
            formula_panel.pack_forget()
        return missing

    pending_refresh = None

    def schedule_dependency_refresh(*_):
        nonlocal pending_refresh
        if pending_refresh is not None:
            return

        def update():
            nonlocal pending_refresh
            pending_refresh = None
            refresh_dependencies()

        pending_refresh = dlg.after_idle(update)

    tk.Radiobutton(choices, text='保留公式', variable=cross_values, value=False,
                   command=refresh_dependencies).pack(side=tk.LEFT, padx=5)
    tk.Radiobutton(choices, text='按值拆分', variable=cross_values, value=True,
                   command=refresh_dependencies).pack(side=tk.LEFT, padx=5)

    def refresh_checked():
        for form in forms.values():
            form.refresh()
        single = sum(form.checked.get() for form in forms.values()) == 1
        if not single:
            rename.set(False)
        rename_check.configure(state=tk.NORMAL if single else tk.DISABLED)
        refresh_dependencies()

    for name, rows in sheets.items():
        form = _SplitSheetForm(inner, filepath, name, rows, draft.get('sheets', {}).get(name),
                               refresh_checked, can_retain=name in can_retain)
        forms[name] = form
        if dependencies:
            for field in (form.header, form.start, form.column):
                field.trace_add('write', schedule_dependency_refresh)

    def save_draft():
        draft.update(sheets={name: form.save() for name, form in forms.items()},
                     rename=rename.get(), cross_values=cross_values.get(),
                     keep_split_column=keep_split_column.get())

    def go_back():
        save_draft()
        result['value'] = '__BACK__'
        dlg.destroy()

    def start_split():
        configs = {}
        layouts = {}
        for name, form in forms.items():
            if not form.checked.get():
                continue
            try:
                selected = form.selection()
            except InputError as exc:
                messagebox.showwarning('请调整拆分配置', str(exc), parent=dlg)
                return
            configs[name] = selected.headers[selected.split_column - 1]
            layouts[name] = RowLayout(selected.header_row, selected.data_start_row)
        if not configs:
            messagebox.showwarning('请选择 Sheet', '请至少勾选一个 Sheet 进行拆分。', parent=dlg)
            return
        if refresh_dependencies():
            return
        save_draft()
        result['value'] = (configs, rename.get(), layouts, retained_names(), cross_values.get(),
                           keep_split_column.get())
        dlg.destroy()

    buttons = tk.Frame(dlg)
    buttons.pack(pady=8)
    tk.Button(buttons, text='← 上一步', command=go_back).pack(side=tk.LEFT, padx=5)
    tk.Button(buttons, text='取消', command=dlg.destroy).pack(side=tk.LEFT, padx=5)
    tk.Button(buttons, text='开始拆分', command=start_split).pack(side=tk.LEFT, padx=5)
    keep_check.configure(command=refresh_dependencies)
    refresh_checked()
    _show_centered(dlg)
    dlg.grab_set()
    dlg.wait_window()
    return result['value']


# ══════════════════════════════════════════════════════════════════
#  核心拆分逻辑
# ══════════════════════════════════════════════════════════════════

def _plain_cell_value(value):
    if isinstance(value, FormulaCell):
        return value.cached_value if value.cached_value is not None else ''
    return value


def _split_output_value(value, removed_column):
    if isinstance(value, FormulaCell):
        return replace(value, removed_column=removed_column)
    return value if value is not None else ''

def split_tables(filepath, sheet_configs, rename_sheet=False):
    """按 sheet_configs 拆分大表。

    参数:
      filepath: str
      sheet_configs: {sheet_name: split_col_name}
      rename_sheet: bool（v1.4 预留，改名在 main 写入阶段处理）

    返回:
      {safe_value: {original_sheet_name: [header_row, data_row1, ...]}}
    """
    filename = os.path.basename(filepath)
    log(f'正在读取大表: {filename}')

    try:
        all_sheets = read_table(filepath)
    except Exception as e:
        log(f'  ❌ 读取失败: {e}')
        return {}

    if not all_sheets:
        log(f'  ⚠ 文件无数据')
        return {}

    value_sheets = {}
    sheet_groups = {}
    total_rows = 0
    skipped_empty = 0

    for sheet_name, split_col in sheet_configs.items():
        data = all_sheets.get(sheet_name)
        if not data:
            log(f'  Sheet "{sheet_name}" 不存在于文件中，跳过')
            continue
        if not data[0]:
            log(f'  Sheet "{sheet_name}" 表头为空，跳过')
            continue

        header = [str(_plain_cell_value(h)) if _plain_cell_value(h) is not None else ''
                  for h in data[0]]
        try:
            split_idx = header.index(split_col)
        except ValueError:
            stripped_header = [h.strip() for h in header]
            try:
                split_idx = stripped_header.index(split_col.strip())
            except ValueError:
                log(f'  Sheet "{sheet_name}" 未找到拆分列 "{split_col}"，跳过')
                continue

        new_header = [str(h) if h is not None else '' for i, h in enumerate(header) if i != split_idx]
        sheet_groups[sheet_name] = {}
        sheet_skipped = 0

        for row in data[1:]:
            if not row or all(v == '' or v is None for v in row):
                continue
            val = _plain_cell_value(row[split_idx]) if split_idx < len(row) else ''
            val = str(val).strip() if val is not None else ''
            if not val:
                sheet_skipped += 1
                skipped_empty += 1
                if skipped_empty <= 5:
                    preview = [str(v)[:10] for v in row[:4]]
                    log(f'  Sheet "{sheet_name}" 拆分列值为空，跳过行: {preview}...')
                continue

            new_row = [_split_output_value(row[i], split_idx + 1)
                       if i < len(row) else ''
                       for i in range(len(row)) if i != split_idx]

            # 分组使用原始业务值，文件名清理不能改变分组身份。
            if val not in sheet_groups[sheet_name]:
                sheet_groups[sheet_name][val] = [new_header]
            sheet_groups[sheet_name][val].append(new_row)

            if val not in value_sheets:
                value_sheets[val] = set()
            value_sheets[val].add(sheet_name)

        rows_added = sum(len(grp) - 1 for grp in sheet_groups[sheet_name].values())
        if sheet_skipped > 0:
            log(f'  Sheet "{sheet_name}": {rows_added} 行, 跳过 {sheet_skipped} 空行')
        else:
            log(f'  Sheet "{sheet_name}": {rows_added} 行')
        total_rows += rows_added

    if skipped_empty > 0:
        log(f'共跳过 {skipped_empty} 行（拆分列值为空）')

    # 构建最终输出
    result = {}
    all_selected_sheets = list(sheet_configs)
    used_filenames = set()
    for val in value_sheets:
        base_name = sanitize_filename(val)
        safe_val = base_name
        counter = 2
        # 所有 Sheet 共用一次命名分配；兼顾 Windows 大小写不敏感路径。
        while safe_val.casefold() in used_filenames:
            suffix = '_%d' % counter
            safe_val = base_name[:31 - len(suffix)] + suffix
            counter += 1
        used_filenames.add(safe_val.casefold())
        log('  拆分值「%s」→ 文件「%s.xlsx」' % (val, safe_val))
        result[safe_val] = {}
        for sn in all_selected_sheets:
            if sn in sheet_groups and val in sheet_groups[sn]:
                result[safe_val][sn] = sheet_groups[sn][val]
            else:
                # 无匹配行 → 仅保留表头
                data = all_sheets.get(sn)
                if data and data[0]:
                    split_col = sheet_configs.get(sn, '')
                    header = [str(_plain_cell_value(h)) if _plain_cell_value(h) is not None else ''
                              for h in data[0]]
                    try:
                        si = header.index(split_col)
                    except ValueError:
                        si = None
                    new_header = [str(h) if h is not None else '' for i, h in enumerate(header) if i != si] if si is not None else header
                else:
                    new_header = []
                result[safe_val][sn] = [new_header]

    file_count = len(result)
    sheet_count = len(all_selected_sheets)
    log(f'拆分完成: 共 {total_rows} 行, 分为 {file_count} 个文件 × {sheet_count} Sheet')
    return result


# ══════════════════════════════════════════════════════════════════
#  v1.7 核心适配层
# ══════════════════════════════════════════════════════════════════
# GUI 只收集拆分配置和展示结果；实际读取、分组、公式移动与写出共享核心。
from excel_combiner import split_core as _split_core
from excel_combiner.split_window import show_centered as _show_centered
from excel_combiner.errors import InputError
from excel_combiner.models import RowLayout, SplitRequest


def split_tables(filepath, sheet_configs, rename_sheet=False):
    try:
        return _split_core.split_tables(
            filepath, sheet_configs, rename_sheet=rename_sheet, logger=log)
    except Exception as exc:
        log('  ❌ 拆分失败: %s' % exc)
        return {}


def write_xlsx(filepath, sheets_data):
    return _split_core.write_xlsx(filepath, sheets_data, logger=log)


# ══════════════════════════════════════════════════════════════════
#  主流程
# ══════════════════════════════════════════════════════════════════

def _available_split_directory(filepath):
    source = Path(filepath)
    base = source.with_name(source.stem + '_拆分结果')
    output = base
    counter = 2
    while output.exists() or output.is_symlink():
        output = base.with_name('%s_%d' % (base.name, counter))
        counter += 1
    return output


def main():
    global _root

    _root = tk.Tk()
    _root.title('Excel 大表拆分 V%s' % APP_VERSION)
    _root.withdraw()
    try:
        sw = _root.winfo_screenwidth()
        sh = _root.winfo_screenheight()
    except Exception:
        sw, sh = 200, 200
    _root.geometry('1x1+%d+%d' % (sw // 2, sh // 2))
    _root.deiconify()

    if getattr(sys, 'frozen', False):
        work_dir = os.path.dirname(sys.executable)
    else:
        work_dir = os.getcwd()
    log(f'程序版本: {APP_VERSION}')
    log(f'工作目录: {work_dir}')

    all_files = _scan_work_dir(work_dir)
    if not all_files:
        messagebox.showinfo('提示', '所在目录未找到 Excel/CSV 文件。')
        log('未找到可用文件，退出')
        _root.destroy()
        return
    log(f'扫描到 {len(all_files)} 个文件')

    drafts = {}
    while True:
        selected_file = _select_file_dialog(all_files)
        if selected_file is None:
            log('用户取消文件选择，程序退出')
            _root.destroy()
            return
        log(f'选择大表: {selected_file}')
        filepath = os.path.join(work_dir, selected_file)
        output_dir = _available_split_directory(filepath)
        dialog_result = _configure_split_dialog(
            filepath, output_dir, drafts.setdefault(filepath, {}))
        if dialog_result is None:
            log('用户取消拆分配置，程序退出')
            _root.destroy()
            return
        if dialog_result != '__BACK__':
            break
        log('用户返回上一步')

    (sheet_configs, rename_sheet, row_layouts, retained_sheets,
     cross_sheet_values, keep_split_column) = dialog_result
    log(f'拆分配置: {sheet_configs}, 重命名Sheet: {rename_sheet}')
    log(f'输出目录: {output_dir.name}/')
    log('保留拆分依据列：%s' % ('是' if keep_split_column else '否'))

    # 拆分与写出使用同一核心流程；先在临时目录完成，成功后再原子落盘。
    try:
        run_result = _split_core.run_split(SplitRequest(
            source=Path(filepath),
            output_dir=Path(output_dir),
            sheet_configs=dict(sheet_configs),
            rename_sheet=rename_sheet,
            row_layouts=row_layouts,
            retained_sheets=retained_sheets,
            cross_sheet_values=cross_sheet_values,
            keep_split_column=keep_split_column,
        ), logger=log)
    except Exception as exc:
        messagebox.showerror('拆分失败', str(exc))
        log('拆分失败: %s' % exc)
        write_log(os.path.join(work_dir, '拆分日志.txt'))
        _root.destroy()
        return

    success_count = len(run_result.output_files)
    for output_file in run_result.output_files:
        log('  ✅ %s' % output_file.name)

    log(f'共生成 {success_count} 个文件 → {output_dir}')
    write_log(os.path.join(work_dir, '拆分日志.txt'))

    info_lines = ['拆分完成！', '']
    info_lines.append(f'大表: {selected_file}')
    info_lines.append(f'参与 Sheet: {len(sheet_configs)} 个')
    for sn, col in sheet_configs.items():
        info_lines.append(f'  • {sn} → 按「{col}」拆分')
    info_lines.append(f'生成文件: {success_count} 个')
    info_lines.append(f'正常明细: {run_result.normal_rows} 行，异常明细: {run_result.exception_rows} 行')
    if run_result.exception_file:
        info_lines.append(f'异常记录: {run_result.exception_file.name}')
        if filepath.lower().endswith('.xlsx'):
            info_lines.append('异常页公式使用上次保存的结果，可能是旧值。原式和缺缓存说明见批注。')
    info_lines.append(f'输出目录: {os.path.basename(output_dir)}/')
    info_lines.append(f'日志文件: 拆分日志.txt')

    messagebox.showinfo('拆分完成', '\n'.join(info_lines))
    _root.destroy()


if __name__ == '__main__' and '--version' in sys.argv:
    print('Excel Combiner Split %s' % APP_VERSION)
    raise SystemExit(0)
if __name__ == '__main__' and ('--help' in sys.argv or '-h' in sys.argv):
    print('用法: 拆分脚本.py\n直接运行时打开图形界面。\n--version  显示版本号')
    raise SystemExit(0)
if __name__ == '__main__':
    try:
        main()
    except SystemExit:
        pass
    except Exception as e:
        err_msg = traceback.format_exc()
        try:
            with open('错误日志_拆分.txt', 'w', encoding='utf-8') as f:
                f.write(err_msg)
            print('\n' + '=' * 50, flush=True)
            print('程序出错，详情已写入 错误日志_拆分.txt', flush=True)
            print('=' * 50, flush=True)
            print(err_msg, flush=True)
        except Exception:
            print(err_msg, flush=True)
        try:
            messagebox.showerror('程序错误', f'程序运行出错：\n{str(e)}\n\n详情已写入 错误日志_拆分.txt')
        except Exception:
            pass
    if sys.stdin is not None and sys.stdin.isatty():
        try:
            input('\n按回车键退出...')
        except (EOFError, OSError, RuntimeError):
            pass
