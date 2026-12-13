"""Supported command-line interface for repeatable merge and split tasks."""

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .errors import InputError, ProcessingError
from .merge_core import run_merge
from .models import MergeRequest, RowLayout, SplitRequest
from .split_core import run_split


def _mapping(value, option_name):
    if '=' not in value:
        raise argparse.ArgumentTypeError('%s 必须使用 左侧=右侧 格式' % option_name)
    left, right = value.split('=', 1)
    left = left.strip()
    right = right.strip()
    if not left or not right:
        raise argparse.ArgumentTypeError('%s 两侧都不能为空' % option_name)
    return left, right


def _sheet_mapping(value):
    return _mapping(value, '--sheet-map')


def _split_sheet(value):
    return _mapping(value, '--sheet')


def _unique_object(pairs):
    values = {}
    for name, value in pairs:
        if name in values:
            raise ValueError('重复设置「%s」' % name)
        values[name] = value
    return values


def _read_split_row_layout(path):
    if path is None:
        return {}
    try:
        raw = json.loads(path.read_text(encoding='utf-8-sig'), object_pairs_hook=_unique_object)
        if not isinstance(raw, dict):
            raise ValueError('应使用以 Sheet 名为键的 JSON 对象')
        layouts = {}
        for name, fields in raw.items():
            if not isinstance(fields, dict) or set(fields) - {'header_row', 'data_start_row'}:
                raise ValueError('Sheet「%s」只能设置 header_row 和 data_start_row' % name)
            layouts[name] = RowLayout(**fields)
        return layouts
    except (OSError, ValueError) as exc:
        raise InputError('无法读取行号配置 %s：%s。请检查 JSON 内容。' % (path, exc))


def build_parser():
    parser = argparse.ArgumentParser(
        prog='excel-combiner',
        description='Excel Combiner %s：无弹窗执行合并或拆分任务。' % __version__)
    parser.add_argument('--version', action='version', version='Excel Combiner %s' % __version__)
    commands = parser.add_subparsers(dest='command', required=True)

    merge = commands.add_parser('merge', help='按模板列名合并一个或多个文件')
    merge.add_argument('--template', required=True, type=Path, help='大表模板路径')
    merge.add_argument('--input', required=True, action='append', type=Path,
                       help='输入文件路径；多个文件可重复提供')
    merge.add_argument('--output', required=True, type=Path, help='输出文件路径')
    merge.add_argument('--sheet-map', action='append', type=_sheet_mapping, default=[],
                       metavar='来源Sheet=目标Sheet', help='显式 Sheet 映射；可重复提供')
    merge.add_argument('--add-source-column', action='store_true',
                       help='在模板的“表名”列写入来源文件名')

    split = commands.add_parser('split', help='按指定列将工作簿拆分成多个文件')
    split.add_argument('--source', required=True, type=Path, help='源文件路径')
    split.add_argument('--output-dir', required=True, type=Path, help='输出目录')
    split.add_argument('--sheet', required=True, action='append', type=_split_sheet,
                       metavar='Sheet=拆分列', help='参与拆分的 Sheet 和列；可重复提供')
    split.add_argument('--rename-sheet', action='store_true', help='把输出 Sheet 改为分组值')
    split.add_argument('--row-layout', type=Path, metavar='JSON路径',
                       help='按 Sheet 提供 header_row、data_start_row；缺省为第 1、2 行')
    split.add_argument('--retain-sheet', action='append', default=[], metavar='Sheet',
                       help='原样保留依赖 Sheet 到每个结果；可重复指定')
    split.add_argument('--cross-sheet-values', action='store_true',
                       help='明确授权跨 Sheet 公式取上次保存的结果成为固定值，可能是旧值')
    split.add_argument('--keep-split-column', action='store_true',
                       help='保留拆分依据列及其原列位置（默认删除）')
    return parser


def main(arguments=None):
    parser = build_parser()
    args = parser.parse_args(arguments)
    try:
        if args.command == 'merge':
            result = run_merge(MergeRequest(
                template=args.template,
                inputs=args.input,
                output=args.output,
                sheet_mapping=dict(args.sheet_map),
                add_source_column=args.add_source_column,
            ), logger=print)
            print('合并完成: %s' % result.output)
            return 0
        result = run_split(SplitRequest(
            source=args.source,
            output_dir=args.output_dir,
            sheet_configs=dict(args.sheet),
            rename_sheet=args.rename_sheet,
            row_layouts=_read_split_row_layout(args.row_layout),
            retained_sheets=tuple(args.retain_sheet),
            cross_sheet_values=args.cross_sheet_values,
            keep_split_column=args.keep_split_column,
        ), logger=print)
        print('拆分完成: %d 个文件，输出目录: %s' %
              (len(result.output_files), args.output_dir))
        print('正常明细: %d 行，异常明细: %d 行' % (result.normal_rows, result.exception_rows))
        if result.exception_file:
            print('异常记录: %s' % result.exception_file.name)
        return 0
    except InputError as exc:
        print('输入或配置错误: %s' % exc, file=sys.stderr)
        return 3
    except ProcessingError as exc:
        print('处理失败: %s' % exc, file=sys.stderr)
        return 4


if __name__ == '__main__':
    sys.exit(main())
