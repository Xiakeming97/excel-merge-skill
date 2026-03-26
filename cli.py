#!/usr/bin/env python3
"""
Excel 合并工具 - 命令行接口

用法:
    python cli.py <输入路径> [选项]

示例:
    # 合并文件夹中所有 Excel
    python cli.py /path/to/folder -o merged.xlsx
    
    # 只保留指定列
    python cli.py /path/to/folder -c "采购单号,下单时间,订单金额" -o merged.xlsx
    
    # 按子采购单号过滤（以 0203 或 0205 结尾）
    python cli.py /path/to/folder -f 8:endswith:0203,0205 -o merged.xlsx
"""

import argparse
import os
import sys
from pathlib import Path

from excel_merge_core import (
    get_excel_files,
    get_column_index,
    merge_excel_files,
    COLUMN_NAMES
)


def parse_columns(columns_str: str) -> list[int]:
    """解析列选择字符串"""
    if not columns_str:
        return list(range(len(COLUMN_NAMES)))  # 默认全选
    
    columns = []
    for part in columns_str.split(','):
        part = part.strip()
        idx = get_column_index(part)
        if idx is not None:
            columns.append(idx)
        else:
            print(f"警告: 未识别的列名 '{part}'，已忽略")
    
    return sorted(set(columns))


def parse_filter(filter_str: str) -> tuple[int | None, str, list[str]]:
    """解析过滤条件字符串"""
    if not filter_str:
        return None, 'endswith', []
    
    parts = filter_str.split(':')
    if len(parts) < 2:
        print(f"错误: 过滤条件格式不正确 '{filter_str}'")
        print("正确格式: 列索引:过滤方式:值1,值2,...")
        sys.exit(1)
    
    col_idx = int(parts[0]) - 1 if parts[0].isdigit() else get_column_index(parts[0])
    mode = parts[1] if len(parts) > 1 else 'endswith'
    values = parts[2].split(',') if len(parts) > 2 else []
    
    return col_idx, mode, values


def main():
    parser = argparse.ArgumentParser(
        description='Excel 文件合并工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"""
列名对照表:
  {'  '.join(f'{i+1}.{n.split("-")[1]}' for i, n in enumerate(COLUMN_NAMES[:8]))}
  {'  '.join(f'{i+1}.{n.split("-")[1]}' for i, n in enumerate(COLUMN_NAMES[8:], 9))}

过滤方式:
  endswith   以...结尾
  startswith 以...开头
  contains   包含
  equals     等于

示例:
  {Path(sys.argv[0]).name} ./data -o merged.xlsx
  {Path(sys.argv[0]).name} ./data -c "1,2,5" -o merged.xlsx
  {Path(sys.argv[0]).name} ./data -f "8:endswith:0203,0205" -o merged.xlsx
"""
    )
    
    parser.add_argument('input', help='输入文件或文件夹路径')
    parser.add_argument('-o', '--output', default='merged.xlsx', help='输出文件路径 (默认: merged.xlsx)')
    parser.add_argument('-c', '--columns', help='要保留的列 (逗号分隔，默认全部)')
    parser.add_argument('-s', '--skip-rows', type=int, default=2, help='跳过的行数 (默认: 2)')
    parser.add_argument('-f', '--filter', help='过滤条件，格式: 列:方式:值1,值2')
    parser.add_argument('--list-columns', action='store_true', help='列出所有列名')
    
    args = parser.parse_args()
    
    # 列出列名
    if args.list_columns:
        print("可用列名:")
        for i, name in enumerate(COLUMN_NAMES, 1):
            print(f"  {i}. {name}")
        return
    
    # 获取输入文件
    input_path = os.path.expanduser(args.input)
    if not os.path.exists(input_path):
        print(f"错误: 路径不存在 '{input_path}'")
        sys.exit(1)
    
    files = get_excel_files(input_path)
    if not files:
        print(f"错误: 未找到 Excel 文件 '{input_path}'")
        sys.exit(1)
    
    print(f"找到 {len(files)} 个 Excel 文件")
    
    # 解析参数
    selected_columns = parse_columns(args.columns)
    filter_col_idx, filter_mode, filter_values = parse_filter(args.filter)
    
    if not selected_columns:
        print("错误: 未选择任何列")
        sys.exit(1)
    
    print(f"保留列: {[COLUMN_NAMES[i] for i in selected_columns]}")
    
    if filter_col_idx is not None:
        print(f"过滤条件: {COLUMN_NAMES[filter_col_idx]} {filter_mode} {filter_values}")
    
    # 执行合并
    output_path = os.path.expanduser(args.output)
    
    def progress(msg):
        print(f"  {msg}")
    
    success, message, row_count = merge_excel_files(
        input_files=files,
        output_file=output_path,
        selected_columns=selected_columns,
        skip_rows=args.skip_rows,
        filter_col_idx=filter_col_idx,
        filter_mode=filter_mode,
        filter_values=filter_values,
        progress_callback=progress
    )
    
    if success:
        print(f"\n✅ {message}")
        print(f"   输出: {output_path}")
    else:
        print(f"\n❌ {message}")
        sys.exit(1)


if __name__ == '__main__':
    main()