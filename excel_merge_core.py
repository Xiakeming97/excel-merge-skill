#!/usr/bin/env python3
"""
Excel 合并核心模块 - 无 GUI 依赖

提供 Excel 文件合并的核心功能，支持：
- 批量导入 Excel 文件
- 列选择器
- 多条件过滤
- 公共数据智能补全
"""

import os
from pathlib import Path
from typing import Optional, Callable

import openpyxl


# 列名定义
COLUMN_NAMES = [
    '1-采购单号', '2-下单时间', '3-订单货期', '4-订单套数',
    '5-订单金额', '6-主合同剩余数量', '7-主合同剩余金额', '8-子采购单号',
    '9-子合同货款批次', '10-出货数量', '11-出货金额', '12-业务交接单号',
    '13-子主合同订单数量', '14-子主合同订单总金额', '15-子主合同剩余数量', '16-子主合同剩余金额'
]

SUPPORTED_EXTENSIONS = {'.xlsx', '.xlsm'}


def get_excel_files(path: str) -> list[str]:
    """
    获取路径下的所有 Excel 文件
    
    Args:
        path: 文件或文件夹路径
        
    Returns:
        Excel 文件路径列表
    """
    path_obj = Path(path)
    files = []
    
    if path_obj.is_file():
        if path_obj.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(str(path_obj.resolve()))
    elif path_obj.is_dir():
        for f in path_obj.rglob("*"):
            if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS:
                files.append(str(f.resolve()))
    
    return sorted(set(files), key=lambda x: x.lower())


def match_filter(value: str, mode: str, filter_values: list[str]) -> bool:
    """
    检查值是否匹配过滤条件
    
    Args:
        value: 单元格值
        mode: 过滤模式 (endswith/startswith/contains/equals)
        filter_values: 过滤值列表
        
    Returns:
        是否匹配
    """
    if not filter_values:
        return True
    
    for fv in filter_values:
        if mode == 'endswith' and value.endswith(fv):
            return True
        elif mode == 'startswith' and value.startswith(fv):
            return True
        elif mode == 'contains' and fv in value:
            return True
        elif mode == 'equals' and value == fv:
            return True
    return False


def merge_excel_files(
    input_files: list[str],
    output_file: str,
    selected_columns: list[int],
    skip_rows: int = 2,
    filter_col_idx: Optional[int] = None,
    filter_mode: str = 'endswith',
    filter_values: Optional[list[str]] = None,
    progress_callback: Optional[Callable[[str], None]] = None
) -> tuple[bool, str, int]:
    """
    合并多个 Excel 文件
    
    Args:
        input_files: 输入文件列表
        output_file: 输出文件路径
        selected_columns: 要保留的列索引列表 (0-based)
        skip_rows: 跳过的行数
        filter_col_idx: 过滤列索引 (None 表示不过滤)
        filter_mode: 过滤模式
        filter_values: 过滤值列表
        progress_callback: 进度回调函数
        
    Returns:
        (成功标志, 消息, 总行数)
    """
    def log(msg: str):
        if progress_callback:
            progress_callback(msg)
    
    try:
        filter_values = filter_values or []
        
        # ========== 第一遍：建立公共数据索引 ==========
        log("正在读取数据并建立索引...")
        public_data_cache: dict[str, dict[int, any]] = {}
        
        for file_path in input_files:
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                ws = wb.active
                start_row = skip_rows + 1
                
                for row in ws.iter_rows(min_row=start_row, values_only=True):
                    if not any(cell is not None for cell in row):
                        continue
                    
                    po_number = str(row[0]) if len(row) > 0 and row[0] is not None else ""
                    
                    if po_number and po_number not in public_data_cache:
                        has_public_data = any(row[i] is not None for i in range(min(7, len(row))))
                        if has_public_data:
                            public_data_cache[po_number] = {
                                i: row[i] for i in range(min(7, len(row))) if row[i] is not None
                            }
                
                wb.close()
            except Exception:
                pass
        
        # ========== 第二遍：过滤 + 合并 ==========
        log("开始合并数据...")
        
        merged_wb = openpyxl.Workbook()
        merged_ws = merged_wb.active
        merged_ws.title = "合并数据"
        
        # 标题行
        header = [COLUMN_NAMES[i] for i in selected_columns]
        merged_ws.append(header)
        
        total_rows = 0
        total_files = len(input_files)
        last_po_number = ""
        
        for i, file_path in enumerate(input_files, 1):
            filename = os.path.basename(file_path)
            log(f"[{i}/{total_files}] {filename}")
            
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                ws = wb.active
                start_row = skip_rows + 1
                
                for row in ws.iter_rows(min_row=start_row, values_only=True):
                    if not any(cell is not None for cell in row):
                        continue
                    
                    # 应用过滤条件
                    if filter_col_idx is not None and filter_col_idx < len(row):
                        cell_value = str(row[filter_col_idx]) if row[filter_col_idx] is not None else ''
                        if not match_filter(cell_value, filter_mode, filter_values):
                            continue
                    
                    # 推断采购单号
                    row_po_number = str(row[0]) if len(row) > 0 and row[0] is not None else ""
                    
                    if not row_po_number and len(row) > 7 and row[7] is not None:
                        sub_po = str(row[7])
                        po_prefix = sub_po[:11]
                        if po_prefix in public_data_cache:
                            row_po_number = po_prefix
                    
                    # 只保留选中的列
                    filtered_row = []
                    for col_idx in selected_columns:
                        if col_idx < len(row):
                            cell_value = row[col_idx]
                            filtered_row.append('' if cell_value is None else cell_value)
                        else:
                            filtered_row.append('')
                    
                    # 公共数据去重逻辑
                    should_show_public = (row_po_number == "" or row_po_number != last_po_number)
                    
                    if should_show_public:
                        if row_po_number and row_po_number in public_data_cache:
                            for idx, col_idx in enumerate(selected_columns):
                                if col_idx < 7 and not filtered_row[idx]:
                                    if col_idx in public_data_cache[row_po_number]:
                                        filtered_row[idx] = public_data_cache[row_po_number][col_idx]
                            last_po_number = row_po_number
                    else:
                        for idx, col_idx in enumerate(selected_columns):
                            if col_idx < 7:
                                filtered_row[idx] = ''
                    
                    merged_ws.append(filtered_row)
                    total_rows += 1
                
                wb.close()
                
            except Exception as e:
                log(f"  警告: {filename} 读取失败 - {e}")
        
        # ========== 保存 ==========
        log("保存文件...")
        merged_wb.save(output_file)
        merged_wb.close()
        
        return True, f"合并完成！共 {total_rows} 行数据", total_rows
        
    except Exception as e:
        return False, f"合并失败: {str(e)}", 0


def get_column_index(name: str) -> Optional[int]:
    """
    根据列名获取列索引
    
    Args:
        name: 列名（支持数字、名称、简写）
        
    Returns:
        列索引 (0-based) 或 None
    """
    # 尝试数字
    if name.isdigit():
        idx = int(name) - 1
        if 0 <= idx < len(COLUMN_NAMES):
            return idx
    
    # 尝试完整名称
    for i, col_name in enumerate(COLUMN_NAMES):
        if name == col_name or name == col_name.split('-', 1)[-1]:
            return i
    
    return None