# -*- coding: utf-8 -*-
"""
汇总目录及子目录下所有 xlsx/xls 中的「序号」「姓名」列到单个 Excel。
"""
import re
from pathlib import Path
from datetime import datetime
from typing import List, Tuple, Optional

import xlrd
import openpyxl
from openpyxl import Workbook

COL_序号 = "序号"
COL_姓名 = "姓名"
COL_来源文件 = "来源文件"

# 本程序生成的汇总表文件名模式，扫描时排除以免重复统计
OUTPUT_FILENAME_PATTERN = re.compile(r"^汇总表_\d{8}_\d{6}\.xlsx$", re.IGNORECASE)


def _header_row_to_indices(header_row: list) -> Tuple[Optional[int], Optional[int]]:
    """从一行表头中从左到右找第一个「序号」、第一个「姓名」列下标。"""
    idx_序号, idx_姓名 = None, None
    for i, cell in enumerate(header_row):
        if cell is None:
            continue
        s = str(cell).strip()
        if idx_序号 is None and s == COL_序号:
            idx_序号 = i
        if idx_姓名 is None and s == COL_姓名:
            idx_姓名 = i
        if idx_序号 is not None and idx_姓名 is not None:
            break
    return idx_序号, idx_姓名


def _find_header_indices_xlrd(sheet: xlrd.sheet.Sheet) -> Tuple[Optional[int], Optional[int], int]:
    """找表头行：先试第 0 行，若无「序号」「姓名」再试第 1 行。返回 (idx_序号, idx_姓名, 数据起始行)。"""
    for header_row_idx in range(min(2, sheet.nrows)):
        try:
            header = sheet.row_values(header_row_idx)
        except Exception:
            continue
        idx_序号, idx_姓名 = _header_row_to_indices(header)
        if idx_序号 is not None and idx_姓名 is not None:
            return idx_序号, idx_姓名, header_row_idx + 1
    return None, None, 0


def _find_header_indices_openpyxl(ws) -> Tuple[Optional[int], Optional[int], int]:
    """找表头行：先试第 1 行，若无再试第 2 行。返回 (idx_序号, idx_姓名, 数据起始行 1-based)。"""
    for header_row in (1, 2):
        row_iter = ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True)
        header = next(row_iter, None)
        if not header:
            continue
        idx_序号, idx_姓名 = _header_row_to_indices(list(header))
        if idx_序号 is not None and idx_姓名 is not None:
            return idx_序号, idx_姓名, header_row + 1
    return None, None, 0


def _read_xls(path: Path, target_dir: Path, include_source: bool) -> Tuple[List[Tuple], bool]:
    """
    读取一个 .xls 文件的第一个 sheet 的序号、姓名列。
    返回 (rows, found_columns)：rows 为 (序号值, 姓名值) 或 (序号值, 姓名值, 来源) 的列表；found 表示是否找到两列。
    """
    try:
        wb = xlrd.open_workbook(str(path))
    except Exception:
        return [], False
    if wb.nsheets == 0:
        return [], False
    sheet = wb.sheet_by_index(0)
    idx_序号, idx_姓名, data_start = _find_header_indices_xlrd(sheet)
    if idx_序号 is None or idx_姓名 is None:
        return [], False
    try:
        rel = path.relative_to(target_dir)
    except ValueError:
        rel = path.name
    source_label = str(rel)
    rows = []
    for r in range(data_start, sheet.nrows):
        try:
            row_vals = sheet.row_values(r)
            v_序号 = row_vals[idx_序号] if idx_序号 < len(row_vals) else ""
            v_姓名 = row_vals[idx_姓名] if idx_姓名 < len(row_vals) else ""
            if include_source:
                rows.append((v_序号, v_姓名, source_label))
            else:
                rows.append((v_序号, v_姓名))
        except Exception:
            continue
    return rows, True


def _read_xlsx(path: Path, target_dir: Path, include_source: bool) -> Tuple[List[Tuple], bool]:
    """
    读取一个 .xlsx 文件的第一个 sheet 的序号、姓名列。
    返回 (rows, found_columns)。
    """
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return [], False
    try:
        ws = wb.worksheets[0]
    except Exception:
        wb.close()
        return [], False
    idx_序号, idx_姓名, data_start_row = _find_header_indices_openpyxl(ws)
    if idx_序号 is None or idx_姓名 is None:
        wb.close()
        return [], False
    try:
        rel = path.relative_to(target_dir)
    except ValueError:
        rel = path.name
    source_label = str(rel)
    rows = []
    for row in ws.iter_rows(min_row=data_start_row, values_only=True):
        try:
            row_list = list(row) if row else []
            v_序号 = row_list[idx_序号] if idx_序号 < len(row_list) else ""
            v_姓名 = row_list[idx_姓名] if idx_姓名 < len(row_list) else ""
            if include_source:
                rows.append((v_序号, v_姓名, source_label))
            else:
                rows.append((v_序号, v_姓名))
        except Exception:
            continue
    wb.close()
    return rows, True


def run_merge(
    target_dir: str | Path,
    include_source_file: bool = False,
) -> Tuple[Path, List[Path]]:
    """
    递归扫描 target_dir 下所有 .xlsx、.xls，提取「序号」「姓名」列汇总到同一目录下的
    汇总表_YYYYMMDD_HHMMSS.xlsx。

    :param target_dir: 所选目录
    :param include_source_file: 是否在汇总表中增加「来源文件」列
    :return: (输出文件路径, 未找到序号/姓名列的文件列表)
    """
    target_dir = Path(target_dir).resolve()
    if not target_dir.is_dir():
        raise FileNotFoundError(f"目录不存在: {target_dir}")

    all_xlsx = list(target_dir.rglob("*.xlsx"))
    all_xls = list(target_dir.rglob("*.xls"))
    # 排除临时文件（~ 开头）以及本程序生成的汇总表（汇总表_YYYYMMDD_HHMMSS.xlsx）
    files = [
        p for p in all_xlsx + all_xls
        if not p.name.startswith("~")
        and not (p.suffix.lower() == ".xlsx" and OUTPUT_FILENAME_PATTERN.match(p.name))
    ]
    # 排序使结果稳定
    files.sort(key=lambda p: (str(p).lower(),))

    results = []
    missing_columns_files: List[Path] = []

    for path in files:
        suffix = path.suffix.lower()
        if suffix == ".xls":
            rows, found = _read_xls(path, target_dir, include_source_file)
        else:
            rows, found = _read_xlsx(path, target_dir, include_source_file)
        if not found:
            missing_columns_files.append(path)
            continue
        results.extend(rows)

    # 输出文件名：汇总表_YYYYMMDD_HHMMSS.xlsx
    now = datetime.now()
    out_name = f"汇总表_{now:%Y%m%d}_{now:%H%M%S}.xlsx"
    out_path = target_dir / out_name

    wb = Workbook()
    ws = wb.active
    if ws is None:
        ws = wb.create_sheet("Sheet")
    if include_source_file:
        ws.append([COL_序号, COL_姓名, COL_来源文件])
    else:
        ws.append([COL_序号, COL_姓名])
    for row in results:
        ws.append(list(row))
    wb.save(out_path)

    return out_path, missing_columns_files
