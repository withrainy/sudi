# -*- coding: utf-8 -*-
"""GN-93 结果工作簿：原始表1~表14 → 十张结果 sheet。

结果口径（需求文档「结果文件」表）：
  总部M月       <- 表1、表3、表4 汇总（只保留总计部分，占比隐藏，重量列隐藏）
  总部1-M月     <- 表2、表5、表6 汇总
  商企一级行业M月 / 电商一级行业M月 / 商企一级行业1-M月 / 电商一级行业1-M月
  商企二级行业M月 / 商企二级行业1-M月 / 电商二级行业M月 / 电商二级行业1-M月

后 8 张 sheet 直接沿用原始表内容（保留原样式/合并单元格/公式），
仅按要求隐藏占比列与重量(kg)列。总部汇总 sheet 由当月/累计原始表拼接：
上方为一级行业汇总（合计行用公式），下方分别为商企、电商二级行业明细。
"""
from __future__ import annotations

import os
import re
import tempfile
from copy import copy

from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_93._const import (
    HEADQUARTER_SHEET_SOURCES,
    RATIO_HEADER_TEXT,
    WEIGHT_HEADER_TEXT,
)
from sudi_rpa.scenarios.gn_93._disk import (
    copy_sheet_specs,
    result_path,
    result_sheet_names,
    table_path,
)

_SUMMARY_HEADER_LAST_ROW = 7
_SUMMARY_ID_COLS = 4  # 序号/区划编码/区划名称/一级行业；其后插入一列空二级行业
_COPY_SHEET_ORDER = (
    "table7",
    "table8",
    "table9",
    "table10",
    "table11",
    "table12",
    "table13",
    "table14",
)
_SHORT_HEADER_MAP = {
    "客户数（个）": "客户数",
    "业务量(万件)": "业务量",
    "收入（万元）": "收入",
}


def _copy_cell(src, dst) -> None:
    dst.value = src.value
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.protection = copy(src.protection)
        dst.number_format = src.number_format


def _copy_row_height(src_ws, src_row: int, dst_ws, dst_row: int) -> None:
    height = src_ws.row_dimensions[src_row].height
    if height is not None:
        dst_ws.row_dimensions[dst_row].height = height


def _copy_column_widths(src_ws, dst_ws, max_col: int) -> None:
    for key, dim in src_ws.column_dimensions.items():
        width = dim.width
        if width is None:
            continue
        try:
            start = dim.min or column_index_from_string(key)
        except ValueError:
            continue
        end = dim.max or start
        for col in range(start, min(end, max_col) + 1):
            dst_ws.column_dimensions[get_column_letter(col)].width = width


def _merge(dst_ws, min_row: int, min_col: int, max_row: int, max_col: int) -> None:
    if min_row == max_row and min_col == max_col:
        return
    coord = "%s%d:%s%d" % (
        get_column_letter(min_col),
        min_row,
        get_column_letter(max_col),
        max_row,
    )
    existing = {str(rng) for rng in dst_ws.merged_cells.ranges}
    if coord in existing:
        return
    # Avoid overlapping an existing range (should not happen for our blocks).
    for rng in dst_ws.merged_cells.ranges:
        if not (
            rng.max_row < min_row
            or rng.min_row > max_row
            or rng.max_col < min_col
            or rng.min_col > max_col
        ):
            return
    dst_ws.merge_cells(coord)


def _copy_block(
    src_ws,
    dst_ws,
    src_min_row: int,
    src_max_row: int,
    dst_start_row: int,
    max_col: int,
) -> int:
    """复制连续行块（同列号），返回落盘后的最后一行号。"""
    if src_max_row < src_min_row:
        return dst_start_row - 1
    for src_row in range(src_min_row, src_max_row + 1):
        dst_row = dst_start_row + (src_row - src_min_row)
        for col in range(1, max_col + 1):
            _copy_cell(
                src_ws.cell(src_row, col), dst_ws.cell(dst_row, col)
            )
        _copy_row_height(src_ws, src_row, dst_ws, dst_row)
    row_offset = dst_start_row - src_min_row
    for rng in src_ws.merged_cells.ranges:
        if (
            rng.min_row < src_min_row
            or rng.max_row > src_max_row
            or rng.min_col > max_col
            or rng.max_col > max_col
        ):
            continue
        _merge(
            dst_ws,
            rng.min_row + row_offset,
            rng.min_col,
            rng.max_row + row_offset,
            rng.max_col,
        )
    return dst_start_row + (src_max_row - src_min_row)


def _copy_sheet_full(src_ws, dst_ws) -> None:
    max_row = int(src_ws.max_row or 0)
    max_col = int(src_ws.max_column or 0)
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            _copy_cell(
                src_ws.cell(row, col), dst_ws.cell(row, col)
            )
        _copy_row_height(src_ws, row, dst_ws, row)
    for rng in src_ws.merged_cells.ranges:
        _merge(
            dst_ws,
            rng.min_row,
            rng.min_col,
            rng.max_row,
            rng.max_col,
        )
    _copy_column_widths(src_ws, dst_ws, max_col)
    dst_ws.freeze_panes = src_ws.freeze_panes
    dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines


def _trim_title_text(value) -> str:
    text = str(value or "")
    marker = "报表的数据日期当前可查询范围"
    if marker in text:
        text = text.split(marker, 1)[0]
    text = re.sub(r"[ \t]+$", "", text)
    return text + " " if text else ""


def _summary_col_map(col: int) -> int:
    """总部汇总顶部：原始表1/2 的 E~X 指标列右移一列插入空二级行业列。"""
    return col if col <= _SUMMARY_ID_COLS else col + 1


def _copy_summary_top(src_ws, dst_ws) -> None:
    """复制表1/表2 行1~7：行1 保持原列（标题合并），行2~7 指标列右移一列。"""
    src_max_col = int(src_ws.max_column or 0)
    # row 1 保持原列（标题行 E1:X1）
    for col in range(1, src_max_col + 1):
        _copy_cell(src_ws.cell(1, col), dst_ws.cell(1, col))
    _copy_row_height(src_ws, 1, dst_ws, 1)
    # rows 2~7 指标列右移一列
    last_summary_row = min(_SUMMARY_HEADER_LAST_ROW, int(src_ws.max_row or 0))
    for row in range(2, last_summary_row + 1):
        for col in range(1, src_max_col + 1):
            _copy_cell(
                src_ws.cell(row, col),
                dst_ws.cell(row, _summary_col_map(col)),
            )
        _copy_row_height(src_ws, row, dst_ws, row)
    for rng in src_ws.merged_cells.ranges:
        if rng.max_row > last_summary_row or rng.max_col > src_max_col:
            continue
        if rng.min_row == 1:
            _merge(
                dst_ws,
                rng.min_row,
                rng.min_col,
                rng.max_row,
                rng.max_col,
            )
            continue
        _merge(
            dst_ws,
            rng.min_row,
            _summary_col_map(rng.min_col),
            rng.max_row,
            _summary_col_map(rng.max_col),
        )


def _write_summary_total_formulas(dst_ws) -> None:
    """合计行（第5行）：总计/合计用求和公式，占比为1，比增分析用公式。"""
    for col in range(6, 10):  # F~I 统计期总计
        letter = get_column_letter(col)
        dst_ws.cell(5, col, "=%s6+%s7" % (letter, letter))
        dst_ws.cell(5, col).number_format = dst_ws.cell(6, col).number_format
    for col in range(10, 14):  # J~M 统计期占比
        dst_ws.cell(5, col, 1)
    for col in range(14, 18):  # N~Q 对比期合计
        letter = get_column_letter(col)
        dst_ws.cell(5, col, "=%s6+%s7" % (letter, letter))
        dst_ws.cell(5, col).number_format = dst_ws.cell(6, col).number_format
    for col in range(18, 22):  # R~U 对比期占比
        dst_ws.cell(5, col, 1)
    for col in range(22, 26):  # V~Y 比增分析总计
        numerator = get_column_letter(col - 16)
        denominator = get_column_letter(col - 8)
        dst_ws.cell(
            5, col, "=%s5/%s5-1" % (numerator, denominator)
        )
        dst_ws.cell(5, col).number_format = dst_ws.cell(6, col).number_format


def _copy_styles_from(src_cell, dst_cell) -> None:
    if not src_cell.has_style:
        return
    dst_cell.font = copy(src_cell.font)
    dst_cell.fill = copy(src_cell.fill)
    dst_cell.border = copy(src_cell.border)
    dst_cell.alignment = copy(src_cell.alignment)
    dst_cell.protection = copy(src_cell.protection)
    dst_cell.number_format = src_cell.number_format


def _find_industry_row(
    ws, start_row: int, end_row: int, first_level: str, second_level: str
) -> int | None:
    for row in range(start_row, end_row + 1):
        d_val = str(ws.cell(row, 4).value or "").strip()
        e_val = str(ws.cell(row, 5).value or "").strip()
        if d_val == first_level and e_val == second_level:
            return row
    return None


def _build_headquarter_sheet(
    dst_ws,
    summary_ws,
    detail_sq_ws,
    detail_ds_ws,
    *,
    cumulative: bool,
) -> None:
    _copy_summary_top(summary_ws, dst_ws)
    dst_ws["E1"] = _trim_title_text(summary_ws["E1"].value)
    _write_summary_total_formulas(dst_ws)
    header_start = 12 if cumulative else 9
    # 商企二级明细：原始表第2~4行表头 + 第6行起数据（跳过第1行标题、第5行合计）
    sq_header_end = _copy_block(
        detail_sq_ws, dst_ws, 2, 4, header_start, 25
    )
    sq_data_start = sq_header_end + 1
    sq_end = _copy_block(
        detail_sq_ws,
        dst_ws,
        6,
        int(detail_sq_ws.max_row or 0),
        sq_data_start,
        25,
    )
    ds_header_start = sq_end + 2
    ds_header_end = _copy_block(
        detail_ds_ws, dst_ws, 2, 4, ds_header_start, 25
    )
    ds_data_start = ds_header_end + 1
    ds_end = _copy_block(
        detail_ds_ws,
        dst_ws,
        6,
        int(detail_ds_ws.max_row or 0),
        ds_data_start,
        25,
    )
    if cumulative:
        sq_row = _find_industry_row(
            dst_ws, sq_data_start, sq_end, "商企类", "生鲜特产"
        )
        ds_row = _find_industry_row(
            dst_ws, ds_data_start, ds_end, "电商类", "农特产品"
        )
        dst_ws["D8"] = "商企-生鲜"
        dst_ws["D9"] = "电商-农特"
        if sq_row:
            dst_ws["H8"] = "=H6-H%d" % sq_row
        if ds_row:
            dst_ws["H9"] = "=H7-H%d" % ds_row
        for dst_coord, src_coord in (
            ("D8", "D6"),
            ("H8", "H6"),
            ("D9", "D7"),
            ("H9", "H7"),
        ):
            _copy_styles_from(dst_ws[src_coord], dst_ws[dst_coord])
    _copy_column_widths(detail_sq_ws, dst_ws, 25)
    dst_ws.freeze_panes = detail_sq_ws.freeze_panes
    dst_ws.sheet_view.showGridLines = detail_sq_ws.sheet_view.showGridLines
    # 汇总 sheet 表头统一为短口径（与需求结果样例一致）
    for row in dst_ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                short = _SHORT_HEADER_MAP.get(cell.value.strip())
                if short is not None:
                    cell.value = short


def _apply_hidden_columns(ws) -> None:
    """隐藏所有「占比」分组列与「重量(kg)」列。"""
    hide: set[int] = set()
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if not isinstance(value, str):
                continue
            text = value.strip()
            if not text:
                continue
            if WEIGHT_HEADER_TEXT.lower() in text.lower():
                hide.add(cell.column)
                continue
            if text == RATIO_HEADER_TEXT:
                merged = None
                for rng in ws.merged_cells.ranges:
                    if (
                        rng.min_row <= cell.row <= rng.max_row
                        and rng.min_col <= cell.column <= rng.max_col
                    ):
                        merged = rng
                        break
                if merged is not None:
                    hide.update(
                        range(merged.min_col, merged.max_col + 1)
                    )
                else:
                    hide.add(cell.column)
    for col in hide:
        ws.column_dimensions[get_column_letter(col)].hidden = True


def _load_sheet(path: str):
    wb = load_workbook(path, data_only=False)
    return wb, wb.active


def build_result_workbook(
    folder: str, data_date: str, *, output_path: str = ""
) -> str:
    """原始表1~表14 → 结果工作簿（原子落盘），返回结果文件路径。"""
    from sudi_rpa.scenarios.gn_93._disk import missing_tables

    missing = missing_tables(folder, data_date)
    if missing:
        raise ValueError(
            "GN-93 缺少有效原始表，无法生成结果文件：表%s"
            % "、表".join(str(item.index) for item in missing)
        )
    target = output_path or result_path(folder, data_date)
    os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
    sheet_names = result_sheet_names(data_date)
    copy_names = copy_sheet_specs(data_date)
    out_wb = Workbook()
    out_wb.remove(out_wb.active)
    try:
        # 1) 总部当月
        summary_key, sq_key, ds_key, _tpl = (
            HEADQUARTER_SHEET_SOURCES["month"]
        )
        wb_sum, ws_sum = _load_sheet(table_path(folder, summary_key))
        wb_sq, ws_sq = _load_sheet(table_path(folder, sq_key))
        wb_ds, ws_ds = _load_sheet(table_path(folder, ds_key))
        try:
            ws = out_wb.create_sheet(sheet_names[0])
            _build_headquarter_sheet(
                ws, ws_sum, ws_sq, ws_ds, cumulative=False
            )
        finally:
            wb_sum.close()
            wb_sq.close()
            wb_ds.close()
        # 2) 总部年累计
        summary_key, sq_key, ds_key, _tpl = (
            HEADQUARTER_SHEET_SOURCES["cumulative"]
        )
        wb_sum, ws_sum = _load_sheet(table_path(folder, summary_key))
        wb_sq, ws_sq = _load_sheet(table_path(folder, sq_key))
        wb_ds, ws_ds = _load_sheet(table_path(folder, ds_key))
        try:
            ws = out_wb.create_sheet(sheet_names[1])
            _build_headquarter_sheet(
                ws, ws_sum, ws_sq, ws_ds, cumulative=True
            )
        finally:
            wb_sum.close()
            wb_sq.close()
            wb_ds.close()
        # 3) 8 张单表直出 sheet
        for offset, key in enumerate(_COPY_SHEET_ORDER, start=2):
            wb_src, ws_src = _load_sheet(table_path(folder, key))
            try:
                ws = out_wb.create_sheet(copy_names[key])
                _copy_sheet_full(ws_src, ws)
            finally:
                wb_src.close()
        for ws in out_wb.worksheets:
            _apply_hidden_columns(ws)
        fd, staged = tempfile.mkstemp(
            prefix=".gn93_result_", suffix=".xlsx", dir=folder
        )
        os.close(fd)
        try:
            out_wb.save(staged)
            os.replace(staged, target)
        except Exception:
            if os.path.isfile(staged):
                try:
                    os.remove(staged)
                except OSError:
                    pass
            raise
    finally:
        out_wb.close()
    slog.info(
        "GN-93 结果文件已生成：%s（%d 张 sheet）",
        target,
        len(sheet_names),
    )
    return target


def is_valid_result_workbook(path: str, data_date: str) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        if os.path.getsize(path) < 1024:
            return False
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            return list(wb.sheetnames) == result_sheet_names(data_date)
        finally:
            wb.close()
    except Exception:
        return False
