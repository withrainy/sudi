# -*- coding: utf-8 -*-
"""FZ-101 表1 / 表2 清洗，严格按需求书步骤与输出列。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import Any, Iterable, Mapping

import openpyxl
from openpyxl.utils.datetime import from_excel

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.fz_101._const import (
    TABLE1_FILTER_COLUMN,
    TABLE1_FILTER_VALUE,
    TABLE1_OUTPUT_HEADERS,
    TABLE2_OUTPUT_HEADERS,
    TABLE2_REQUIRED_COLUMNS,
    TABLE2_SHEET_PREFIX,
)
from sudi_rpa.scenarios.fz_101._fs import replace_file


# ---------------------------------------------------------------------------
# 单元格基础处理
# ---------------------------------------------------------------------------
def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _passed_value(value: Any) -> Any:
    """输出时保留原值类型；整数值的 float 归一为 int。"""
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _date_text(value: Any) -> str:
    """单元格 → ``yyyy-MM-dd``（兼容 Excel 序列、datetime、宽松文本）。"""
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value).date().isoformat()
        except Exception:
            return ""
    text = _cell_text(value)
    if not text:
        return ""
    match = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", text)
    if match:
        try:
            return dt.date(
                int(match.group(1)), int(match.group(2)), int(match.group(3))
            ).isoformat()
        except ValueError:
            return ""
    match = re.match(r"^(\d{4})(\d{2})(\d{2})", text)
    if match:
        try:
            return dt.date(
                int(match.group(1)), int(match.group(2)), int(match.group(3))
            ).isoformat()
        except ValueError:
            return ""
    return ""


def _mail_number(value: Any) -> Any:
    """邮件号：数值（0 位小数）；非纯数字时按原文本保留。"""
    if isinstance(value, bool):
        return _cell_text(value)
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else value
    text = _cell_text(value)
    if text.isdigit():
        return int(text)
    return text


def _flag_code(value: Any) -> str:
    text = _cell_text(value)
    if text in ("1", "1.0"):
        return "1"
    if text in ("0", "0.0"):
        return "0"
    return text


def _flag_yes_no(value: Any) -> str:
    text = _flag_code(value)
    if text == "1":
        return "是"
    if text == "0":
        return "否"
    return text


def _has_any_value(row: Iterable[Any]) -> bool:
    for value in row:
        if value is not None and _cell_text(value) != "":
            return True
    return False


def _open_read_sheet(path: str, sheet_title: str | None = None) -> tuple[Any, Any]:
    """只读打开；修复部分导出文件 dimension 只有 1 行的问题。"""
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    worksheet = (
        workbook[sheet_title] if sheet_title is not None else workbook.worksheets[0]
    )
    if hasattr(worksheet, "reset_dimensions"):
        worksheet.reset_dimensions()
    else:
        # 极老 openpyxl 无 reset_dimensions，退回普通模式避免只读到第一行
        title = worksheet.title
        workbook.close()
        workbook = openpyxl.load_workbook(path, data_only=True)
        worksheet = workbook[title] if sheet_title is not None else workbook.worksheets[0]
    return workbook, worksheet


def _header_index(header: Iterable[Any]) -> dict[str, list[int]]:
    index: dict[str, list[int]] = {}
    for position, value in enumerate(header):
        name = _cell_text(value)
        if not name:
            continue
        index.setdefault(name, []).append(position)
    return index


def _col(index: Mapping[str, list[int]], name: str, occurrence: int = 0) -> int:
    positions = index.get(name) or []
    if not positions:
        raise ValueError("表头缺少列：%s" % name)
    if occurrence < len(positions):
        return positions[occurrence]
    # 同名第二列不存在时回退到第一列（兼容只导出一列的表）
    return positions[0]


def _row_value(row: Iterable[Any], position: int) -> Any:
    values = list(row)
    return values[position] if position < len(values) else None


# ---------------------------------------------------------------------------
# 写结果 Excel
# ---------------------------------------------------------------------------
def _part_path(path: str) -> str:
    root, ext = os.path.splitext(path)
    return root + ".part" + ext


def write_result_xlsx(
    dest_path: str,
    headers: Iterable[str],
    rows: Iterable[Iterable[Any]],
    *,
    mail_column: int | None = None,
) -> str:
    """原子写出单 sheet 结果文件；``mail_column`` 为 0-based 列号，设置 0 位小数。"""
    folder = os.path.dirname(os.path.abspath(dest_path))
    if folder:
        os.makedirs(folder, exist_ok=True)
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Sheet1"
    worksheet.append(list(headers))
    row_count = 0
    for row in rows:
        worksheet.append(list(row))
        row_count += 1
    if mail_column is not None:
        for row_number in range(2, row_count + 2):
            worksheet.cell(row=row_number, column=mail_column + 1).number_format = "0"
    temp_path = _part_path(dest_path)
    workbook.save(temp_path)
    workbook.close()
    replace_file(temp_path, dest_path)
    return dest_path


# ---------------------------------------------------------------------------
# 表1：看板数据清洗
# ---------------------------------------------------------------------------
def read_table1(src_path: str) -> dict[str, Any]:
    """读取表1并生成结果1数据（不写盘）。"""
    workbook, worksheet = _open_read_sheet(src_path)
    try:
        rows_iter = worksheet.iter_rows(values_only=True)
        header_raw = next(rows_iter, None)
        if header_raw is None:
            raise ValueError("表1为空（无表头）")
        header = [_cell_text(value) for value in header_raw]
        columns = _header_index(header)
        c_merchant = _col(columns, "处理方快递商")
        c_finished_first = _col(columns, "工单完结时间", 0)
        c_finished_second = _col(columns, "工单完结时间", 1)
        c_created = _col(columns, "工单创建时间")
        c_order = _col(columns, "工单ID")
        c_mail = _col(columns, "运单ID")
        c_kind = _col(columns, "三级工单名称")
        c_result = _col(columns, TABLE1_FILTER_COLUMN)
        c_reason = _col(columns, "未解决原因描述")
        c_repeat = _col(columns, "是否重复进线标识")
        c_ai = _col(columns, "AI校验思考过程")

        first_date_value: Any = None
        total = 0
        output_rows: list[list[Any]] = []
        for row in rows_iter:
            if row is None or not _has_any_value(row):
                continue
            total += 1
            if first_date_value is None:
                first_date_value = _row_value(row, c_finished_first)
            result_value = _cell_text(_row_value(row, c_result))
            if result_value != TABLE1_FILTER_VALUE:
                continue
            output_rows.append(
                [
                    _mail_number(_row_value(row, c_mail)),
                    _cell_text(_row_value(row, c_order)),
                    _cell_text(_row_value(row, c_merchant)),
                    _passed_value(_row_value(row, c_finished_first)),
                    _passed_value(_row_value(row, c_created)),
                    _passed_value(_row_value(row, c_finished_second)),
                    _cell_text(_row_value(row, c_kind)),
                    result_value,
                    _cell_text(_row_value(row, c_reason)),
                    _flag_yes_no(_row_value(row, c_repeat)),
                    _cell_text(_row_value(row, c_ai)),
                ]
            )
        if total <= 0:
            raise ValueError("表1无数据行")
        data_date = _date_text(first_date_value)
        if not data_date:
            raise ValueError(
                "表1第一个工单完结时间无法识别日期：%r" % (first_date_value,)
            )
        return {
            "data_date": data_date,
            "total": total,
            "rows": output_rows,
            "row_count": len(output_rows),
            "source_headers": header,
            "source_path": src_path,
        }
    finally:
        workbook.close()


def write_table1_result(dest_path: str, result: Mapping[str, Any]) -> str:
    return write_result_xlsx(
        dest_path,
        TABLE1_OUTPUT_HEADERS,
        result.get("rows") or [],
        mail_column=0,
    )


def clean_table1(src_path: str, dest_path: str) -> dict[str, Any]:
    result = read_table1(src_path)
    write_table1_result(dest_path, result)
    result = dict(result)
    result["output_path"] = dest_path
    return result


# ---------------------------------------------------------------------------
# 表2：共享文档清洗
# ---------------------------------------------------------------------------
def read_table2(src_path: str, target_date: str) -> dict[str, Any]:
    """读取共享导出的工作簿，查找包含目标日期的派送地址错误 sheet 并筛选。"""
    workbook = openpyxl.load_workbook(src_path, read_only=True, data_only=True)
    try:
        worksheets = list(workbook.worksheets)
        tried: list[str] = []
        # 新 sheet 追加在末尾；从后往前找，命中即为最新数据
        for worksheet in reversed(worksheets):
            title = str(worksheet.title or "")
            if not title.startswith(TABLE2_SHEET_PREFIX):
                continue
            if hasattr(worksheet, "reset_dimensions"):
                worksheet.reset_dimensions()
            rows_iter = worksheet.iter_rows(values_only=True)
            header_raw = next(rows_iter, None)
            if header_raw is None:
                tried.append("%s(空)" % title)
                continue
            header = [_cell_text(value) for value in header_raw]
            columns = _header_index(header)
            missing = [
                name for name in TABLE2_REQUIRED_COLUMNS if name not in columns
            ]
            if missing:
                tried.append("%s(缺列:%s)" % (title, ",".join(missing)))
                continue
            positions = {
                name: _col(columns, name) for name in TABLE2_REQUIRED_COLUMNS
            }
            matched_rows = 0
            output_rows: list[list[Any]] = []
            for row in rows_iter:
                if row is None:
                    continue
                row_date = _date_text(
                    _row_value(row, positions["工单完结时间"])
                )
                if row_date != target_date:
                    continue
                matched_rows += 1
                signal = _flag_code(_row_value(row, positions["工单客观规则信号"]))
                reentry = _flag_code(
                    _row_value(row, positions["是否72小时内再次进线"])
                )
                # 保留：再次进线=1；或 再次进线=0 且 客观规则信号=0
                if not (
                    reentry == "1" or (reentry == "0" and signal == "0")
                ):
                    continue
                output_rows.append(
                    [
                        _mail_number(_row_value(row, positions["运单ID"])),
                        _cell_text(_row_value(row, positions["工单ID"])),
                        _passed_value(
                            _row_value(row, positions["工单完结时间"])
                        ),
                        _passed_value(
                            _row_value(row, positions["工单创建时间"])
                        ),
                        _cell_text(_row_value(row, positions["三级工单名称"])),
                        _cell_text(_row_value(row, positions["处理方快递商"])),
                        _flag_yes_no(signal),
                        _flag_yes_no(reentry),
                    ]
                )
            if matched_rows > 0:
                return {
                    "target_date": target_date,
                    "sheet": title,
                    "matched": matched_rows,
                    "rows": output_rows,
                    "row_count": len(output_rows),
                    "source_path": src_path,
                }
            tried.append("%s(无目标日期)" % title)
        slog.info("表2候选 sheet 检查结果：%s", "；".join(tried[-8:]))
        raise ValueError(
            "表2未找到包含 %s 明细的派送地址错误 sheet（%s）"
            % (target_date, "；".join(tried[-8:]) or "无候选 sheet")
        )
    finally:
        workbook.close()


def write_table2_result(dest_path: str, result: Mapping[str, Any]) -> str:
    return write_result_xlsx(
        dest_path,
        TABLE2_OUTPUT_HEADERS,
        result.get("rows") or [],
        mail_column=None,
    )


def clean_table2(src_path: str, target_date: str, dest_path: str) -> dict[str, Any]:
    result = read_table2(src_path, target_date)
    write_table2_result(dest_path, result)
    result = dict(result)
    result["output_path"] = dest_path
    return result
