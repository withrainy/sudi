# -*- coding: utf-8 -*-
"""从「理赔及时率报表（精细化管控）」原样导出填结果模板。

源表结构沿用旧应用已验证的读法：第 1 行查询条件，第 3～4 行双层表头，
第 5 行起为数据。只取「理赔全阶段 / 理赔及时处理率(%)」。
达标公式留在模板 E 列，这里不另写判定。
"""
from __future__ import annotations

import os
import re
from datetime import date, datetime
from typing import Dict, List, Optional, Tuple

import openpyxl

_SOURCE_HEADER_ROW = 3
_SOURCE_DATA_START_ROW = 5
_PROVINCE_SUFFIXES = ("维吾尔自治区", "壮族自治区", "回族自治区", "自治区", "省", "市")
_HEADER_PROVINCE = "省份"
_HEADER_RATE_PREFIX = "理赔及时率"
_NATIONAL_ROW_NAME = "全国"
_SUBTOTAL_ROW_NAME = "合计"
_HQ_ROW_NAME = "总部"

_TEMPLATE_NAME = "template_FZ-81.xlsx"


def template_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", _TEMPLATE_NAME)


def _short_province_name(full_name: str) -> str:
    name = full_name.strip()
    for suffix in _PROVINCE_SUFFIXES:
        if name.endswith(suffix) and len(name) > len(suffix):
            return name[: -len(suffix)]
    return name


def parse_query_range(source_path: str) -> Tuple[date, date]:
    wb = openpyxl.load_workbook(source_path, data_only=True, read_only=True)
    try:
        ws = wb.worksheets[0]
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        first_cell = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    finally:
        wb.close()
    if not first_cell:
        raise ValueError("源数据第 1 行缺少查询条件描述: %s" % source_path)
    text = str(first_cell)
    m_start = re.search(r"创建时间[：:]\s*(\d{4}-\d{2}-\d{2})", text)
    m_end = re.search(r"至[：:]\s*(\d{4}-\d{2}-\d{2})", text)
    if not m_start or not m_end:
        raise ValueError("源数据第 1 行未能解析出创建日期起止: %r" % text)
    return (
        datetime.strptime(m_start.group(1), "%Y-%m-%d").date(),
        datetime.strptime(m_end.group(1), "%Y-%m-%d").date(),
    )


def _locate_rate_column(rows: List[Tuple]) -> int:
    stage_row, sub_row = rows[_SOURCE_HEADER_ROW - 1], rows[_SOURCE_HEADER_ROW]
    for idx, stage_name in enumerate(stage_row):
        if stage_name == "理赔全阶段":
            for sub_idx in range(idx, min(idx + 3, len(sub_row))):
                if sub_row[sub_idx] == "理赔及时处理率(%)":
                    return sub_idx
    raise ValueError("源数据表头中未找到[理赔全阶段-理赔及时处理率(%)]列")


def read_claim_rates(source_path: str) -> Tuple[Dict[str, float], float]:
    if not os.path.exists(source_path):
        raise FileNotFoundError("找不到源数据文件: %s" % source_path)
    wb = openpyxl.load_workbook(source_path, data_only=True, read_only=True)
    try:
        ws = wb.worksheets[0]
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        all_rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    rate_idx = _locate_rate_column(all_rows[: _SOURCE_DATA_START_ROW - 1])
    province_rates: Dict[str, float] = {}
    national_rate: Optional[float] = None
    for row_no, row in enumerate(all_rows[_SOURCE_DATA_START_ROW - 1 :], start=_SOURCE_DATA_START_ROW):
        prov = row[0] if len(row) > 0 else None
        city = row[1] if len(row) > 1 else None
        if prov is None or str(prov).strip() == "":
            continue
        name = str(prov).strip()
        raw = row[rate_idx] if len(row) > rate_idx else None
        if name == _SUBTOTAL_ROW_NAME:
            if raw is None:
                raise ValueError("源数据第 %d 行[合计]及时率为空" % row_no)
            national_rate = round(float(raw), 4)
        elif name == _HQ_ROW_NAME:
            continue
        elif city is None or str(city).strip() == "":
            if raw is None:
                raise ValueError("源数据第 %d 行省份[%s]及时率为空" % (row_no, name))
            province_rates[_short_province_name(name)] = round(float(raw), 4)
    if national_rate is None:
        raise ValueError("源数据中未找到[合计]行: %s" % source_path)
    if not province_rates:
        raise ValueError("源数据中未解析到任何省份小计行: %s" % source_path)
    return province_rates, national_rate


def header_label(mode: str, start: date, end: date) -> str:
    if mode == "daily":
        return "理赔及时率-%d月%d日" % (start.month, start.day)
    if mode == "weekly":
        return "理赔及时率-%d月%d日-%d月%d日" % (start.month, start.day, end.month, end.day)
    raise ValueError("mode 仅支持 daily/weekly，实际为: %r" % mode)


def output_filename(mode: str, start: date, end: date, *, run_day: date) -> str:
    if mode == "daily":
        offset = (run_day - start).days
        return "理赔及时率（T-%d）-%s.xlsx" % (offset, run_day.strftime("%Y-%m-%d"))
    if mode == "weekly":
        return "理赔及时率（%s至%s）.xlsx" % (start.isoformat(), end.isoformat())
    raise ValueError("mode 仅支持 daily/weekly，实际为: %r" % mode)


def _locate_template_columns(ws) -> Tuple[int, int]:
    province_col = None
    rate_col = None
    for col in range(1, (ws.max_column or 1) + 1):
        header = ws.cell(1, col).value
        if header is None:
            continue
        text = str(header).strip()
        if text == _HEADER_PROVINCE:
            province_col = col
        elif text.startswith(_HEADER_RATE_PREFIX):
            rate_col = col
    if province_col is None or rate_col is None:
        raise ValueError("模板第 1 行缺少省份列或理赔及时率列")
    return province_col, rate_col


def fill_template(
    template: str,
    output_path: str,
    province_rates: Dict[str, float],
    national_rate: float,
    header: str,
) -> None:
    if not os.path.exists(template):
        raise FileNotFoundError("找不到模板文件: %s" % template)
    wb = openpyxl.load_workbook(template)
    try:
        ws = wb["理赔及时率"] if "理赔及时率" in wb.sheetnames else wb.worksheets[0]
        province_col, rate_col = _locate_template_columns(ws)
        ws.cell(1, rate_col).value = header
        unmatched: List[str] = []
        seen: set[str] = set()
        for row_no in range(2, (ws.max_row or 1) + 1):
            name = ws.cell(row_no, province_col).value
            if name is None or str(name).strip() == "":
                continue
            name = str(name).strip()
            seen.add(name)
            if name == _NATIONAL_ROW_NAME:
                ws.cell(row_no, rate_col).value = national_rate
            elif name in province_rates:
                ws.cell(row_no, rate_col).value = province_rates[name]
            else:
                unmatched.append(name)
        if unmatched:
            raise ValueError("模板中以下省份在源数据中无对应及时率: %s" % "、".join(unmatched))
        missing = sorted(set(province_rates) - seen)
        if missing:
            raise ValueError("源数据中以下省份未在模板中找到: %s" % "、".join(missing))
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        wb.save(output_path)
    finally:
        wb.close()


def build_report(
    mode: str,
    source_path: str,
    output_dir: str,
    *,
    expect_start: str,
    expect_end: str,
    run_day: date,
    template: str = "",
) -> str:
    """生成结果 xlsx，返回路径。源表创建日期须与期望查询区间一致。"""
    start, end = parse_query_range(source_path)
    if start.isoformat() != expect_start[:10] or end.isoformat() != expect_end[:10]:
        raise ValueError(
            "源数据创建日期 %s~%s 与期望 %s~%s 不一致"
            % (start.isoformat(), end.isoformat(), expect_start[:10], expect_end[:10])
        )
    if mode == "daily" and start != end:
        raise ValueError("日通报查询范围应为单日，实际为 %s ~ %s" % (start, end))
    rates, national = read_claim_rates(source_path)
    filename = output_filename(mode, start, end, run_day=run_day)
    output_path = os.path.join(output_dir, filename)
    fill_template(
        template or template_path(),
        output_path,
        rates,
        national,
        header_label(mode, start, end),
    )
    return output_path
