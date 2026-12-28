# -*- coding: utf-8 -*-
"""GJ-12 周报：把下载的「出口全程时限」按国家和列名填入模板，底部达标率由模板公式计算。"""
from __future__ import annotations

import os
import re
from typing import Any, Mapping

import openpyxl

from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.gj_12._const import COUNTRIES
from sudi_rpa.scenarios.gj_12._disk import week_bounds

HEADER_ROW = 3              # 下载表第 4 行是列名（0 起）
COUNTRY = "寄达国家/地区"
TOTAL = "-"                 # 汇总行的国家列显示「-」
LAST_DATA_ROW = 14          # 模板第 2～14 行：12 国 + 汇总


def _value(raw: Any) -> Any:
    """数字文本转数值；百分比、区间等保持原文本（与旧应用一致）。"""
    text = str(raw).strip()
    try:
        return float(text)
    except ValueError:
        return text


def read_summary(path: str, week_start: str) -> dict[str, dict[str, Any]]:
    """返回 {国家: {列名: 值}}；第二个「延误量」列名为「延误量.1」，与模板一致。"""
    sheet = XlsReader.open_sheet(path)
    top = " ".join(str(sheet.cell_value(r, c)) for r in range(HEADER_ROW) for c in range(sheet.ncols))
    found = ["%s-%s-%s" % m for m in re.findall(r"(\d{4})年(\d{2})月(\d{2})日", top)]
    expected = [d.isoformat() for d in week_bounds(week_start)]
    if found != expected:
        raise ValueError("GJ-12 下载表统计日期是 %s，应为 %s" % (found, expected))
    header: list[str] = []
    for col in range(sheet.ncols):
        name = str(sheet.cell_value(HEADER_ROW, col)).strip()
        header.append(name + ".1" if name in header else name)
    rows: dict[str, dict[str, Any]] = {}
    for r in range(HEADER_ROW + 1, sheet.nrows):
        row = {h: _value(sheet.cell_value(r, c)) for c, h in enumerate(header)}
        rows[str(row.get(COUNTRY)).strip()] = row
    missing = [c for c in COUNTRIES + (TOTAL,) if c not in rows]
    if missing:
        raise ValueError("GJ-12 下载表缺少：%s" % missing)
    return rows


def build_report(template: str, output: str, rows: Mapping[str, Mapping[str, Any]]) -> None:
    book = openpyxl.load_workbook(template)
    ws = book.active
    columns = {c.value: c.column for c in ws[1] if c.value and c.value not in ("序号", COUNTRY)}
    targets = {ws.cell(r, 2).value: r for r in range(2, LAST_DATA_ROW + 1)}
    if set(targets) != set(COUNTRIES) | {TOTAL}:
        raise ValueError("GJ-12 模板国家行与预期不符：%s" % list(targets))
    for country, row in targets.items():
        lost = [h for h in columns if h not in rows[country]]
        if lost:
            raise ValueError("GJ-12 下载表缺少列：%s" % lost)
        for name, col in columns.items():
            ws.cell(row, col).value = rows[country][name]
    book.calculation.fullCalcOnLoad = True
    os.makedirs(os.path.dirname(output), exist_ok=True)
    book.save(output)
