# -*- coding: utf-8 -*-
"""YG-90 报表加工与通报文字生成（纯读取 / 计算 / openpyxl 输出，不登录不发信）。

规则（需求 3.1.2 / 3.2.2）：
1. 三张原始表最后一列追加「超24小时特快逾限率」：
   （24-48小时逾限 + 48-72小时逾限 + 72小时以上）/ 合计列 * 100%；
2. 通报一：全国特快递逾限率取省份表合计行「逾限率」；
   通报二：全国特快超24小时特递逾限率按上式由合计行计算；
   两者都与前一日（data_date - 1）的对应值做差，写上升/下降；
3. 省份 / 地市 / 机构分别按对应指标降序取前十名：
   - 省份用省名简称；
   - 地市为「省 + 地市」，已带省名时不重复；
   - 机构去掉名称后的括号编码；
4. 日期显示为「X月X日」，比率统一保留两位小数。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from dataclasses import dataclass
from typing import Iterable, Mapping

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.yg_90._const import (
    CITY_RANK_EXCLUDE_KEYWORDS,
    NAME_COLUMN_CANDIDATES,
    NOTICE_CHANGE_DOWN,
    NOTICE_CHANGE_FLAT,
    NOTICE_CHANGE_MISSING,
    NOTICE_CHANGE_UP,
    NOTICE_LEAD_TEMPLATE,
    NOTICE_NORMAL_LABEL,
    NOTICE_OVER24_LABEL,
    NOTICE_RANK_EMPTY,
    NOTICE_RANK_HEADING,
    NOTICE_RANK_ITEM,
    NOTICE_TITLE_NORMAL,
    NOTICE_TITLE_OVER24,
    OVER24_48_CANDIDATES,
    OVER24_72PLUS_CANDIDATES,
    OVER24_72_CANDIDATES,
    OVER24_COLUMN,
    PROVINCE_COLUMN_CANDIDATES,
    RANK_LIMIT,
    RATE_COLUMN,
    SUBHEADER_KEYS,
    TABLE_SUFFIXES,
    TOTAL_ROW_NAMES,
)

# 省级后缀（长后缀在前，避免「新疆维吾尔自治区」只去掉「自治区」）
_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
_PARENS_RE = re.compile(r"[（(][^）)]*[）)]")


def short_province(name: str) -> str:
    """省份名简称：江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆。"""
    return _PROVINCE_SUFFIX_RE.sub("", (name or "").strip()).strip()


def strip_parentheses(name: str) -> str:
    """去掉机构名后的括号编码：北京中心(10110300) → 北京中心。"""
    return _PARENS_RE.sub("", (name or "")).strip()


def city_label(province: str, city: str) -> str:
    """地市显示名：省份 + 地市，已带省名或同名时不重复。"""
    prov = short_province(province)
    city_text = (city or "").strip()
    if not prov:
        return city_text
    if not city_text:
        return prov
    if city_text == prov or city_text.startswith(prov):
        return city_text
    return prov + city_text


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _parse_rate(value) -> float:
    """逾限率单元格 → 百分点数值（'7.74%' → 7.74，0.0774 → 7.74）。"""
    return XlsReader.parse_percent(value) * 100.0


def _row_values(sheet, row: int) -> list[str]:
    return [_cell_text(sheet.cell_value(row, col)) for col in range(sheet.ncols)]


def _pick_column(
    values: list[str], candidates: Iterable[str], field_name: str
) -> int:
    for name in candidates:
        if name in values:
            return values.index(name)
    raise ValueError(
        "报表缺少预期列 %s（候选=%r，实际表头：%s）"
        % (field_name, tuple(candidates), " / ".join(values))
    )


@dataclass
class TableLayout:
    header_row: int
    data_start: int
    name_col: int
    province_col: int | None
    total_col: int
    ol48_col: int
    ol72_col: int
    ol72plus_col: int
    rate_col: int


@dataclass
class TableRow:
    name: str
    raw_name: str
    rate: float
    over24: float


@dataclass
class TableData:
    level: str
    rows: list[TableRow]
    national_rate: float | None = None
    national_over24: float | None = None
    national_total: float | None = None


def _locate_table(sheet, level: str) -> TableLayout:
    """定位双层表头：第一行含「逾限率」，第二行含「合计」及分档列。"""
    header_row = None
    top: list[str] = []
    for row in range(min(sheet.nrows, 15)):
        values = _row_values(sheet, row)
        if RATE_COLUMN in values:
            header_row = row
            top = values
            break
    if header_row is None:
        raise ValueError("未找到表头行（前 15 行无「%s」列）" % RATE_COLUMN)

    sub: list[str] = []
    sub_row = header_row + 1
    if sub_row < sheet.nrows:
        values = _row_values(sheet, sub_row)
        keys = tuple(k for k in SUBHEADER_KEYS if k != OVER24_COLUMN)
        if any(value in values for value in keys):
            sub = values
    if sub:
        data_start = sub_row + 1
    else:
        # 无第二层表头时按单层表头处理（兼容未来平台改版）
        sub = top
        data_start = header_row + 1

    name_col = _pick_column(
        top, NAME_COLUMN_CANDIDATES[level], "%s名称列" % level
    )
    province_col = None
    if level in ("地市", "机构"):
        province_col = _pick_column(
            top, PROVINCE_COLUMN_CANDIDATES, "省份列"
        )
    total_col = _pick_column(sub, ("合计",), "投递应投邮件合计列")
    ol48_col = _pick_column(sub, OVER24_48_CANDIDATES, "24-48小时逾限列")
    ol72_col = _pick_column(sub, OVER24_72_CANDIDATES, "48-72小时逾限列")
    ol72plus_col = _pick_column(
        sub, OVER24_72PLUS_CANDIDATES, "72小时以上列"
    )
    rate_col = _pick_column(top, (RATE_COLUMN,), "逾限率列")
    return TableLayout(
        header_row=header_row,
        data_start=data_start,
        name_col=name_col,
        province_col=province_col,
        total_col=total_col,
        ol48_col=ol48_col,
        ol72_col=ol72_col,
        ol72plus_col=ol72plus_col,
        rate_col=rate_col,
    )


def _over24_from_row(sheet, row: int, layout: TableLayout) -> tuple[float, float]:
    """返回 (投递应投邮件合计, 超24小时特快逾限率百分点)。"""
    total = XlsReader.parse_number(sheet.cell_value(row, layout.total_col))
    a = XlsReader.parse_number(sheet.cell_value(row, layout.ol48_col))
    b = XlsReader.parse_number(sheet.cell_value(row, layout.ol72_col))
    c = XlsReader.parse_number(sheet.cell_value(row, layout.ol72plus_col))
    if total <= 0:
        return total, 0.0
    return total, (a + b + c) / total * 100.0


def read_table(path: str, level: str) -> TableData:
    """读取一张原始表（或已加工表），返回数据行和合计行指标。"""
    sheet = XlsReader.open_sheet(path)
    layout = _locate_table(sheet, level)
    rows: list[TableRow] = []
    national_rate: float | None = None
    national_over24: float | None = None
    national_total: float | None = None
    for row in range(layout.data_start, sheet.nrows):
        raw_name = _cell_text(sheet.cell_value(row, layout.name_col))
        if not raw_name:
            continue
        total, over24 = _over24_from_row(sheet, row, layout)
        rate = _parse_rate(sheet.cell_value(row, layout.rate_col))
        if raw_name in TOTAL_ROW_NAMES:
            national_rate = rate
            national_over24 = over24
            national_total = total
            continue
        if level == "省份":
            display = short_province(raw_name)
        elif level == "地市":
            province = (
                _cell_text(sheet.cell_value(row, layout.province_col))
                if layout.province_col is not None
                else ""
            )
            display = city_label(province, raw_name)
        else:
            display = strip_parentheses(raw_name)
        rows.append(
            TableRow(
                name=display,
                raw_name=raw_name,
                rate=rate,
                over24=over24,
            )
        )
    return TableData(
        level=level,
        rows=rows,
        national_rate=national_rate,
        national_over24=national_over24,
        national_total=national_total,
    )


def national_metrics(path: str) -> tuple[float, float] | None:
    """读取省份表合计行的 (逾限率, 超24小时逾限率)；无有效数据返回 None。"""
    try:
        data = read_table(path, "省份")
    except Exception as exc:
        slog.warning("YG-90 读取环比基准表失败 %s：%s", path, exc)
        return None
    if data.national_rate is None:
        return None
    if data.national_total is not None and data.national_total <= 0:
        return None
    if not data.rows:
        return None
    return (
        float(data.national_rate),
        float(data.national_over24 if data.national_over24 is not None else 0.0),
    )


def build_processed_table(raw_path: str, out_path: str, level: str) -> str:
    """读取真 xls，原样复制为 xlsx，并在最后一列追加「超24小时特快逾限率」。"""
    sheet = XlsReader.open_sheet(raw_path)
    layout = _locate_table(sheet, level)
    wb = openpyxl.Workbook()
    ws = wb.active
    title = _cell_text(getattr(sheet, "name", "")) or "投递逾限率统计"
    ws.title = title[:31]

    source_cols = sheet.ncols
    for row in range(sheet.nrows):
        for col in range(source_cols):
            value = sheet.cell_value(row, col)
            if value in ("", b"", None):
                continue
            ws.cell(row=row + 1, column=col + 1, value=value)

    merges = getattr(sheet, "merged_cells", None)
    if isinstance(merges, (list, tuple)):
        for item in merges:
            try:
                row_lo, row_hi, col_lo, col_hi = item
                if row_hi > row_lo and col_hi > col_lo:
                    ws.merge_cells(
                        start_row=row_lo + 1,
                        start_column=col_lo + 1,
                        end_row=row_hi,
                        end_column=col_hi,
                    )
            except Exception:
                continue

    new_col = source_cols + 1
    ws.cell(row=layout.header_row + 1, column=new_col, value=OVER24_COLUMN)
    if layout.data_start > layout.header_row + 1:
        try:
            ws.merge_cells(
                start_row=layout.header_row + 1,
                start_column=new_col,
                end_row=layout.data_start,
                end_column=new_col,
            )
        except Exception:
            pass

    for row in range(layout.data_start, sheet.nrows):
        has_value = any(
            _cell_text(sheet.cell_value(row, col))
            for col in range(source_cols)
        )
        if not has_value:
            continue
        total, over24 = _over24_from_row(sheet, row, layout)
        text = "%.2f%%" % (over24 if total > 0 else 0.0)
        ws.cell(row=row + 1, column=new_col, value=text)

    parent = os.path.dirname(out_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    wb.save(out_path)
    return out_path


def build_processed_tables(
    raw_tables: Mapping[str, str], processed_tables: Mapping[str, str]
) -> dict[str, str]:
    """批量生成三张加工表，返回 {级别: 输出路径}。"""
    out: dict[str, str] = {}
    for level in TABLE_SUFFIXES:
        raw_path = raw_tables.get(level)
        out_path = processed_tables.get(level)
        if not raw_path or not out_path:
            raise ValueError("YG-90 加工表缺少「按%s」路径" % level)
        if not os.path.isfile(raw_path):
            raise FileNotFoundError("YG-90 缺少原始表：%s" % raw_path)
        out[level] = build_processed_table(raw_path, out_path, level)
    return out


def _format_month_day(data_date: str) -> str:
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    return "%d月%d日" % (day.month, day.day)


def _change_text(current: float, previous: float | None) -> str:
    if previous is None:
        return NOTICE_CHANGE_MISSING
    diff = round(current - previous, 2)
    if diff > 0:
        return NOTICE_CHANGE_UP.format(diff=diff)
    if diff < 0:
        return NOTICE_CHANGE_DOWN.format(diff=abs(diff))
    return NOTICE_CHANGE_FLAT


def _format_rank_items(
    rows: Iterable[TableRow], metric: str, level: str
) -> str:
    candidates = list(rows)
    if level == "地市":
        candidates = [
            item
            for item in candidates
            if not any(
                keyword in item.name or keyword in item.raw_name
                for keyword in CITY_RANK_EXCLUDE_KEYWORDS
            )
        ]
    items = sorted(candidates, key=lambda item: -getattr(item, metric))[:RANK_LIMIT]
    if not items:
        return NOTICE_RANK_EMPTY
    return "、".join(
        NOTICE_RANK_ITEM.format(name=item.name, rate=getattr(item, metric))
        for item in items
    ) + "。"


def build_notice(
    data_date: str,
    tables: Mapping[str, str],
    *,
    baseline_path: str | None = None,
) -> str:
    """生成两段通报文字。``tables`` 为 {'省份'|'地市'|'机构': 表路径}。"""
    level_data: dict[str, TableData] = {}
    for level in TABLE_SUFFIXES:
        path = tables.get(level)
        if not path:
            raise ValueError("YG-90 缺少「按%s」表" % level)
        level_data[level] = read_table(path, level)
    province = level_data["省份"]
    if not province.rows:
        raise ValueError("YG-90 按省份表无数据行")
    if province.national_rate is None:
        raise ValueError("YG-90 按省份表缺少合计行")

    baseline = national_metrics(baseline_path) if baseline_path else None
    if baseline_path and baseline is None:
        slog.warning("YG-90 昨日报表无有效全国值，环比暂缺：%s", baseline_path)

    date_cn = _format_month_day(data_date)
    sections = (
        (
            NOTICE_TITLE_NORMAL,
            NOTICE_NORMAL_LABEL,
            "rate",
            float(province.national_rate),
            baseline[0] if baseline is not None else None,
        ),
        (
            NOTICE_TITLE_OVER24,
            NOTICE_OVER24_LABEL,
            "over24",
            float(
                province.national_over24
                if province.national_over24 is not None
                else 0.0
            ),
            baseline[1] if baseline is not None else None,
        ),
    )
    lines: list[str] = []
    for index, (title, label, metric, current, previous) in enumerate(sections):
        if index:
            lines.append("")
        lines.append(title)
        lines.append(
            NOTICE_LEAD_TEMPLATE.format(
                date_cn=date_cn,
                label=label,
                rate=current,
                change=_change_text(current, previous),
            )
        )
        for level in TABLE_SUFFIXES:
            lines.append(NOTICE_RANK_HEADING.format(label=level))
            lines.append(
                " "
                + _format_rank_items(level_data[level].rows, metric, level)
            )
    return "\n".join(lines)


def summarize(
    tables: Mapping[str, str], *, baseline_path: str | None = None
) -> dict[str, str]:
    """通报口径摘要（供 outcome / 日志排查，不含正文）。"""
    province = read_table(tables["省份"], "省份")
    summary = {
        "national_rate": "%.2f%%" % float(province.national_rate or 0.0),
        "national_over24": "%.2f%%"
        % float(province.national_over24 or 0.0),
        "baseline": "available" if (baseline_path and national_metrics(baseline_path)) else "missing",
    }
    for level in TABLE_SUFFIXES:
        path = tables.get(level)
        if path:
            data = read_table(path, level)
            summary["%s_rows" % level] = str(len(data.rows))
    return summary
