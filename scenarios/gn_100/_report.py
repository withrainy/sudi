# -*- coding: utf-8 -*-
"""GN-100 报表加工：读取导出的原始 Excel、校验、结果表月度累计填写。

两张结果模板（随包 templates/）：
  1. 特快业务逐日[量·价]情况表：全国 + 广东/江苏/浙江/河南/山东/四川/安徽/
     湖南/湖北/福建，每人两列（量、价）；
  2. 快包业务逐日[量·价]情况表：全国 + 浙江/江苏/广东/安徽/山东/湖北。

行日期 1~31 日、标题「（M月D日）」随目标数据月/日动态调整；结果表按
「每月一张累计填写」：当天从同月更早数据日的结果表继承已填日期行，
再写入本数据日对应行。

数值口径（需求 3.1.2 结果文件处理）：
  量 = 业务量（万件）保留整数部分（截断小数）；
  价 = 业务收入（万元）/ 业务量（万件），四舍五入保留两位小数。
"""
from __future__ import annotations

import calendar
import datetime as dt
import os
import re
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_100._const import (
    DATA1,
    DATA_KEYS,
    DATASET_PRODUCT_NAMES,
    DATE_COL,
    DAY_LABEL_COL,
    FIRST_DAY_ROW,
    HEADER_ROW,
    LAST_DAY_ROW,
    MISSING_VALUE_TOKENS,
    NATIONAL_NAME,
    PROVINCE_SUFFIXES,
    RAW_REQUIRED_KEYS,
    SHEET_TITLE_TEMPLATES,
    SUBHEADER_ROW,
    TEMPLATE_FILENAMES,
    TITLE_CELL,
    TOTAL_ROW_NAMES,
    WEEKEND_FILL_COLOR,
    WEEKDAY_CN,
    WEEKDAY_COL,
)
from sudi_rpa.scenarios.gn_100._disk import (
    date_cn,
    raw_path,
)

_EPOCH = dt.date(1899, 12, 30)
_WEEKEND_FILL = PatternFill(
    fill_type="solid",
    start_color=WEEKEND_FILL_COLOR,
    end_color=WEEKEND_FILL_COLOR,
)
_NO_FILL = PatternFill(fill_type=None)


def template_path(kind: str) -> str:
    name = TEMPLATE_FILENAMES.get(kind)
    if not name:
        raise ValueError("GN-100 未知模板类别：%r" % (kind,))
    return os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "templates", name
    )


def _to_date(data_date: str) -> dt.date:
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def _normalize_text(value) -> str:
    if value is None:
        return ""
    return "".join(str(value).split())


def _short_name(name: str) -> str:
    text = (name or "").strip()
    if not text:
        return ""
    if text in TOTAL_ROW_NAMES or text == NATIONAL_NAME:
        return NATIONAL_NAME
    for suffix in PROVINCE_SUFFIXES:
        if text.endswith(suffix) and len(text) > len(suffix):
            return text[: -len(suffix)]
    return text


def _header_pairs(ws) -> dict[str, int]:
    """表头行（第 6 行）+ 子表头（第 7 行量/价）→ {省份简称: 量列号}。"""
    pairs: dict[str, int] = {}
    max_col = ws.max_column or 0
    for col in range(1, max_col):
        if _normalize_text(ws.cell(SUBHEADER_ROW, col).value) != "量":
            continue
        if _normalize_text(ws.cell(SUBHEADER_ROW, col + 1).value) != "价":
            continue
        header = _normalize_text(ws.cell(HEADER_ROW, col).value)
        if not header:
            continue
        pairs[_short_name(header)] = col
    return pairs


def _find_day_row(ws, data_date: str) -> int:
    day = _to_date(data_date)
    label = "%d日" % day.day
    for row in range(FIRST_DAY_ROW, LAST_DAY_ROW + 1):
        if _normalize_text(ws.cell(row, 3).value) == label:
            return row
    raise ValueError(
        "GN-100 结果表未找到日期行：%s（%s）" % (label, data_date)
    )


def _apply_month_layout(ws, kind: str, data_date: str) -> None:
    """按目标数据日调整标题、月份、日期序列/日标签/星期列。"""
    day = _to_date(data_date)
    days_in_month = calendar.monthrange(day.year, day.month)[1]
    pairs = _header_pairs(ws)
    last_col = max(
        (col + 1 for col in pairs.values()),
        default=ws.max_column or 2,
    )
    ws[TITLE_CELL] = SHEET_TITLE_TEMPLATES[kind].format(
        date_cn=date_cn(day.isoformat())
    )
    # 月份表头：C6（两张模板均存在）
    if _normalize_text(ws["C6"].value).endswith("月"):
        ws["C6"] = "%d月" % day.month
    has_weekday = _normalize_text(ws.cell(HEADER_ROW, 4).value) == "星期"
    for offset in range(LAST_DAY_ROW - FIRST_DAY_ROW + 1):
        row = FIRST_DAY_ROW + offset
        day_no = offset + 1
        is_weekend = False
        if day_no <= days_in_month:
            current = dt.date(day.year, day.month, day_no)
            ws["%s%d" % (DATE_COL, row)] = (current - _EPOCH).days
            ws["%s%d" % (DAY_LABEL_COL, row)] = "%d日" % day_no
            is_weekend = kind == DATA1 and current.weekday() >= 5
            if has_weekday:
                ws["%s%d" % (WEEKDAY_COL, row)] = WEEKDAY_CN[
                    current.weekday()
                ]
        else:
            ws["%s%d" % (DATE_COL, row)] = None
            ws["%s%d" % (DAY_LABEL_COL, row)] = None
            if has_weekday:
                ws["%s%d" % (WEEKDAY_COL, row)] = None
        fill = _WEEKEND_FILL if is_weekend else _NO_FILL
        for col in range(2, last_col + 1):
            ws.cell(row, col).fill = fill


def display_values(entry: dict) -> tuple[int, float]:
    """业务量（整数部分）与平均单价（收入/业务量，两位小数）。"""
    volume = entry.get("volume")
    revenue = entry.get("revenue")
    if volume is None or revenue is None:
        raise ValueError("GN-100 数据缺少业务量或业务收入")
    volume_dec = Decimal(str(volume))
    revenue_dec = Decimal(str(revenue))
    volume_int = int(volume_dec.to_integral_value(rounding=ROUND_DOWN))
    if volume_dec == 0:
        price = Decimal("0.00")
    else:
        price = (revenue_dec / volume_dec).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
    return volume_int, float(price)


def validate_raw(raw: dict) -> bool:
    if not isinstance(raw, dict):
        raise ValueError("GN-100 原始数据不是对象")
    for key in RAW_REQUIRED_KEYS:
        if key not in raw:
            raise ValueError("GN-100 原始数据缺少字段：%s" % key)
    rows = raw.get("rows")
    if not isinstance(rows, dict) or NATIONAL_NAME not in rows:
        raise ValueError("GN-100 原始数据缺少全国汇总行")
    national = rows.get(NATIONAL_NAME) or {}
    if national.get("volume") is None or national.get("revenue") is None:
        raise ValueError("GN-100 原始数据全国汇总行数值为空")
    if len(rows) < 2:
        raise ValueError("GN-100 原始数据未包含省级数据")
    return True


def _parse_number(value) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("，", "")
    if text in MISSING_VALUE_TOKENS:
        return None
    try:
        return float(Decimal(text))
    except Exception:
        return None


def read_raw_xlsx(path: str, kind: str, data_date: str | None = None) -> dict:
    """读取导出的「业务分析-基本分析报表-按产品-日报」xlsx。

    表结构（对齐录制导出样例）：第 1 行标题、第 2 行统计期间、第 4 行产品分组、
    第 5 行指标（业务量（万件）/ 业务收入（万元））、第 6 行起各省级数据，
    提取「产品选项汇总」当前期两列；末尾为查询条件说明行。
    """
    if not path or not os.path.isfile(path):
        raise FileNotFoundError("GN-100 原始 Excel 不存在：%s" % path)
    # FineReport 导出的 sheet 维度信息可能不完整，不能用 read_only 模式读取
    wb = load_workbook(path, data_only=True)
    try:
        ws = wb.active or wb.worksheets[0]
        if ws is None:
            raise ValueError("GN-100 原始 Excel 无工作表：%s" % path)
        all_rows = [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    if not all_rows:
        raise ValueError("GN-100 原始 Excel 为空：%s" % path)

    period_start = ""
    period_end = ""
    for row in all_rows[:8]:
        for value in row[:4]:
            if value is None:
                continue
            matched = re.search(
                r"统计期间[：:]\s*(\d{4}-\d{2}-\d{2})\s*至\s*(\d{4}-\d{2}-\d{2})",
                str(value),
            )
            if matched:
                period_start, period_end = matched.group(1), matched.group(2)
                break
        if period_start:
            break
    if not period_start:
        raise ValueError("GN-100 原始 Excel 未找到统计期间：%s" % path)

    product_row = -1
    for row_no, row in enumerate(all_rows[:12]):
        if any(
            _normalize_text(value) == "产品选项汇总"
            for value in row
        ):
            product_row = row_no
            break
    if product_row < 0:
        raise ValueError("GN-100 原始 Excel 未找到产品选项汇总表头：%s" % path)
    product_names = [
        _normalize_text(value)
        for value in all_rows[product_row]
        if _normalize_text(value)
    ]
    expected_names = DATASET_PRODUCT_NAMES.get(kind) or ()
    missing_products = [
        name for name in expected_names if name not in product_names
    ]
    if missing_products:
        raise ValueError(
            "GN-100 原始 Excel 产品分类不符（期望 %s，缺少 %s）"
            % ("、".join(expected_names), "、".join(missing_products))
        )

    metric_row = -1
    for row_no in range(product_row + 1, min(len(all_rows), product_row + 4)):
        normalized = [_normalize_text(value) for value in all_rows[row_no]]
        has_vol = any(
            "业务量" in text and "万件" in text for text in normalized
        )
        has_rev = any(
            "业务收入" in text and "万元" in text for text in normalized
        )
        if has_vol and has_rev:
            metric_row = row_no
            break
    if metric_row < 0:
        raise ValueError(
            "GN-100 原始 Excel 未找到业务量/业务收入指标表头：%s" % path
        )

    product_col = next(
        (
            idx
            for idx, value in enumerate(all_rows[product_row])
            if _normalize_text(value) == "产品选项汇总"
        ),
        -1,
    )
    if product_col < 0:
        raise ValueError("GN-100 原始 Excel 未定位产品选项汇总列：%s" % path)
    next_product_cols = [
        idx
        for idx, value in enumerate(all_rows[product_row])
        if idx > product_col and _normalize_text(value)
    ]
    group_end = min(next_product_cols) if next_product_cols else len(
        all_rows[metric_row]
    )
    vol_col = -1
    rev_col = -1
    for col in range(product_col, group_end):
        text = (
            _normalize_text(all_rows[metric_row][col])
            if col < len(all_rows[metric_row])
            else ""
        )
        if vol_col < 0 and "业务量" in text and "万件" in text:
            vol_col = col
        if rev_col < 0 and "业务收入" in text and "万元" in text:
            rev_col = col
    if vol_col < 0 or rev_col < 0:
        raise ValueError(
            "GN-100 原始 Excel 未定位产品选项汇总业务量/收入列：%s" % path
        )

    rows: dict[str, dict[str, float | None]] = {}
    for row in all_rows[metric_row + 1:]:
        if not row:
            continue
        label = _normalize_text(row[0] if row else "")
        if not label or len(label) > 20 or ":" in label or "：" in label:
            continue
        volume = _parse_number(row[vol_col] if vol_col < len(row) else None)
        revenue = _parse_number(row[rev_col] if rev_col < len(row) else None)
        if volume is None and revenue is None:
            continue
        canonical = _short_name(label)
        if canonical in rows:
            if label == NATIONAL_NAME:
                rows[canonical] = {"volume": volume, "revenue": revenue}
            continue
        rows[canonical] = {"volume": volume, "revenue": revenue}
    if NATIONAL_NAME not in rows:
        raise ValueError("GN-100 原始 Excel 未找到全国汇总行（合计/全国）：%s" % path)
    if len(rows) < 2:
        raise ValueError("GN-100 原始 Excel 未解析到省级数据行：%s" % path)

    expected_date = (data_date or "").strip()[:10]
    if expected_date and (
        period_start != expected_date or period_end != expected_date
    ):
        raise ValueError(
            "GN-100 原始 Excel 统计期间 %s~%s 与目标数据日 %s 不一致：%s"
            % (period_start, period_end, expected_date, path)
        )
    raw = {
        "data_date": expected_date or period_start,
        "kind": kind,
        "period_start": period_start,
        "period_end": period_end,
        "products": product_names,
        "rows": rows,
        "source_path": path,
    }
    validate_raw(raw)
    return raw


def raw_files_complete(folder: str) -> bool:
    """两份原始 Excel 都已落盘且可解析。"""
    for kind in DATA_KEYS:
        try:
            read_raw_xlsx(raw_path(folder, kind), kind)
        except Exception:
            return False
    return True


def build_result_file(
    kind: str,
    raw: dict,
    data_date: str,
    *,
    base_path: str | None = None,
    output_path: str,
) -> str:
    """以模板/同月累计底表生成指定数据日的结果文件。"""
    validate_raw(raw)
    source = base_path if base_path and os.path.isfile(base_path) else template_path(kind)
    if not os.path.isfile(source):
        raise FileNotFoundError("GN-100 结果模板不存在：%s" % source)
    wb = load_workbook(source)
    try:
        ws = wb.active
        if ws is None:
            raise ValueError("GN-100 模板无工作表：%s" % source)
        _apply_month_layout(ws, kind, data_date)
        pairs = _header_pairs(ws)
        if not pairs:
            raise ValueError(
                "GN-100 结果模板未找到量/价表头：%s" % source
            )
        row = _find_day_row(ws, data_date)
        rows = raw.get("rows") or {}
        missing: list[str] = []
        for province, col in pairs.items():
            entry = rows.get(province)
            if (
                not isinstance(entry, dict)
                or entry.get("volume") is None
                or entry.get("revenue") is None
            ):
                missing.append(province)
                continue
            volume_int, price = display_values(entry)
            ws.cell(row, col).value = volume_int
            ws.cell(row, col + 1).value = price
        if missing:
            raise ValueError(
                "GN-100 结果表缺少源数据：%s" % "、".join(missing)
            )
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        wb.save(output_path)
    finally:
        wb.close()
    slog.info(
        "GN-100 结果表生成：kind=%s data_date=%s source=%s output=%s",
        kind,
        data_date,
        os.path.basename(source),
        output_path,
    )
    return output_path
