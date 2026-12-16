# -*- coding: utf-8 -*-
"""GN-35 报表加工：读取原始表 / 合并表7 / 生成结果表（纯读取计算，不登录不发信）。

原始表为新一代「机构量收分析表(个计)」导出 `.xls`，列：
省份编码 / 省份名称 / 一级行业 / 二级行业 / 三级行业 / 基础产品 / 产品 /
收寄业务量(件) / 业务收入(元) / 收费重量(kg)。

结果文件三个 sheet（需求 3.1.2「结果文件生成」）：
1. 快包：基础产品=国内快递包裹(11312)；
2. 电标：基础产品=国内电商标快(11510)；
3. 时效件：基础产品=国内即日(11111)/国内特快专递(11210)/国内标准快递(11610)，
   并删除 EMS集运专线 等五个产品。

每张 sheet 固定 32 个行标签（全国 + 31 省）与 3 组指标
（平均单价 / 日均量 / 日均收入，每组含当日、同比、当月、同比、年累计、同比）。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from decimal import Decimal, ROUND_HALF_UP
from typing import Mapping

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.gn_35._const import (
    COLUMN_GROUP_TITLES,
    GROUP_BASE_PRODUCT_CODES,
    GROUP_NAMES,
    MERGED_TABLE_KEYS,
    NATIONAL_NAME,
    PRICE_DIVISOR,
    PROVINCE_SHORT_NAMES,
    RAW_REQUIRED_HEADERS,
    RESULT_ROW_LABELS,
    SHEET_TITLE_TEMPLATE,
    SIJIAN_EXCLUDED_PRODUCT_NAMES,
    SUBHEADERS,
    TABLE_DAILY_CUR,
    TABLE_DAILY_PREV,
    TABLE_KEYS,
    TABLE_MONTH_CUR,
    TABLE_MONTH_PREV,
    TABLE_YEAR_CUR,
    TABLE_YEAR_PREV,
    TOTAL_ROW_NAMES,
    UNIT_WAN,
)

_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
_CODE_RE = re.compile(r"[（(](\d+)[)）]")
_PROVINCE_SET = frozenset(PROVINCE_SHORT_NAMES)
_GROUPS_BY_CODE: dict[str, tuple[str, ...]] = {}
for _group, _codes in GROUP_BASE_PRODUCT_CODES.items():
    for _code in _codes:
        _GROUPS_BY_CODE.setdefault(_code, ())
        _GROUPS_BY_CODE[_code] = _GROUPS_BY_CODE[_code] + (_group,)

_YOY_COLUMNS = frozenset({4, 6, 8, 10, 12, 14, 16, 18, 20})
_THIN = Side(style="thin", color="999999")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_CENTER = Alignment(horizontal="center", vertical="center")
_LEFT = Alignment(horizontal="left", vertical="center")


def _norm(value) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _parse_number(value) -> float:
    """原始表数字：可能是带千分位逗号的字符串；空值/'-' 按 0。"""
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = (
        str(value)
        .strip()
        .replace(",", "")
        .replace("，", "")
        .replace("%", "")
    )
    if not text or text == "-":
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def _round_half_up(value: float | None, digits: int) -> float | None:
    if value is None:
        return None
    quant = Decimal("1").scaleb(-digits)
    return float(
        Decimal(str(value)).quantize(quant, rounding=ROUND_HALF_UP)
    )


def _round2(value: float | None) -> float | None:
    return _round_half_up(value, 2)


def _round_ratio(value: float | None) -> float | None:
    """同比落盘为小数比值（样例单元格格式 0.00%，即保留两位百分数）。"""
    return _round_half_up(value, 4)


def _short_province(name: str) -> str:
    text = (name or "").strip()
    if not text:
        return ""
    if text in _PROVINCE_SET:
        return text
    short = _PROVINCE_SUFFIX_RE.sub("", text).strip()
    return short if short in _PROVINCE_SET else ""


def _base_product_code(text: str) -> str:
    match = _CODE_RE.search(str(text or ""))
    return match.group(1) if match else ""


def _product_name(text: str) -> str:
    return _CODE_RE.sub("", str(text or "")).strip()


def _find_header_row(sheet, path: str = "") -> tuple[int, list[str]]:
    required = tuple(_norm(name) for name in RAW_REQUIRED_HEADERS)
    for row in range(min(sheet.nrows, 30)):
        headers = [
            _cell_text(sheet.cell_value(row, col))
            for col in range(sheet.ncols)
        ]
        normalized = [_norm(value) for value in headers]
        if all(name in normalized for name in required):
            return row, headers
    raise ValueError(
        "GN-35 原始表未找到预期表头（%s）：%s"
        % ("/".join(RAW_REQUIRED_HEADERS), path)
    )


def _column_index(headers: list[str], name: str) -> int:
    normalized = [_norm(value) for value in headers]
    target = _norm(name)
    try:
        return normalized.index(target)
    except ValueError as exc:
        raise ValueError(
            "GN-35 原始表缺少列 %s（实际表头：%s）"
            % (name, " / ".join(headers))
        ) from exc


def validate_raw_table(path: str) -> bool:
    """校验原始表可读且含预期表头（登录页 HTML / 错表不算有效）。"""
    if not path or not os.path.isfile(path):
        return False
    try:
        sheet = XlsReader.open_sheet(path)
        _find_header_row(sheet, path)
    except Exception as exc:  # noqa: BLE001
        slog.warning("GN-35 原始表结构校验失败 %s：%s", path, exc)
        return False
    return True


def _empty_group_totals() -> dict[str, list[float]]:
    return {province: [0.0, 0.0] for province in PROVINCE_SHORT_NAMES}


def _empty_totals() -> dict[str, dict[str, list[float]]]:
    return {group: _empty_group_totals() for group in GROUP_NAMES}


def read_raw_totals(path: str) -> dict[str, dict[str, list[float]]]:
    """读取一张原始表，按结果 sheet 分组与省份汇总 (收寄业务量, 业务收入)。"""
    sheet = XlsReader.open_sheet(path)
    header_row, headers = _find_header_row(sheet, path)
    idx_province = _column_index(headers, "省份名称")
    idx_base_product = _column_index(headers, "基础产品")
    idx_product = _column_index(headers, "产品")
    idx_volume = _column_index(headers, "收寄业务量(件)")
    idx_revenue = _column_index(headers, "业务收入(元)")

    totals = _empty_totals()
    for row in range(header_row + 1, sheet.nrows):
        province_raw = _cell_text(sheet.cell_value(row, idx_province))
        if not province_raw or province_raw in TOTAL_ROW_NAMES:
            continue
        province = _short_province(province_raw)
        if not province:
            continue
        code = _base_product_code(
            _cell_text(sheet.cell_value(row, idx_base_product))
        )
        groups = _GROUPS_BY_CODE.get(code)
        if not groups:
            continue
        product_name = _product_name(
            _cell_text(sheet.cell_value(row, idx_product))
        )
        volume = _parse_number(sheet.cell_value(row, idx_volume))
        revenue = _parse_number(sheet.cell_value(row, idx_revenue))
        for group in groups:
            if (
                group == "时效件"
                and product_name in SIJIAN_EXCLUDED_PRODUCT_NAMES
            ):
                continue
            bucket = totals[group][province]
            bucket[0] += volume
            bucket[1] += revenue
    return totals


def _load_totals(
    table_paths: Mapping[str, str],
) -> dict[str, dict[str, dict[str, list[float]]]]:
    """读取六张原始表（1 月无年表时 year_cur/year_prev 缺失按空表处理）。"""
    loaded: dict[str, dict[str, dict[str, list[float]]]] = {}
    optional = {TABLE_YEAR_CUR, TABLE_YEAR_PREV}
    for key in TABLE_KEYS:
        path = (table_paths or {}).get(key)
        if path and os.path.isfile(path):
            loaded[key] = read_raw_totals(path)
            continue
        if key in optional:
            loaded[key] = _empty_totals()
            continue
        raise FileNotFoundError("GN-35 缺少原始表 %s：%s" % (key, path))
    return loaded


def _with_national(
    totals: dict[str, dict[str, list[float]]],
) -> dict[str, dict[str, tuple[float, float]]]:
    """补充全国行（各省求和），返回 {sheet分组: {行标签: (业务量, 收入)}}。"""
    out: dict[str, dict[str, tuple[float, float]]] = {}
    for group in GROUP_NAMES:
        provinces = totals[group]
        rows: dict[str, tuple[float, float]] = {}
        total_volume = 0.0
        total_revenue = 0.0
        for province in PROVINCE_SHORT_NAMES:
            volume, revenue = provinces[province]
            rows[province] = (volume, revenue)
            total_volume += volume
            total_revenue += revenue
        rows[NATIONAL_NAME] = (total_volume, total_revenue)
        out[group] = rows
    return out


def _yoy(current: float | None, previous: float | None) -> float | None:
    if current is None or previous is None or previous == 0:
        return None
    return current / previous - 1.0


def _unit_price(volume: float, revenue: float) -> float | None:
    if volume <= 0:
        return None
    return revenue / volume / PRICE_DIVISOR


def _build_metrics(
    data_date: str,
    loaded: Mapping[str, Mapping[str, Mapping[str, list[float]]]],
) -> dict[str, dict[str, list[float | None]]]:
    """计算三张结果 sheet 每行 18 个指标（列 C~T）。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    days_month = day.day
    days_year = day.timetuple().tm_yday

    tables = {
        key: _with_national(loaded[key]) for key in TABLE_KEYS
    }
    result: dict[str, dict[str, list[float | None]]] = {}
    for group in GROUP_NAMES:
        group_rows: dict[str, list[float | None]] = {}
        for label in RESULT_ROW_LABELS:
            daily_vol, daily_rev = tables[TABLE_DAILY_CUR][group][label]
            prev_daily_vol, prev_daily_rev = tables[TABLE_DAILY_PREV][group][label]
            month_vol, month_rev = tables[TABLE_MONTH_CUR][group][label]
            prev_month_vol, prev_month_rev = tables[TABLE_MONTH_PREV][group][label]
            year_vol, year_rev = tables[TABLE_YEAR_CUR][group][label]
            prev_year_vol, prev_year_rev = tables[TABLE_YEAR_PREV][group][label]

            total_vol = year_vol + month_vol
            total_rev = year_rev + month_rev
            prev_total_vol = prev_year_vol + prev_month_vol
            prev_total_rev = prev_year_rev + prev_month_rev

            price_daily = _unit_price(daily_vol, daily_rev)
            price_prev_daily = _unit_price(prev_daily_vol, prev_daily_rev)
            price_month = _unit_price(month_vol, month_rev)
            price_prev_month = _unit_price(prev_month_vol, prev_month_rev)
            price_year = _unit_price(total_vol, total_rev)
            price_prev_year = _unit_price(prev_total_vol, prev_total_rev)

            values: list[float | None] = [
                _round2(price_daily),
                _round_ratio(_yoy(price_daily, price_prev_daily)),
                _round2(price_month),
                _round_ratio(_yoy(price_month, price_prev_month)),
                _round2(price_year),
                _round_ratio(_yoy(price_year, price_prev_year)),
                _round2(daily_vol / UNIT_WAN),
                _round_ratio(_yoy(daily_vol, prev_daily_vol)),
                _round2(month_vol / days_month / UNIT_WAN),
                _round_ratio(_yoy(month_vol, prev_month_vol)),
                _round2(total_vol / days_year / UNIT_WAN),
                _round_ratio(_yoy(total_vol, prev_total_vol)),
                _round2(daily_rev / UNIT_WAN),
                _round_ratio(_yoy(daily_rev, prev_daily_rev)),
                _round2(month_rev / days_month / UNIT_WAN),
                _round_ratio(_yoy(month_rev, prev_month_rev)),
                _round2(total_rev / days_year / UNIT_WAN),
                _round_ratio(_yoy(total_rev, prev_total_rev)),
            ]
            group_rows[label] = values
        result[group] = group_rows
    return result


def _date_title_cn(data_date: str) -> str:
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    return "%d年%d月%d日" % (day.year, day.month, day.day)


def _write_result_sheet(ws, group: str, data_date: str, rows) -> None:
    ws.cell(row=1, column=2, value=SHEET_TITLE_TEMPLATE.format(
        date_cn=_date_title_cn(data_date), group=group))
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=20)
    ws.cell(row=1, column=2).font = Font(bold=True, size=14)
    ws.cell(row=1, column=2).alignment = _CENTER
    ws.row_dimensions[1].height = 26

    ws.cell(row=2, column=2, value="机构")
    ws.merge_cells(start_row=2, start_column=2, end_row=3, end_column=2)
    for index, title in enumerate(COLUMN_GROUP_TITLES):
        start_col = 3 + index * 6
        ws.cell(row=2, column=start_col, value=title)
        ws.merge_cells(
            start_row=2,
            start_column=start_col,
            end_row=2,
            end_column=start_col + 5,
        )
    for start_col in (3, 9, 15):
        for offset, label in enumerate(SUBHEADERS):
            ws.cell(row=3, column=start_col + offset, value=label)

    for row_index, label in enumerate(RESULT_ROW_LABELS, start=4):
        ws.cell(row=row_index, column=2, value=label).alignment = _CENTER
        values = rows.get(label) or []
        for offset, value in enumerate(values):
            cell = ws.cell(row=row_index, column=3 + offset)
            if value is not None:
                cell.value = value
            cell.number_format = (
                "0.00%" if (3 + offset) in _YOY_COLUMNS else "0.00"
            )
            cell.alignment = _CENTER

    for row in range(1, 4 + len(RESULT_ROW_LABELS)):
        for col in range(2, 21):
            cell = ws.cell(row=row, column=col)
            cell.border = _BORDER
            if row >= 2 and (row <= 3 or col == 2):
                cell.alignment = _CENTER
                if row <= 3:
                    cell.font = Font(bold=True)

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 10
    for col in range(3, 21):
        ws.column_dimensions[get_column_letter(col)].width = 11
    ws.freeze_panes = "C4"


def build_result_workbook(
    data_date: str,
    table_paths: Mapping[str, str],
    output_path: str,
) -> dict[str, object]:
    """生成结果文件（快包 / 电标 / 时效件），返回摘要。"""
    loaded = _load_totals(table_paths)
    metrics = _build_metrics(data_date, loaded)

    wb = Workbook()
    default = wb.active
    wb.remove(default)
    for index, group in enumerate(GROUP_NAMES):
        ws = wb.create_sheet(title=group)
        _write_result_sheet(ws, group, data_date, metrics[group])

    parent = os.path.dirname(output_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    wb.save(output_path)
    slog.info(
        "GN-35 结果文件已生成：%s（三张 sheet，每张 %d 行）",
        output_path,
        len(RESULT_ROW_LABELS),
    )
    return {
        "output_path": output_path,
        "sheet_names": list(GROUP_NAMES),
        "row_count": len(RESULT_ROW_LABELS),
    }


def _safe_sheet_title(value: str) -> str:
    text = re.sub(r"[\\/*?:\[\]]", "", str(value or "").strip())
    return (text or "Sheet")[:31]


def _copy_raw_sheet(ws, source_path: str) -> None:
    sheet = XlsReader.open_sheet(source_path)
    for row in range(sheet.nrows):
        for col in range(sheet.ncols):
            value = sheet.cell_value(row, col)
            if value in ("", None):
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
            except Exception:  # noqa: BLE001
                continue


def build_merged_workbook(
    table_paths: Mapping[str, str],
    output_path: str,
) -> dict[str, object]:
    """将表1/3/5 合并为表7《机构量收分析表.xlsx》，sheet 名为原文件名（去扩展名）。"""
    wb = Workbook()
    wb.remove(wb.active)
    sheet_names: list[str] = []
    used: set[str] = set()
    for key in MERGED_TABLE_KEYS:
        path = (table_paths or {}).get(key)
        if not path or not os.path.isfile(path):
            # 1 月无表5；缺失的可选年表跳过
            if key == TABLE_YEAR_CUR:
                continue
            raise FileNotFoundError("GN-35 表7 缺少原始表 %s：%s" % (key, path))
        stem = os.path.splitext(os.path.basename(path))[0]
        title = _safe_sheet_title(stem)
        base_title = title
        suffix = 2
        while title in used:
            title = _safe_sheet_title(
                "%s_%d" % (base_title[:28], suffix)
            )
            suffix += 1
        used.add(title)
        ws = wb.create_sheet(title=title)
        _copy_raw_sheet(ws, path)
        sheet_names.append(title)
    if not sheet_names:
        raise ValueError("GN-35 表7 无可用原始表")
    parent = os.path.dirname(output_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    wb.save(output_path)
    slog.info("GN-35 表7 合并文件已生成：%s sheets=%s", output_path, sheet_names)
    return {"output_path": output_path, "sheet_names": sheet_names}
