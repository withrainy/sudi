# -*- coding: utf-8 -*-
"""YG-88 通报文字生成：读三张原始表 → 按需求规则拼通报正文。

规则（需求 3.1.2「通报文字生成」）：
1. 标题固定「【运营管理部—拼多多平台超5天未出库邮件量】」；
2. 合计取数据表 1（按省份）的「至今未取(30天内)_未取量」合计列；
3. 突出省份 / 地市 / 机构分别按「超 N 小时未取量」降序取前 10 / 11 / 9 名：
   - 省份名去掉省级后缀（江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆）；
   - 地市名保留全称（无锡市）；
   - 机构名去掉后面所有括号内容，前面拼上省、市（地市与省同名时不重复）；
4. 结尾固定督导话术。

本模块只做纯计算与文件读取（不登录、不发信），便于离线校验。
"""
from __future__ import annotations

import re

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.yg_88._const import (
    HEADER_ROW_KEYS,
    NAME_COLUMN_CANDIDATES,
    NOTICE_INDENT,
    NOTICE_RANK,
    NOTICE_TAIL,
    NOTICE_TITLE,
    NOTICE_TOTAL,
    PROVINCE_COLUMN_CANDIDATES,
    RANK_COLUMN,
    RANK_COLUMN_FALLBACKS,
    RANK_LIMITS,
    TOTAL_COLUMN,
    TOTAL_ROW_NAMES,
)

# 省级后缀（长后缀在前，避免「新疆维吾尔自治区」只去掉「自治区」）
_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
# 全角/半角括号及其内容（需求：机构名去掉后面所有括号内容）
_PARENS_RE = re.compile(r"[（(][^）)]*[）)]")


def short_province(name: str) -> str:
    """省公司名称 → 通报用简称：江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆。"""
    return _PROVINCE_SUFFIX_RE.sub("", (name or "").strip()).strip()


def strip_parentheses(name: str) -> str:
    """去掉所有括号及其内容：'东城区富贵园直投中心（收投）' → '东城区富贵园直投中心'。"""
    return _PARENS_RE.sub("", (name or "")).strip()


def org_label(province: str, name: str) -> str:
    """机构全称：机构名去括号内容后，前缀省公司名称。

    报表的「机构名称」列本身已带地市（如「广州市黄埔志诚直投中心」），
    故只补省；机构名已以省名开头时（如直辖市）不重复拼接。
    """
    clean = strip_parentheses(name)
    prov = (province or "").strip()
    if prov and not clean.startswith(prov):
        return prov + clean
    return clean


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _pick_column(headers: list[str], candidates: tuple[str, ...]) -> int:
    for name in candidates:
        if name in headers:
            return headers.index(name)
    raise ValueError(
        "报表缺少预期列 %r（实际表头：%s）" % (candidates, " / ".join(headers))
    )


def _open_table(path: str):
    """打开原始表并定位表头行，返回 (sheet, 表头列表, 数据行号列表)。"""
    sheet = XlsReader.open_sheet(path)
    for row in range(min(sheet.nrows, 12)):
        values = [_cell_text(sheet.cell_value(row, col)) for col in range(sheet.ncols)]
        if any(value in HEADER_ROW_KEYS for value in values):
            return sheet, values, list(range(row + 1, sheet.nrows))
    raise ValueError("未找到表头行（前 12 行无 %r）：%s" % (HEADER_ROW_KEYS, path))


def read_rank_rows(path: str, label: str) -> tuple[list[tuple[str, float]], float]:
    """读取某层级的数据行，返回 ([(显示名, 排序指标值)], 合计值)。

    合计值优先取「合计」行的「至今未取(30天内)_未取量」，缺失时按数据行求和。
    排序指标只保留大于 0 的行，按降序稳定排序。
    """
    sheet, headers, data_rows = _open_table(path)
    name_col = _pick_column(headers, NAME_COLUMN_CANDIDATES[label])
    rank_col = _pick_column(headers, RANK_COLUMN_FALLBACKS)
    total_col = _pick_column(headers, (TOTAL_COLUMN,))
    province_col = None
    if label == "机构":
        province_col = _pick_column(headers, PROVINCE_COLUMN_CANDIDATES)

    rows: list[tuple[str, float]] = []
    total_sum = 0.0
    total_value: float | None = None
    for row in data_rows:
        raw_name = _cell_text(sheet.cell_value(row, name_col))
        row_total = XlsReader.parse_number(sheet.cell_value(row, total_col))
        total_sum += row_total
        if raw_name in TOTAL_ROW_NAMES:
            total_value = row_total
            continue
        if not raw_name:
            continue
        if label == "省份":
            display = short_province(raw_name)
        elif label == "地市":
            display = raw_name
        else:
            display = org_label(
                _cell_text(sheet.cell_value(row, province_col)),
                raw_name,
            )
        value = XlsReader.parse_number(sheet.cell_value(row, rank_col))
        if value > 0:
            rows.append((display, value))
    rows.sort(key=lambda item: -item[1])
    return rows, (total_value if total_value is not None else total_sum)


def _format_number(value: float) -> str:
    return "%d" % int(round(value))


def _format_items(items: list[tuple[str, float]], limit: int) -> str:
    return "、".join(
        "%s（%s件）" % (name, _format_number(value)) for name, value in items[:limit]
    )


def build_notice(data_date: str, tables: dict[str, str]) -> str:
    """生成完整通报正文（多行，行内已含缩进）。

    Args:
        data_date: 数据日 yyyy-MM-dd（= 文件名里的 yyyyMMdd）。
        tables: {'省份'|'地市'|'机构': 文件路径}
    """
    _, total = read_rank_rows(tables["省份"], "省份")
    date_cn = XlsReader.format_date_cn(data_date.replace("-", ""))
    lines = [
        NOTICE_TITLE,
        NOTICE_INDENT
        + NOTICE_TOTAL.format(date_cn=date_cn, total=_format_number(total)),
    ]
    for label in ("省份", "地市", "机构"):
        path = tables.get(label)
        if not path:
            slog.warning("YG-88 缺少「按%s」表，通报跳过该段", label)
            continue
        items, _ = read_rank_rows(path, label)
        if not items:
            slog.warning("YG-88 「按%s」无大于 0 的未取量，通报跳过该段", label)
            continue
        lines.append(
            NOTICE_INDENT
            + NOTICE_RANK.format(
                label=label, items=_format_items(items, RANK_LIMITS[label])
            )
        )
    lines.append(NOTICE_INDENT + NOTICE_TAIL)
    return "\n".join(lines)


def summarize(tables: dict[str, str]) -> dict[str, str]:
    """通报口径摘要（供 outcome / 日志排查，不含正文）。"""
    _, total = read_rank_rows(tables["省份"], "省份")
    summary = {
        "total": _format_number(total),
        "total_column": TOTAL_COLUMN,
        "rank_column": RANK_COLUMN,
    }
    for label in ("省份", "地市", "机构"):
        path = tables.get(label)
        if path:
            items, _ = read_rank_rows(path, label)
            summary["%s_count" % label] = str(len(items[: RANK_LIMITS[label]]))
    return summary
