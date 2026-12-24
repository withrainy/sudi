# -*- coding: utf-8 -*-
"""YG-98 两张原始表读取、结果工作簿生成与通报文字（纯计算，不登录不发信）。

原始表字段：省份名称 / 地市名称 / 县市名称 / 投递部代码 / 投递部名称 /
核心范围 / 生产天数 / 勾挑核对天数 / 勾挑核对操作率(%) / 平衡合拢天数 /
平衡合拢操作率(%) / 合计天数 / 合计操作率(%)。

关键口径（需求 3.1.2）：

* 不合格生产机构 = 「合计操作率(%)」列 < 100%；
* 生产机构数 = 数据表1 按省份统计的数据行数；
* 环比(个) = 当日不合格数 - 前一日不合格数，前一日数据来自数据表2（t-2）；
* 结果文件固定 31 个省份，按不合格生产机构数降序，相同值按行政区划顺序；
* 通报第二部分：不合格机构数 >= 4 的省份（需求样例包含内蒙古 4 个）；
* 通报第三部分：数据表1 按省份+地市分组，不合格数 >= 2 的地市；
* 通报第四部分：连续 2 天未落实平衡合拢操作的问题机构，取前 4 个
  （按省份行政区划顺序，多余的用“等”省略）；以及昨日 100% 落实平衡合拢
  的省份、重点问题省份。

数据表2 兼容两种导出：单日 t-2（正常下载）以及 t-2 至 t-1 的两日区间
（参考文档目录里的样例文件即为此形态）。两日区间时根据数据表1（t-1 单日）
反推出 t-2 当天的不合格机构，保证“前一日”口径正确。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Any, Iterable, Mapping, Sequence

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.yg_98._const import (
    CONTINUOUS_INSTITUTION_LIMIT,
    FOCUS_CITY_MIN_COUNT,
    FOCUS_PROVINCE_MIN_COUNT,
    NOTICE_CHANGE_DOWN,
    NOTICE_CHANGE_FLAT,
    NOTICE_CHANGE_UP,
    NOTICE_EMPTY,
    NOTICE_PART1_TEMPLATE,
    NOTICE_PART2_PREFIX,
    NOTICE_PART3_PREFIX,
    NOTICE_PART4_PREFIX,
    NOTICE_PART4_TAIL,
    NOTICE_PART4_ZERO_SUFFIX,
    PROVINCES,
    RESULT_HEADERS,
    RESULT_TEMPLATE_NAME,
    RESULT_TITLE_PREFIX,
    RESULT_TITLE_TEMPLATE,
    TABLE_KINDS,
    TABLE_T1,
    TABLE_T2,
    TOTAL_ROW_LABEL,
    TOTAL_ROW_NAMES,
    UNQUALIFIED_RATE_THRESHOLD,
)
from sudi_rpa.scenarios.yg_98._disk import (
    normalize_data_date,
    stats_date,
    table_query_date,
)

# 省级后缀（长后缀在前，避免「新疆维吾尔自治区」只去掉「自治区」）
_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
# 全角/半角括号及其内容（机构名去掉「（收投）」「(三合一)」等后缀）
_PARENS_RE = re.compile(r"[（(][^）)]*[）)]")

_ADMIN_INDEX = {
    short: index for index, short in enumerate(
        (re.sub(
            r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$",
            "",
            full,
        ) for full in PROVINCES)
    )
}


# ---------------------------------------------------------------------------
# 名称 / 数值 / 日期显示
# ---------------------------------------------------------------------------

def short_province(name: str) -> str:
    """省份名简称：江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆。"""
    return _PROVINCE_SUFFIX_RE.sub("", (name or "").strip()).strip()


def strip_parentheses(name: str) -> str:
    """去掉机构名中的括号及其内容。"""
    return _PARENS_RE.sub("", (name or "")).strip()


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).lstrip("\ufeff").strip()


def _norm(value) -> str:
    """表头归一化：去空白、全角括号/百分号转半角。"""
    text = _cell_text(value)
    text = (
        text.replace("（", "(")
        .replace("）", ")")
        .replace("％", "%")
    )
    return re.sub(r"\s+", "", text)


def _to_number(value) -> float:
    if value is None or value == "" or value == "-":
        return 0.0
    if isinstance(value, bool):
        return float(int(value))
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("%", "")
    if text in ("", "-", "—", "--"):
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def _format_qty(value) -> str:
    number = float(value)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    return ("%.2f" % number).rstrip("0").rstrip(".")


def _month_day(date_text: str) -> str:
    day = dt.date.fromisoformat(normalize_data_date(date_text))
    return "%d月%d日" % (day.month, day.day)


def _date_cn(date_text: str) -> str:
    day = dt.date.fromisoformat(normalize_data_date(date_text))
    return "%d年%d月%d日" % (day.year, day.month, day.day)


month_day = _month_day
date_cn = _date_cn


def _admin_position(province: str) -> int:
    short = short_province(province)
    return _ADMIN_INDEX.get(short, len(_ADMIN_INDEX))


def city_label(province: str, city: str) -> str:
    """地市显示名：省份简称 + 地市名称；地市已带省名时不重复。"""
    prov = short_province(province)
    city_text = (city or "").strip()
    if not prov:
        return city_text
    if not city_text:
        return prov
    if (
        city_text.startswith(prov)
        or city_text.startswith((province or "").strip())
    ):
        return city_text
    return prov + city_text


def org_label(province: str, name: str) -> str:
    """机构显示名：去括号后补省份全称；机构名已以省份开头时不重复。"""
    clean = strip_parentheses(name)
    if not clean:
        return ""
    prov = (province or "").strip()
    if not prov:
        return clean
    short = short_province(prov)
    if clean.startswith(prov) or (short and clean.startswith(short)):
        return clean
    return prov + clean


# ---------------------------------------------------------------------------
# 原始表读取
# ---------------------------------------------------------------------------

@dataclass
class OperationRow:
    province: str
    city: str
    county: str
    org_code: str
    org_name: str
    core: str
    production_days: float
    check_days: float
    check_rate: float
    balance_days: float
    balance_rate: float
    total_days: float
    total_rate: float

    @property
    def is_unqualified(self) -> bool:
        return bool(self.total_rate < UNQUALIFIED_RATE_THRESHOLD)

    @property
    def province_short(self) -> str:
        return short_province(self.province)


@dataclass
class ParsedTable:
    kind: str
    rows: list[OperationRow]
    period_start: str
    period_end: str
    headers: list[str]
    reasons: list[str]

    @property
    def is_range(self) -> bool:
        return bool(
            self.period_start
            and self.period_end
            and self.period_end > self.period_start
        )


def _read_cell(sheet, row: int, col: int):
    """读取单元格的快速路径（openpyxl 适配器直接查 _cells）。"""
    ws = getattr(sheet, "_ws", None)
    if ws is None:
        return sheet.cell_value(row, col)
    cell = ws._cells.get((row + 1, col + 1))
    if cell is None:
        return ""
    value = cell.value
    return "" if value is None else value


# 字段 -> (候选表头, 是否必需)
_COLUMN_SPECS: tuple[tuple[str, tuple[str, ...], bool], ...] = (
    ("province", ("省份名称", "省份"), True),
    ("city", ("地市名称", "地市"), True),
    ("county", ("县市名称", "县市", "区县名称", "区县"), False),
    ("org_code", ("投递部代码", "机构代码"), False),
    ("org_name", ("投递部名称", "机构名称"), True),
    ("core", ("核心范围",), False),
    ("production_days", ("生产天数",), True),
    ("check_days", ("勾挑核对天数",), True),
    ("check_rate", ("勾挑核对操作率(%)", "勾挑核对操作率"), False),
    ("balance_days", ("平衡合拢天数",), True),
    ("balance_rate", ("平衡合拢操作率(%)", "平衡合拢操作率"), False),
    ("total_days", ("合计天数",), True),
    ("total_rate", ("合计操作率(%)", "合计操作率"), True),
)

_DATE_RANGE_RE = re.compile(
    r"统计日期\s*[：:]\s*"
    r"(\d{4}[-/]\d{1,2}[-/]\d{1,2})\s*(?:至|~|～|—|–|-)\s*"
    r"(\d{4}[-/]\d{1,2}[-/]\d{1,2})"
)


def _iso_loose(text: str) -> str:
    year, month, day = re.split(r"[-/]", text.strip())
    return dt.date(int(year), int(month), int(day)).isoformat()


def _extract_period(sheet) -> tuple[str, str]:
    for row in range(min(sheet.nrows, 15)):
        text = " ".join(
            _cell_text(_read_cell(sheet, row, col))
            for col in range(min(sheet.ncols, 4))
        )
        matched = _DATE_RANGE_RE.search(text)
        if matched:
            return (
                _iso_loose(matched.group(1)),
                _iso_loose(matched.group(2)),
            )
    return "", ""


def _match_columns(headers: Sequence[str]) -> tuple[dict[str, int], list[str]]:
    normalized = [_norm(value) for value in headers]
    picked: dict[str, int] = {}
    missing: list[str] = []
    for field_name, candidates, required in _COLUMN_SPECS:
        idx: int | None = None
        for candidate in candidates:
            target = _norm(candidate)
            if target in normalized:
                idx = normalized.index(target)
                break
        if idx is None:
            for index, header in enumerate(normalized):
                for candidate in candidates:
                    target = _norm(candidate)
                    if target and target in header:
                        idx = index
                        break
                if idx is not None:
                    break
        if idx is not None:
            picked[field_name] = idx
        elif required:
            missing.append(candidates[0])
    return picked, missing


def _find_header(
    sheet, label: str, path: str
) -> tuple[int, list[str], dict[str, int]]:
    for row in range(min(sheet.nrows, 30)):
        headers = [
            _cell_text(_read_cell(sheet, row, col))
            for col in range(sheet.ncols)
        ]
        columns, missing = _match_columns(headers)
        if not missing:
            return row, headers, columns
    raise ValueError(
        "YG-98 %s表未找到完整表头行：%s" % (label, path or "?")
    )


def _parse_table_uncached(path: str, kind: str) -> ParsedTable:
    if not path or not os.path.isfile(path):
        return ParsedTable(kind, [], "", "", [], ["文件不存在：%s" % path])
    if not is_valid_download_file(path):
        return ParsedTable(
            kind, [], "", "", [], ["不是有效的 Excel 下载文件：%s" % path]
        )
    try:
        sheet = XlsReader.open_sheet(path)
    except Exception as exc:  # noqa: BLE001
        return ParsedTable(kind, [], "", "", [], ["无法读取：%s" % exc])
    label = "t-1" if kind == TABLE_T1 else "t-2"
    try:
        header_row, headers, columns = _find_header(sheet, label, path)
    except ValueError as exc:
        return ParsedTable(kind, [], "", "", [], [str(exc)])

    period_start, period_end = _extract_period(sheet)
    reasons: list[str] = []
    if not period_start or not period_end:
        reasons.append("未找到统计日期（统计条件行）")

    def value(row: int, field_name: str):
        idx = columns.get(field_name)
        if idx is None:
            return ""
        return _read_cell(sheet, row, idx)

    rows: list[OperationRow] = []
    bad_rows = 0
    unknown_provinces: set[str] = set()
    known = {short_province(full) for full in PROVINCES}
    for row in range(header_row + 1, sheet.nrows):
        province = _cell_text(value(row, "province"))
        if not province:
            continue
        if province in TOTAL_ROW_NAMES:
            continue
        org_name = _cell_text(value(row, "org_name"))
        org_code = _cell_text(value(row, "org_code"))
        if not org_name:
            bad_rows += 1
            continue
        short = short_province(province)
        if short not in known:
            unknown_provinces.add(province)
        rows.append(
            OperationRow(
                province=province,
                city=_cell_text(value(row, "city")),
                county=_cell_text(value(row, "county")),
                org_code=org_code,
                org_name=org_name,
                core=_cell_text(value(row, "core")),
                production_days=_to_number(value(row, "production_days")),
                check_days=_to_number(value(row, "check_days")),
                check_rate=_to_number(value(row, "check_rate")),
                balance_days=_to_number(value(row, "balance_days")),
                balance_rate=_to_number(value(row, "balance_rate")),
                total_days=_to_number(value(row, "total_days")),
                total_rate=_to_number(value(row, "total_rate")),
            )
        )

    if not rows:
        reasons.append("没有数据行")
    if bad_rows:
        reasons.append("存在 %d 行缺少投递部名称" % bad_rows)
    if unknown_provinces:
        reasons.append(
            "存在未知省份：%s" % "、".join(sorted(unknown_provinces)[:5])
        )
    if period_start and period_end and period_start > period_end:
        reasons.append(
            "统计日期起止顺序错误：%s 至 %s" % (period_start, period_end)
        )
    return ParsedTable(
        kind=kind,
        rows=rows,
        period_start=period_start,
        period_end=period_end,
        headers=headers,
        reasons=reasons,
    )


_PARSE_CACHE: dict[
    tuple[str, str], tuple[tuple[int, int], ParsedTable]
] = {}
_PARSE_CACHE_MAX = 16


def _parse_table(path: str, kind: str) -> ParsedTable:
    try:
        stat = os.stat(path)
        meta = (int(stat.st_mtime_ns), int(stat.st_size))
    except OSError:
        return ParsedTable(kind, [], "", "", [], ["文件不存在：%s" % path])
    key = (os.path.abspath(path), kind)
    cached = _PARSE_CACHE.get(key)
    if cached is not None and cached[0] == meta:
        return cached[1]
    parsed = _parse_table_uncached(path, kind)
    if len(_PARSE_CACHE) >= _PARSE_CACHE_MAX:
        _PARSE_CACHE.clear()
    _PARSE_CACHE[key] = (meta, parsed)
    return parsed


def validate_raw_table(
    path: str, kind: str, data_date: str | None = None
) -> list[str]:
    """校验原始表是否可读、表头完整、统计日期是否符合预期。空列表=有效。"""
    if kind not in TABLE_KINDS:
        return ["未知原始表类型：%r" % (kind,)]
    parsed = _parse_table(path, kind)
    reasons = list(parsed.reasons)
    if data_date and parsed.period_start and parsed.period_end:
        expected = table_query_date(data_date, kind)
        if kind == TABLE_T1:
            if not (
                parsed.period_start == expected
                and parsed.period_end == expected
            ):
                reasons.append(
                    "统计日期不符：期望 %s 单日，文件为 %s 至 %s"
                    % (expected, parsed.period_start, parsed.period_end)
                )
        else:
            next_day = stats_date(data_date)
            single_ok = (
                parsed.period_start == expected
                and parsed.period_end == expected
            )
            range_ok = (
                parsed.period_start == expected
                and parsed.period_end == next_day
            )
            if not (single_ok or range_ok):
                reasons.append(
                    "统计日期不符：期望 %s 单日，或 %s 至 %s；文件为 %s 至 %s"
                    % (
                        expected,
                        expected,
                        next_day,
                        parsed.period_start,
                        parsed.period_end,
                    )
                )
    return reasons


def is_valid_raw_table(
    path: str, kind: str, data_date: str | None = None
) -> bool:
    return not validate_raw_table(path, kind, data_date)


def read_operation_rows(path: str, kind: str) -> list[OperationRow]:
    parsed = _parse_table(path, kind)
    if parsed.reasons:
        raise ValueError(
            "YG-98 原始表 %s 无效：%s" % (kind, "；".join(parsed.reasons))
        )
    return list(parsed.rows)


def read_t1_table(path: str) -> list[OperationRow]:
    """读取数据表1（t-1 明细表）。"""
    return read_operation_rows(path, TABLE_T1)


def read_t2_table(path: str) -> list[OperationRow]:
    """读取数据表2（t-2 明细表）。"""
    return read_operation_rows(path, TABLE_T2)


def read_operation_table(path: str, kind: str | None = None) -> list[OperationRow]:
    """按表类别读取原始明细（未指定 kind 时按文件名里的 t-1/t-2 判断）。"""
    if kind is None:
        name = os.path.basename(path or "")
        kind = TABLE_T2 if "t-2" in name else TABLE_T1
    return read_operation_rows(path, kind)


def table_period(path: str, kind: str) -> tuple[str, str]:
    parsed = _parse_table(path, kind)
    return parsed.period_start, parsed.period_end


# ---------------------------------------------------------------------------
# 结果计算
# ---------------------------------------------------------------------------

def _row_key(row: OperationRow):
    if row.org_code:
        return ("code", row.org_code)
    return (
        "name",
        short_province(row.province),
        row.city,
        row.org_name,
    )


@dataclass
class ResultRow:
    province: str          # 省份简称
    full_province: str     # 省份全称
    production_count: int
    unqualified_count: int
    previous_unqualified_count: int

    @property
    def current(self) -> int:
        return self.unqualified_count

    @property
    def previous(self) -> int:
        return self.previous_unqualified_count

    @property
    def diff(self) -> int:
        return self.unqualified_count - self.previous_unqualified_count

    @property
    def ratio(self) -> float:
        if not self.production_count:
            return 0.0
        return self.unqualified_count / float(self.production_count)


def _unqualified_counts(rows: Iterable[OperationRow]) -> Counter:
    counter: Counter = Counter()
    for row in rows:
        if row.is_unqualified:
            counter[short_province(row.province)] += 1
    return counter


def infer_range_previous_bad(
    t1_rows: Sequence[OperationRow], t2_rows: Sequence[OperationRow]
) -> tuple[Counter, set]:
    """数据表2 为 t-2 至 t-1 两日区间时，反推 t-2 当天的不合格机构。

    每天每个生产机构应有「勾挑核对」与「平衡合拢」两项操作，
    区间表的总天数（合计天数）与单日数据表1 的差值即前一日缺失的核对项。
    返回 (按省份简称计数, 不合格机构 key 集合)。
    """
    t1_by_key = {_row_key(row): row for row in t1_rows}
    previous_keys: set = set()
    counts: Counter = Counter()
    for row in t2_rows:
        key = _row_key(row)
        matched = t1_by_key.get(key)
        missing_range = (
            (row.production_days - row.check_days)
            + (row.production_days - row.balance_days)
        )
        missing_t1 = 0.0
        if matched is not None:
            missing_t1 = (
                (matched.production_days - matched.check_days)
                + (matched.production_days - matched.balance_days)
            )
        if missing_range - missing_t1 > 1e-9 and key not in previous_keys:
            previous_keys.add(key)
            counts[short_province(row.province)] += 1
    return counts, previous_keys


def previous_bad_keys(t2_rows: Sequence[OperationRow]) -> set:
    return {_row_key(row) for row in t2_rows if row.is_unqualified}


def compute_result_rows(
    t1_rows: Iterable[OperationRow],
    t2_rows: Iterable[OperationRow],
    *,
    previous_unqualified_counts: Mapping[str, int] | None = None,
) -> list[ResultRow]:
    """汇总 31 省结果行，按不合格数降序、同值按行政区划顺序稳定排序。"""
    t1_list = list(t1_rows)
    t2_list = list(t2_rows)
    production: Counter = Counter()
    current: Counter = Counter()
    for row in t1_list:
        short = short_province(row.province)
        production[short] += 1
        if row.is_unqualified:
            current[short] += 1
    if previous_unqualified_counts is None:
        previous = _unqualified_counts(t2_list)
    else:
        previous = Counter()
        for key, value in previous_unqualified_counts.items():
            previous[short_province(str(key))] += int(value)

    rows: list[ResultRow] = []
    for full in PROVINCES:
        short = short_province(full)
        rows.append(
            ResultRow(
                province=short,
                full_province=full,
                production_count=int(production.get(short, 0)),
                unqualified_count=int(current.get(short, 0)),
                previous_unqualified_count=int(previous.get(short, 0)),
            )
        )
    # 不合格数降序；同值保持 PROVINCES 的行政区划顺序。
    rows.sort(key=lambda item: -item.unqualified_count)
    return rows


# ---------------------------------------------------------------------------
# 通报文字
# ---------------------------------------------------------------------------

@dataclass
class NoticeParts:
    part1: str
    part2: str
    part3: str
    part4: str

    @property
    def notice_text(self) -> str:
        return "".join([self.part1, self.part2, self.part3, self.part4])


def _focus_province_rows(result_rows: Sequence[ResultRow]) -> list[ResultRow]:
    return [
        row
        for row in result_rows
        if row.unqualified_count >= FOCUS_PROVINCE_MIN_COUNT
    ]


def _focus_city_items(
    t1_rows: Iterable[OperationRow],
) -> list[tuple[str, int]]:
    counts: Counter = Counter()
    for row in t1_rows:
        if not row.is_unqualified:
            continue
        counts[(short_province(row.province), (row.city or "").strip())] += 1
    items = [
        (province, city, count)
        for (province, city), count in counts.items()
        if count >= FOCUS_CITY_MIN_COUNT and city
    ]
    # 数量降序；相同数量按地市名称排序；再按省份行政顺序稳定兜底。
    items.sort(
        key=lambda item: (
            -item[2],
            item[1],
            _ADMIN_INDEX.get(item[0], len(_ADMIN_INDEX)),
        )
    )
    out: list[tuple[str, int]] = []
    for province, city, count in items:
        out.append((city_label(province, city), count))
    return out


def _zero_balance_provinces(t1_rows: Iterable[OperationRow]) -> list[str]:
    """数据表1 中所有机构的勾挑核对天数、平衡合拢天数均 >0 的省份。"""
    by_province: dict[str, list[OperationRow]] = defaultdict(list)
    for row in t1_rows:
        by_province[short_province(row.province)].append(row)
    out: list[str] = []
    for full in PROVINCES:
        short = short_province(full)
        rows = by_province.get(short)
        if not rows:
            continue
        if all(
            row.check_days > 0 and row.balance_days > 0 for row in rows
        ):
            out.append(short)
    return out


def _continuous_institution_names(
    t1_rows: Iterable[OperationRow], prev_keys: set
) -> list[str]:
    """连续 2 天不合格（t1 与 t-2 当日均未落实）的问题机构显示名。"""
    seen: set = set()
    picked: list[OperationRow] = []
    for row in t1_rows:
        key = _row_key(row)
        if key in seen:
            continue
        if row.is_unqualified and key in prev_keys:
            seen.add(key)
            picked.append(row)
    picked.sort(
        key=lambda row: (
            _admin_position(row.province),
            row.city,
            row.org_name,
        )
    )
    return [org_label(row.province, row.org_name) for row in picked]


def _format_institution_text(names: Sequence[str]) -> str:
    if not names:
        return NOTICE_EMPTY + "。"
    shown = list(names[:CONTINUOUS_INSTITUTION_LIMIT])
    text = "、".join(shown)
    if len(names) > len(shown):
        text += "等"
    return text + "。"


def compose_notice(
    data_date: str,
    result_rows: Sequence[ResultRow],
    t1_rows: Iterable[OperationRow],
    *,
    notice_date: str | None = None,
    previous_bad_keys: set | None = None,
) -> NoticeParts:
    """拼四段通报文字（不含任何异常预警内容）。"""
    t1_list = list(t1_rows)
    total_current = sum(row.unqualified_count for row in result_rows)
    total_previous = sum(
        row.previous_unqualified_count for row in result_rows
    )
    diff = total_current - total_previous
    if diff < 0:
        change_desc = NOTICE_CHANGE_DOWN
    elif diff > 0:
        change_desc = NOTICE_CHANGE_UP
    else:
        change_desc = NOTICE_CHANGE_FLAT
    show_date = notice_date or stats_date(data_date)
    part1 = NOTICE_PART1_TEMPLATE.format(
        date_cn=_month_day(show_date),
        total=_format_qty(total_current),
        change_desc=change_desc,
        change_abs=_format_qty(abs(diff)),
    )

    focus_rows = _focus_province_rows(result_rows)
    province_text = "、".join(
        "%s%s个" % (row.province, _format_qty(row.unqualified_count))
        for row in focus_rows
    ) or NOTICE_EMPTY
    part2 = NOTICE_PART2_PREFIX + province_text + "。"

    city_items = _focus_city_items(t1_list)
    city_text = "、".join(
        "%s%s个" % (name, _format_qty(count)) for name, count in city_items
    ) or NOTICE_EMPTY
    part3 = NOTICE_PART3_PREFIX + city_text

    names = (
        _continuous_institution_names(t1_list, previous_bad_keys)
        if previous_bad_keys is not None
        else []
    )
    inst_text = _format_institution_text(names)
    zero_text = "、".join(_zero_balance_provinces(t1_list)) or NOTICE_EMPTY
    focus_text = "、".join(row.province for row in focus_rows) or NOTICE_EMPTY
    part4 = (
        NOTICE_PART4_PREFIX
        + inst_text
        + zero_text
        + NOTICE_PART4_ZERO_SUFFIX
        + focus_text
        + NOTICE_PART4_TAIL
    )
    return NoticeParts(
        part1=part1,
        part2=part2,
        part3=part3,
        part4=part4,
    )


# ---------------------------------------------------------------------------
# 结果工作簿
# ---------------------------------------------------------------------------

def default_template_path() -> str:
    """随包结果模板路径：scenarios/yg_98/templates/template_YG-98.xlsx。"""
    return os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "templates",
        RESULT_TEMPLATE_NAME,
    )


template_path = default_template_path


@dataclass
class ReportResult:
    output_path: str
    part1: str
    part2: str
    part3: str
    part4: str
    notice_text: str
    rows: list[ResultRow] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)


@dataclass
class _Analysis:
    data_date: str
    notice_date: str
    rows: list[ResultRow]
    parts: NoticeParts
    t1_rows: list[OperationRow]
    previous_bad_keys: set
    stats: dict[str, Any]


def _analyze_tables(
    data_date: str, t1_path: str, t2_path: str
) -> _Analysis:
    data_date = normalize_data_date(data_date)
    for kind, path in ((TABLE_T1, t1_path), (TABLE_T2, t2_path)):
        reasons = validate_raw_table(path, kind, data_date)
        if reasons:
            raise ValueError(
                "YG-98 原始表 %s 无效：%s" % (kind, "；".join(reasons))
            )
    parsed1 = _parse_table(t1_path, TABLE_T1)
    parsed2 = _parse_table(t2_path, TABLE_T2)
    t1_rows = list(parsed1.rows)
    t2_rows = list(parsed2.rows)

    if parsed2.is_range:
        prev_counts, prev_keys = infer_range_previous_bad(t1_rows, t2_rows)
        result_rows = compute_result_rows(
            t1_rows, t2_rows, previous_unqualified_counts=prev_counts
        )
    else:
        prev_keys = previous_bad_keys(t2_rows)
        result_rows = compute_result_rows(t1_rows, t2_rows)

    notice_date = parsed1.period_end or stats_date(data_date)
    parts = compose_notice(
        data_date,
        result_rows,
        t1_rows,
        notice_date=notice_date,
        previous_bad_keys=prev_keys,
    )
    city_items = _focus_city_items(t1_rows)
    focus_rows = _focus_province_rows(result_rows)
    names = _continuous_institution_names(t1_rows, prev_keys)

    total_current = sum(row.unqualified_count for row in result_rows)
    total_previous = sum(
        row.previous_unqualified_count for row in result_rows
    )
    total_production = sum(row.production_count for row in result_rows)
    stats: dict[str, Any] = {
        "province_count": len(result_rows),
        "production_total": total_production,
        "unqualified_total": total_current,
        "previous_unqualified_total": total_previous,
        "diff": total_current - total_previous,
        # 与其它场景对齐的别名
        "total_production": total_production,
        "total_current": total_current,
        "total_previous": total_previous,
        "total_diff": total_current - total_previous,
        "notice_date": notice_date,
        "focus_provinces": [row.province for row in focus_rows],
        "focus_cities": [name for name, _count in city_items],
        "continuous_institutions": names,
        "continuous_institutions_shown": names[
            :CONTINUOUS_INSTITUTION_LIMIT
        ],
        "zero_balance_provinces": _zero_balance_provinces(t1_rows),
        "t2_is_range": parsed2.is_range,
    }
    return _Analysis(
        data_date=data_date,
        notice_date=notice_date,
        rows=result_rows,
        parts=parts,
        t1_rows=t1_rows,
        previous_bad_keys=prev_keys,
        stats=stats,
    )


def _find_total_row(ws) -> int:
    for row in range(1, min(ws.max_row, 20) + 1):
        if _cell_text(ws.cell(row, 1).value) == TOTAL_ROW_LABEL:
            return row
    raise ValueError("YG-98 结果模板缺少「全国」行")


def _write_workbook(
    template: str,
    output_path: str,
    notice_date: str,
    result_rows: Sequence[ResultRow],
) -> None:
    if not os.path.isfile(template):
        raise FileNotFoundError("YG-98 结果模板缺失：%s" % template)
    wb = openpyxl.load_workbook(template, data_only=False)
    try:
        ws = wb.worksheets[0]
        title_text = _cell_text(ws.cell(1, 1).value)
        if not title_text.startswith(RESULT_TITLE_PREFIX):
            raise ValueError(
                "YG-98 结果模板标题不符：%r" % ws.cell(1, 1).value
            )
        total_row = _find_total_row(ws)
        template_rows = ws.max_row - total_row
        if template_rows < len(result_rows):
            raise ValueError(
                "YG-98 结果模板省份行数不足：模板 %d 行，需要 %d 行"
                % (template_rows, len(result_rows))
            )

        day = dt.date.fromisoformat(normalize_data_date(notice_date))
        ws.cell(1, 1).value = RESULT_TITLE_TEMPLATE.format(
            month=day.month, day=day.day
        )

        total_production = sum(
            item.production_count for item in result_rows
        )
        total_unqualified = sum(
            item.unqualified_count for item in result_rows
        )
        total_previous = sum(
            item.previous_unqualified_count for item in result_rows
        )
        ws.cell(total_row, 1).value = TOTAL_ROW_LABEL
        ws.cell(total_row, 3).value = total_production
        ws.cell(total_row, 4).value = total_unqualified
        ws.cell(total_row, 5).value = total_unqualified - total_previous
        ws.cell(total_row, 6).value = "=D%d/C%d" % (
            total_row,
            total_row,
        )

        for index, item in enumerate(result_rows):
            row = total_row + 1 + index
            ws.cell(row, 1).value = index + 1
            ws.cell(row, 2).value = item.province
            ws.cell(row, 3).value = item.production_count
            ws.cell(row, 4).value = item.unqualified_count
            ws.cell(row, 5).value = item.diff
            ws.cell(row, 6).value = "=D%d/C%d" % (row, row)
        # 模板若比省份多出的行（正常不会出现）清空，避免残留样例值。
        for index in range(len(result_rows), template_rows):
            row = total_row + 1 + index
            for col in range(1, 7):
                ws.cell(row, col).value = None
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:  # noqa: BLE001
            pass
        parent = os.path.dirname(output_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        wb.save(output_path)
    finally:
        wb.close()


def build_report(
    data_date: str,
    *,
    t1_path: str,
    t2_path: str,
    output_path: str,
    template_path: str | None = None,
) -> ReportResult:
    """读取两张原始表，生成结果工作簿并返回通报文字与统计摘要。"""
    data_date = normalize_data_date(data_date)
    analysis = _analyze_tables(data_date, t1_path, t2_path)
    tpl = template_path or default_template_path()
    _write_workbook(tpl, output_path, analysis.notice_date, analysis.rows)
    stats = dict(analysis.stats)
    slog.info(
        "YG-98 结果文件已生成：%s 截止=%s 当前不合格=%s 前一日=%s 环比=%s",
        output_path,
        analysis.notice_date,
        stats.get("total_current"),
        stats.get("total_previous"),
        stats.get("total_diff"),
    )
    return ReportResult(
        output_path=output_path,
        part1=analysis.parts.part1,
        part2=analysis.parts.part2,
        part3=analysis.parts.part3,
        part4=analysis.parts.part4,
        notice_text=analysis.parts.notice_text,
        rows=list(analysis.rows),
        stats=stats,
    )


def build_report_from_folder(
    folder: str,
    data_date: str,
    *,
    template_path: str | None = None,
) -> ReportResult:
    from sudi_rpa.scenarios.yg_98._disk import result_path, table_path

    return build_report(
        data_date,
        t1_path=table_path(folder, data_date, TABLE_T1),
        t2_path=table_path(folder, data_date, TABLE_T2),
        output_path=result_path(folder, data_date),
        template_path=template_path,
    )


def build_result_workbook(
    folder: str,
    data_date: str,
    template_path: str | None = None,
) -> str:
    result = build_report_from_folder(
        folder, data_date, template_path=template_path
    )
    return result.output_path


_TABLE_ALIASES = {
    TABLE_T1: TABLE_T1,
    TABLE_T2: TABLE_T2,
    "表1": TABLE_T1,
    "表2": TABLE_T2,
    "t-1": TABLE_T1,
    "t-2": TABLE_T2,
    "yesterday": TABLE_T1,
    "baseline": TABLE_T2,
}


def build_notice(
    data_date: str,
    tables: Mapping[str, str],
    *,
    template_path: str | None = None,
) -> str:
    """读两张原始表并生成完整通报文字（便捷入口，便于离线校验）。"""
    paths: dict[str, str] = {}
    for key, value in (tables or {}).items():
        canonical = _TABLE_ALIASES.get(str(key))
        if canonical:
            paths[canonical] = value
    missing = [kind for kind in TABLE_KINDS if kind not in paths]
    if missing:
        raise ValueError("YG-98 生成通报缺少原始表：%s" % "、".join(missing))
    analysis = _analyze_tables(
        normalize_data_date(data_date),
        paths[TABLE_T1],
        paths[TABLE_T2],
    )
    return analysis.parts.notice_text


def validate_result_workbook(
    path: str, data_date: str | None = None
) -> list[str]:
    """校验结果工作簿结构、日期标题与公式（空列表 = 有效）。"""
    if not path or not os.path.isfile(path):
        return ["结果文件不存在：%s" % path]
    try:
        wb = openpyxl.load_workbook(path, data_only=False)
    except Exception as exc:  # noqa: BLE001
        return ["无法读取结果文件：%s" % exc]
    try:
        ws = wb.worksheets[0]
        reasons: list[str] = []
        title = _cell_text(ws.cell(1, 1).value)
        if data_date:
            expected_title = RESULT_TITLE_TEMPLATE.format(
                month=dt.date.fromisoformat(
                    stats_date(data_date)
                ).month,
                day=dt.date.fromisoformat(stats_date(data_date)).day,
            )
            if title != expected_title:
                reasons.append(
                    "标题不符：期望 %r，实际 %r" % (expected_title, title)
                )
        elif not title.startswith(RESULT_TITLE_PREFIX):
            reasons.append("标题不符：%r" % title)
        header = tuple(
            _cell_text(ws.cell(2, col).value) for col in range(1, 7)
        )
        if header != RESULT_HEADERS:
            reasons.append(
                "表头不符：期望 %r，实际 %r" % (RESULT_HEADERS, header)
            )
        try:
            total_row = _find_total_row(ws)
        except ValueError as exc:
            reasons.append(str(exc))
            return reasons
        data_rows = ws.max_row - total_row
        if data_rows != 31:
            reasons.append("省份行数应为 31，实际 %d" % data_rows)
        for row in range(total_row + 1, ws.max_row + 1):
            if not _cell_text(ws.cell(row, 2).value):
                reasons.append("第 %d 行缺少省份" % row)
            for col in (3, 4, 5):
                if not isinstance(ws.cell(row, col).value, (int, float)):
                    reasons.append("第 %d 行第 %d 列不是数值" % (row, col))
            if not str(ws.cell(row, 6).value or "").startswith("=D"):
                reasons.append("第 %d 行占比不是公式" % row)
        for col in (3, 4, 5):
            if not isinstance(ws.cell(total_row, col).value, (int, float)):
                reasons.append("全国行第 %d 列不是数值" % col)
        if not str(ws.cell(total_row, 6).value or "").startswith("=D"):
            reasons.append("全国行占比不是公式")
        return reasons
    finally:
        wb.close()


def summarize(result: ReportResult) -> dict[str, str]:
    """通报口径摘要（供 outcome / 日志排查，不含正文）。"""
    return {
        str(key): "" if value is None else str(value)
        for key, value in (result.stats or {}).items()
    }


def read_notice_text(path: str) -> str:
    """回读结果目录下保存的通报文字。"""
    if not path or not os.path.isfile(path):
        return ""
    with open(path, encoding="utf-8") as fp:
        return fp.read()
