# -*- coding: utf-8 -*-
"""YG-99 四张原始表读取、结果工作簿生成与五段通报文字（纯计算，不登录不发信）。

结果文件（模板随包 ``templates/template_YG-99.xlsx``）：

* 标题「特快邮件擅自投交自提点」，列：序号 / 省份 / t-1 / t-2 / 环比 /
  阶段目标 / 距阶段目标差；
* 默认 31 个省份，按 t-1「违规总量」降序排列；
* t-1 列 = 数据表1「违规总量」，t-2 列 = 数据表2「违规总量」；
* 环比 = t-1 - t-2（保留公式 ``=C{r}-D{r}``）；
* 阶段目标为固定值，按模板的「省份 → 阶段目标」对应关系随省份一起移动，
  模板中留空则保持为空；
* 距阶段目标差 = t-1 - 阶段目标（保留公式 ``=C{r}-F{r}``，阶段目标为空也可自动算）；
* 合计行的 C/D/F 为各省求和，E/G 同样是公式。

通报文字五部分（需求 3.1.2「通报文字生成」）：

1. 全网总量 + 环比昨日增减；
2. 突出省份：数据表1 按违规总量降序取前 10，省份简称；
3. 突出地市：数据表3 按违规总量降序，剔除北京/上海/天津/重庆后取前 10，
   显示「省份简称+地市」；
4. 突出机构：数据表4 按违规总量降序取前 10，去掉机构名末尾括号内容后，
   原始机构名已带地市/区县前缀的只补省份全称（已以省份开头时不重复），
   与需求示例「浙江省三门县沿海工业城专业揽投部」「上海市崇明区长兴揽投部」一致；
5. 工作要求：前十突出省份简称列表 + 固定话术。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from dataclasses import dataclass, field
from typing import Any, Iterable, Mapping, Sequence

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.yg_99._const import (
    MUNICIPALITIES,
    NOTICE_CHANGE_DOWN,
    NOTICE_CHANGE_FLAT,
    NOTICE_CHANGE_UP,
    NOTICE_EMPTY,
    NOTICE_ITEM_TEMPLATE,
    NOTICE_PART1_BODY,
    NOTICE_PART1_TITLE,
    NOTICE_PART2_PREFIX,
    NOTICE_PART3_PREFIX,
    NOTICE_PART4_PREFIX,
    NOTICE_PART5_TEMPLATE,
    PROVINCES,
    RESULT_TEMPLATE_NAME,
    RESULT_TITLE,
    STAGE_TARGETS,
    TABLE_CITY,
    TABLE_KINDS,
    TABLE_ORG,
    TABLE_PROVINCE_T1,
    TABLE_PROVINCE_T2,
    TOP_N,
    TOTAL_ROW_NAMES,
)
from sudi_rpa.scenarios.yg_99._disk import (
    normalize_data_date,
    table_query_date,
)

# 省级后缀（长后缀在前，避免「新疆维吾尔自治区」只去掉「自治区」）
_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
# 全角/半角括号及其内容（机构名去掉「（收投）」等后缀）
_PARENS_RE = re.compile(r"[（(][^）)]*[）)]")


# ---------------------------------------------------------------------------
# 名称 / 数值 / 日期显示
# ---------------------------------------------------------------------------

def short_province(name: str) -> str:
    """省份名简称：江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆。"""
    return _PROVINCE_SUFFIX_RE.sub("", (name or "").strip()).strip()


def strip_parentheses(name: str) -> str:
    """去掉所有括号及其内容：'东城区富贵园直投中心（收投）' → '东城区富贵园直投中心'。"""
    return _PARENS_RE.sub("", (name or "")).strip()


def city_label(province: str, city: str) -> str:
    """地市显示名：省份简称 + 地市名称；地市已带省名时不重复。

    例：浙江省 + 杭州市 → 浙江杭州市。
    """
    prov = short_province(province)
    city_text = (city or "").strip()
    if not prov:
        return city_text
    if not city_text:
        return prov
    if city_text.startswith(prov) or city_text.startswith((province or "").strip()):
        return city_text
    return prov + city_text


def org_label(province: str, name: str) -> str:
    """机构全称：去掉括号内容后补省份全称；原始机构名已含地市/区县或省份时不重复。

    例：浙江省 + 三门县沿海工业城专业揽投部 → 浙江省三门县沿海工业城专业揽投部；
    上海市 + 上海市崇明区长兴揽投部 → 上海市崇明区长兴揽投部。
    """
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


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).lstrip("\ufeff").strip()


def _norm(value) -> str:
    return re.sub(r"\s+", "", _cell_text(value))


def _num_out(value):
    """数值落盘：整数写 int，非整数保留两位小数。"""
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    number = float(value)
    if abs(number - round(number)) < 1e-9:
        return int(round(number))
    return round(number, 2)


def _format_qty(value) -> str:
    out = _num_out(float(value))
    if isinstance(out, int):
        return str(out)
    return ("%.2f" % out).rstrip("0").rstrip(".")


def _optional_number(value):
    """模板目标值：空/不可解析 → None；整数写 int。"""
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return _num_out(float(value))
    text = str(value).strip().replace(",", "")
    if not text or text in ("-", "—", "--"):
        return None
    try:
        return _num_out(float(text))
    except ValueError:
        return None


def _month_day(date_text: str) -> str:
    day = dt.date.fromisoformat(normalize_data_date(date_text))
    return "%d月%d日" % (day.month, day.day)


def _date_cn(date_text: str) -> str:
    day = dt.date.fromisoformat(normalize_data_date(date_text))
    return "%d年%d月%d日" % (day.year, day.month, day.day)


# ---------------------------------------------------------------------------
# 原始表读取
# ---------------------------------------------------------------------------

@dataclass
class ProvinceRow:
    province: str
    violation: float

    @property
    def amount(self) -> float:
        return self.violation


@dataclass
class CityRow:
    province: str
    city: str
    violation: float

    @property
    def amount(self) -> float:
        return self.violation

    @property
    def display(self) -> str:
        return city_label(self.province, self.city)


@dataclass
class OrgRow:
    province: str
    city: str
    county: str
    org_name: str
    violation: float

    @property
    def amount(self) -> float:
        return self.violation

    @property
    def display(self) -> str:
        return org_label(self.province, self.org_name)


def _read_cell(sheet, row: int, col: int):
    """读取单元格的快速路径（openpyxl 适配器直接查 `_cells`，避免逐格建 Cell 开销）。"""
    ws = getattr(sheet, "_ws", None)
    if ws is None:
        return sheet.cell_value(row, col)
    cell = ws._cells.get((row + 1, col + 1))
    if cell is None:
        return ""
    value = cell.value
    return "" if value is None else value


def _find_header_row(sheet, label: str, path: str = "") -> tuple[int, list[str]]:
    """定位表头行：同时含「违规总量」和省份名称列。"""
    for row in range(min(sheet.nrows, 15)):
        values = [
            _cell_text(_read_cell(sheet, row, col))
            for col in range(sheet.ncols)
        ]
        normalized = [_norm(value) for value in values]
        if "违规总量" in normalized and any(
            key in normalized for key in ("省份名称", "省份")
        ):
            return row, values
    raise ValueError(
        "YG-99 %s表未找到表头行（需含 省份名称 / 违规总量）：%s"
        % (label, path or "?")
    )


def _pick_column(
    headers: Sequence[str], candidates: Sequence[str], field_name: str
) -> int:
    normalized = [_norm(value) for value in headers]
    for candidate in candidates:
        target = _norm(candidate)
        if target in normalized:
            return normalized.index(target)
    for index, header in enumerate(normalized):
        for candidate in candidates:
            target = _norm(candidate)
            if target and target in header:
                return index
    raise ValueError(
        "YG-99 原始表缺少预期列 %s（候选=%r，实际表头：%s）"
        % (field_name, tuple(candidates), " / ".join(headers))
    )


@dataclass
class _ParsedTable:
    kind: str
    rows: list[Any]
    total_value: float | None
    stat_date: str
    reasons: list[str]


# 同一文件的解析结果轻量缓存：一次运行中「下载完成判断 → 导出校验 → 制表」会多次
# 检查同一张原始表，机构表上万行、每次重新打开 openpyxl 约需 10s。按
# (绝对路径, 表类别) + (mtime_ns, size) 复用解析结果，文件被覆盖即自动失效。
_PARSE_CACHE: dict[
    tuple[str, str], tuple[tuple[int, int], _ParsedTable]
] = {}
_PARSE_CACHE_MAX = 16


def _extract_stat_date(sheet) -> str:
    for row in range(min(sheet.nrows, 8)):
        text = "".join(
            _cell_text(_read_cell(sheet, row, col))
            for col in range(min(sheet.ncols, 3))
        )
        matched = re.search(
            r"统计日期\s*[：:]\s*(\d{4}-\d{2}-\d{2})", text
        )
        if matched:
            return matched.group(1)
    return ""


def _parse_table_uncached(path: str, kind: str) -> _ParsedTable:
    if not path or not os.path.isfile(path):
        return _ParsedTable(
            kind, [], None, "", ["文件不存在：%s" % path]
        )
    if not is_valid_download_file(path):
        return _ParsedTable(
            kind, [], None, "", ["不是有效的 Excel 下载文件：%s" % path]
        )
    try:
        sheet = XlsReader.open_sheet(path)
    except Exception as exc:  # noqa: BLE001
        return _ParsedTable(kind, [], None, "", ["无法读取：%s" % exc])
    try:
        header_row, headers = _find_header_row(sheet, kind, path)
    except ValueError as exc:
        return _ParsedTable(kind, [], None, "", [str(exc)])
    try:
        province_col = _pick_column(
            headers, ("省份名称", "省份"), "省份名称列"
        )
        amount_col = _pick_column(headers, ("违规总量",), "违规总量列")
        city_col: int | None = None
        if kind == "province":
            detail_col = province_col
            extra_col = None
        elif kind == TABLE_CITY:
            detail_col = _pick_column(
                headers, ("地市名称", "地市"), "地市名称列"
            )
            extra_col = None
        else:
            city_col = _pick_column(
                headers, ("地市名称", "地市"), "地市名称列"
            )
            detail_col = _pick_column(
                headers, ("机构名称", "机构"), "机构名称列"
            )
            try:
                extra_col = _pick_column(
                    headers,
                    ("县市名称", "区县名称", "县市", "区县"),
                    "县市名称列",
                )
            except ValueError:
                extra_col = None
    except ValueError as exc:
        return _ParsedTable(kind, [], None, "", [str(exc)])

    rows: list[Any] = []
    row_sum = 0.0
    total_value: float | None = None
    for row in range(header_row + 1, sheet.nrows):
        province = _cell_text(_read_cell(sheet, row, province_col))
        first_cell = _cell_text(_read_cell(sheet, row, 0))
        if province in TOTAL_ROW_NAMES or first_cell in TOTAL_ROW_NAMES:
            total_value = XlsReader.parse_number(
                _read_cell(sheet, row, amount_col)
            )
            continue
        if not province:
            continue
        detail = _cell_text(_read_cell(sheet, row, detail_col))
        if kind in (TABLE_CITY, TABLE_ORG) and not detail:
            continue
        amount = XlsReader.parse_number(
            _read_cell(sheet, row, amount_col)
        )
        row_sum += amount
        if kind == "province":
            rows.append(ProvinceRow(province=province, violation=amount))
        elif kind == TABLE_CITY:
            rows.append(
                CityRow(province=province, city=detail, violation=amount)
            )
        else:
            rows.append(
                OrgRow(
                    province=province,
                    city=(
                        _cell_text(_read_cell(sheet, row, city_col))
                        if city_col is not None
                        else ""
                    ),
                    county=(
                        _cell_text(_read_cell(sheet, row, extra_col))
                        if extra_col is not None
                        else ""
                    ),
                    org_name=detail,
                    violation=amount,
                )
            )
    reasons: list[str] = []
    if not rows:
        reasons.append("没有数据行")
    if kind == "province":
        if len(rows) != 31:
            reasons.append(
                "省份数据行应为 31 行，实际 %d 行" % len(rows)
            )
        known = {short_province(p) for p in PROVINCES}
        unknown = sorted(
            {row.province for row in rows if short_province(row.province) not in known}
        )
        if unknown:
            reasons.append("存在未知省份：%s" % "、".join(unknown[:5]))
    if total_value is None:
        reasons.append("缺少合计行")
    elif abs(row_sum - total_value) > 0.01:
        reasons.append(
            "合计行违规总量(%s)与数据行求和(%s)不一致"
            % (_format_qty(total_value), _format_qty(row_sum))
        )
    return _ParsedTable(
        kind=kind,
        rows=rows,
        total_value=total_value,
        stat_date=_extract_stat_date(sheet),
        reasons=reasons,
    )


def _parse_table(path: str, kind: str) -> _ParsedTable:
    group = (
        "province"
        if kind in (TABLE_PROVINCE_T1, TABLE_PROVINCE_T2)
        else kind
    )
    try:
        stat = os.stat(path)
        meta = (int(stat.st_mtime_ns), int(stat.st_size))
    except OSError:
        return _ParsedTable(group, [], None, "", ["文件不存在：%s" % path])
    key = (os.path.abspath(path), group)
    cached = _PARSE_CACHE.get(key)
    if cached is not None and cached[0] == meta:
        return cached[1]
    parsed = _parse_table_uncached(path, group)
    if len(_PARSE_CACHE) >= _PARSE_CACHE_MAX:
        _PARSE_CACHE.clear()
    _PARSE_CACHE[key] = (meta, parsed)
    return parsed


def _read_rows_checked(path: str, kind: str) -> list[Any]:
    parsed = _parse_table(path, kind)
    if parsed.reasons:
        raise ValueError(
            "YG-99 原始表 %s 无效：%s" % (kind, "；".join(parsed.reasons))
        )
    return list(parsed.rows)


def read_province_table(path: str) -> list[ProvinceRow]:
    """读取省维度原始表（t-1 或 t-2）：省份名称 + 违规总量。"""
    return _read_rows_checked(path, "province")


def read_city_table(path: str) -> list[CityRow]:
    """读取地市维度原始表：省份名称 + 地市名称 + 违规总量。"""
    return _read_rows_checked(path, TABLE_CITY)


def read_org_table(path: str) -> list[OrgRow]:
    """读取机构维度原始表：省份 / 地市 / 县市 / 机构名称 / 违规总量。"""
    return _read_rows_checked(path, TABLE_ORG)


# ---------------------------------------------------------------------------
# 原始表校验
# ---------------------------------------------------------------------------

def validate_raw_table(
    path: str, kind: str, data_date: str | None = None
) -> list[str]:
    """校验原始表是否可读、表头/合计行/统计日期是否符合预期。

    返回问题列表；空列表 = 有效。校验只读，不抛异常。
    """
    if kind not in TABLE_KINDS:
        return ["未知原始表类型：%r" % (kind,)]
    parsed = _parse_table(path, kind)
    reasons = list(parsed.reasons)
    if data_date and parsed.stat_date:
        expected = table_query_date(data_date, kind)
        if parsed.stat_date != expected:
            reasons.append(
                "统计日期不符：期望 %s，文件为 %s"
                % (expected, parsed.stat_date)
            )
    return reasons


def is_valid_raw_table(
    path: str, kind: str, data_date: str | None = None
) -> bool:
    return not validate_raw_table(path, kind, data_date)


# ---------------------------------------------------------------------------
# 结果计算
# ---------------------------------------------------------------------------

def default_template_path() -> str:
    """随包结果模板路径：scenarios/yg_99/templates/template_YG-99.xlsx。"""
    return os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "templates",
        RESULT_TEMPLATE_NAME,
    )


# 兼容其它场景常用命名
template_path = default_template_path


def load_stage_targets(
    template_path: str | None = None,
) -> dict[str, Any]:
    """从结果模板读取「省份 → 阶段目标」映射（省份用简称，留空为 None）。"""
    path = template_path or default_template_path()
    if not os.path.isfile(path):
        raise FileNotFoundError("YG-99 结果模板缺失：%s" % path)
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        ws = wb.worksheets[0]
        mapping: dict[str, Any] = {}
        for row in range(3, ws.max_row + 1):
            province = _cell_text(ws.cell(row, 2).value)
            if not province or province in TOTAL_ROW_NAMES:
                continue
            mapping[short_province(province)] = _optional_number(
                ws.cell(row, 6).value
            )
        return mapping
    finally:
        wb.close()


def resolve_stage_targets(
    template_path: str | None = None,
    overrides: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """按模板取 31 省阶段目标；模板缺省某省时才用内置 STAGE_TARGETS 兜底。"""
    from_template = load_stage_targets(template_path)
    out: dict[str, Any] = {}
    for full in PROVINCES:
        short = short_province(full)
        if short in from_template:
            out[short] = from_template[short]
        else:
            out[short] = _optional_number(STAGE_TARGETS.get(short))
    for key, value in (overrides or {}).items():
        short = short_province(str(key))
        if short in out:
            out[short] = _optional_number(value)
    return out


@dataclass
class ResultRow:
    province: str  # 省份简称
    current: float  # t-1 违规总量
    previous: float  # t-2 违规总量
    target: Any = None  # 阶段目标（可为 None）

    @property
    def diff(self) -> float:
        return self.current - self.previous

    @property
    def gap(self):
        if self.target is None:
            return None
        return self.current - float(self.target)


def compute_result_rows(
    province_t1_rows: Iterable[ProvinceRow],
    province_t2_rows: Iterable[ProvinceRow],
    targets: Mapping[str, Any] | None = None,
) -> list[ResultRow]:
    """汇总 31 省 t-1 / t-2 违规总量并按 t-1 降序稳定排序。"""
    allowed = {short_province(full) for full in PROVINCES}
    current: dict[str, float] = {}
    previous: dict[str, float] = {}
    for rows, bucket, label in (
        (province_t1_rows, current, "t-1"),
        (province_t2_rows, previous, "t-2"),
    ):
        for item in rows:
            short = short_province(item.province)
            if short not in allowed:
                slog.warning(
                    "YG-99 %s 省维度表出现未知省份：%r", label, item.province
                )
                continue
            bucket[short] = bucket.get(short, 0.0) + float(item.violation)

    target_map = targets or {}
    rows_out: list[ResultRow] = []
    for full in PROVINCES:
        short = short_province(full)
        rows_out.append(
            ResultRow(
                province=short,
                current=current.get(short, 0.0),
                previous=previous.get(short, 0.0),
                target=target_map.get(short),
            )
        )
    # 按 t-1 降序；同值保持 PROVINCES 的行政区划顺序（稳定排序）。
    rows_out.sort(key=lambda item: -item.current)
    return rows_out


# ---------------------------------------------------------------------------
# 通报文字
# ---------------------------------------------------------------------------

@dataclass
class NoticeParts:
    part1: str
    part2: str
    part3: str
    part4: str
    part5: str

    @property
    def notice_text(self) -> str:
        return "\n".join(
            [self.part1, self.part2, self.part3, self.part4, self.part5]
        )


def _format_items(items: Sequence[tuple[str, float]]) -> str:
    if not items:
        return NOTICE_EMPTY
    return "、".join(
        NOTICE_ITEM_TEMPLATE.format(name=name, qty=_format_qty(qty))
        for name, qty in items
    )


def _top_province_items(
    result_rows: Sequence[ResultRow],
) -> list[tuple[str, float]]:
    ordered = sorted(
        (row for row in result_rows if row.current > 0),
        key=lambda item: -item.current,
    )
    return [(row.province, row.current) for row in ordered[:TOP_N]]


def _top_city_items(city_rows: Iterable[CityRow]) -> list[tuple[str, float]]:
    ordered = sorted(
        (
            row
            for row in city_rows
            if row.violation > 0
            and short_province(row.province) not in MUNICIPALITIES
        ),
        key=lambda item: -item.violation,
    )
    return [(row.display, row.violation) for row in ordered[:TOP_N]]


def _top_org_items(org_rows: Iterable[OrgRow]) -> list[tuple[str, float]]:
    ordered = sorted(
        (row for row in org_rows if row.violation > 0),
        key=lambda item: -item.violation,
    )
    return [(row.display, row.violation) for row in ordered[:TOP_N]]


def compose_notice(
    data_date: str,
    result_rows: Sequence[ResultRow],
    city_rows: Iterable[CityRow],
    org_rows: Iterable[OrgRow],
    total_current: float,
    total_previous: float,
) -> NoticeParts:
    """拼五段通报文字（不含任何异常预警内容）。"""
    diff = float(total_current) - float(total_previous)
    if diff < 0:
        change_desc = NOTICE_CHANGE_DOWN
    elif diff > 0:
        change_desc = NOTICE_CHANGE_UP
    else:
        change_desc = NOTICE_CHANGE_FLAT
    part1 = NOTICE_PART1_TITLE + "\n" + NOTICE_PART1_BODY.format(
        date_cn=_date_cn(data_date),
        total=_format_qty(total_current),
        change_desc=change_desc,
        change_abs=_format_qty(abs(diff)),
    )
    province_items = _top_province_items(result_rows)
    city_items = _top_city_items(city_rows)
    org_items = _top_org_items(org_rows)
    part2 = NOTICE_PART2_PREFIX + _format_items(province_items) + "；"
    part3 = NOTICE_PART3_PREFIX + _format_items(city_items) + "；"
    part4 = NOTICE_PART4_PREFIX + _format_items(org_items) + "；"
    province_names = "、".join(name for name, _qty in province_items)
    part5 = NOTICE_PART5_TEMPLATE.format(
        provinces=province_names or NOTICE_EMPTY
    )
    return NoticeParts(
        part1=part1, part2=part2, part3=part3, part4=part4, part5=part5
    )


_TABLE_ALIASES = {
    TABLE_PROVINCE_T1: TABLE_PROVINCE_T1,
    TABLE_PROVINCE_T2: TABLE_PROVINCE_T2,
    TABLE_CITY: TABLE_CITY,
    TABLE_ORG: TABLE_ORG,
    "表1": TABLE_PROVINCE_T1,
    "表2": TABLE_PROVINCE_T2,
    "表3": TABLE_CITY,
    "表4": TABLE_ORG,
    "省份_t1": TABLE_PROVINCE_T1,
    "省份_t2": TABLE_PROVINCE_T2,
    "省维度t-1": TABLE_PROVINCE_T1,
    "省维度t-2": TABLE_PROVINCE_T2,
    "地市": TABLE_CITY,
    "机构": TABLE_ORG,
}


def build_notice(
    data_date: str,
    tables: Mapping[str, str],
    *,
    template_path: str | None = None,
    stage_targets: Mapping[str, Any] | None = None,
) -> str:
    """读四张原始表并生成完整通报文字（便捷入口，便于离线校验）。"""
    paths: dict[str, str] = {}
    for key, value in (tables or {}).items():
        canonical = _TABLE_ALIASES.get(str(key))
        if canonical:
            paths[canonical] = value
    missing = [kind for kind in TABLE_KINDS if kind not in paths]
    if missing:
        raise ValueError("YG-99 生成通报缺少原始表：%s" % "、".join(missing))
    t1_rows = read_province_table(paths[TABLE_PROVINCE_T1])
    t2_rows = read_province_table(paths[TABLE_PROVINCE_T2])
    targets = resolve_stage_targets(template_path, stage_targets)
    result_rows = compute_result_rows(t1_rows, t2_rows, targets)
    total_current = sum(row.current for row in result_rows)
    total_previous = sum(row.previous for row in result_rows)
    parts = compose_notice(
        data_date,
        result_rows,
        read_city_table(paths[TABLE_CITY]),
        read_org_table(paths[TABLE_ORG]),
        total_current,
        total_previous,
    )
    return parts.notice_text


# ---------------------------------------------------------------------------
# 结果工作簿生成
# ---------------------------------------------------------------------------

@dataclass
class ReportResult:
    output_path: str
    part1: str
    part2: str
    part3: str
    part4: str
    part5: str
    notice_text: str
    rows: list[ResultRow] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)


def _find_total_row(ws) -> int:
    for row in range(3, ws.max_row + 1):
        if _cell_text(ws.cell(row, 1).value) in TOTAL_ROW_NAMES:
            return row
    raise ValueError("YG-99 结果模板缺少「合计」行")


def _write_workbook(
    template: str,
    output_path: str,
    data_date: str,
    result_rows: Sequence[ResultRow],
) -> None:
    if not os.path.isfile(template):
        raise FileNotFoundError("YG-99 结果模板缺失：%s" % template)
    wb = openpyxl.load_workbook(template, data_only=False)
    try:
        ws = wb.worksheets[0]
        if _cell_text(ws.cell(1, 1).value) != RESULT_TITLE:
            raise ValueError(
                "YG-99 结果模板标题不符：%r" % ws.cell(1, 1).value
            )
        total_row = _find_total_row(ws)
        template_rows = total_row - 3
        if template_rows < len(result_rows):
            raise ValueError(
                "YG-99 结果模板省份行数不足：模板 %d 行，需要 %d 行"
                % (template_rows, len(result_rows))
            )

        # 表头日期：t-1（数据日）与 t-2（数据日前一天）
        previous = (
            dt.date.fromisoformat(normalize_data_date(data_date))
            - dt.timedelta(days=1)
        ).isoformat()
        ws.cell(2, 3).value = _month_day(data_date)
        ws.cell(2, 4).value = _month_day(previous)

        for index, item in enumerate(result_rows):
            row = 3 + index
            ws.cell(row, 1).value = index + 1
            ws.cell(row, 2).value = item.province
            ws.cell(row, 3).value = _num_out(item.current)
            ws.cell(row, 4).value = _num_out(item.previous)
            ws.cell(row, 5).value = "=C%d-D%d" % (row, row)
            ws.cell(row, 6).value = (
                _num_out(item.target) if item.target is not None else None
            )
            ws.cell(row, 7).value = "=C%d-F%d" % (row, row)
        # 模板比省份多出的行（正常不会出现）清空数据，避免残留样例值。
        for index in range(len(result_rows), template_rows):
            row = 3 + index
            for col in range(1, 8):
                ws.cell(row, col).value = None

        total_current = sum(item.current for item in result_rows)
        total_previous = sum(item.previous for item in result_rows)
        numeric_targets = [
            float(item.target)
            for item in result_rows
            if item.target is not None
        ]
        total_target = (
            sum(numeric_targets) if numeric_targets else None
        )
        ws.cell(total_row, 1).value = "合计"
        ws.cell(total_row, 2).value = None
        ws.cell(total_row, 3).value = _num_out(total_current)
        ws.cell(total_row, 4).value = _num_out(total_previous)
        ws.cell(total_row, 5).value = "=C%d-D%d" % (
            total_row,
            total_row,
        )
        ws.cell(total_row, 6).value = (
            _num_out(total_target) if total_target is not None else None
        )
        ws.cell(total_row, 7).value = "=C%d-F%d" % (
            total_row,
            total_row,
        )
        # 保留模板的公式自动重算设置。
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
    province_t1_path: str,
    province_t2_path: str,
    city_path: str,
    org_path: str,
    output_path: str,
    template_path: str | None = None,
    stage_targets: Mapping[str, Any] | None = None,
) -> ReportResult:
    """读取四张原始表，生成结果工作簿并返回五段通报文字与统计摘要。"""
    data_date = normalize_data_date(data_date)
    paths = {
        TABLE_PROVINCE_T1: province_t1_path,
        TABLE_PROVINCE_T2: province_t2_path,
        TABLE_CITY: city_path,
        TABLE_ORG: org_path,
    }
    for kind in TABLE_KINDS:
        reasons = validate_raw_table(paths[kind], kind, data_date)
        if reasons:
            raise ValueError(
                "YG-99 原始表 %s 无效：%s"
                % (kind, "；".join(reasons))
            )

    t1_rows = read_province_table(province_t1_path)
    t2_rows = read_province_table(province_t2_path)
    city_rows = read_city_table(city_path)
    org_rows = read_org_table(org_path)

    tpl = template_path or default_template_path()
    targets = resolve_stage_targets(tpl, stage_targets)
    result_rows = compute_result_rows(t1_rows, t2_rows, targets)
    total_current = sum(item.current for item in result_rows)
    total_previous = sum(item.previous for item in result_rows)

    parts = compose_notice(
        data_date,
        result_rows,
        city_rows,
        org_rows,
        total_current,
        total_previous,
    )
    _write_workbook(tpl, output_path, data_date, result_rows)

    province_items = _top_province_items(result_rows)
    city_items = _top_city_items(city_rows)
    org_items = _top_org_items(org_rows)
    num_targets = [
        float(item.target)
        for item in result_rows
        if item.target is not None
    ]
    stats: dict[str, Any] = {
        "province_rows": len(result_rows),
        "city_rows": len(city_rows),
        "org_rows": len(org_rows),
        "total_current": _num_out(total_current),
        "total_previous": _num_out(total_previous),
        "total_diff": _num_out(total_current - total_previous),
        "total_target": (
            _num_out(sum(num_targets)) if num_targets else None
        ),
        "top_province": [name for name, _qty in province_items],
        "top_city": [name for name, _qty in city_items],
        "top_org": [name for name, _qty in org_items],
    }
    slog.info(
        "YG-99 结果文件已生成：%s t-1=%s t-2=%s diff=%s 环比=%s",
        output_path,
        stats["total_current"],
        stats["total_previous"],
        stats["total_diff"],
        "增加"
        if (total_current - total_previous) > 0
        else "减少"
        if (total_current - total_previous) < 0
        else "持平",
    )
    return ReportResult(
        output_path=output_path,
        part1=parts.part1,
        part2=parts.part2,
        part3=parts.part3,
        part4=parts.part4,
        part5=parts.part5,
        notice_text=parts.notice_text,
        rows=list(result_rows),
        stats=stats,
    )


def build_report_from_folder(
    folder: str,
    data_date: str,
    *,
    template_path: str | None = None,
    stage_targets: Mapping[str, Any] | None = None,
) -> ReportResult:
    """按标准落盘目录读取四张原始表并生成结果工作簿。"""
    from sudi_rpa.scenarios.yg_99._disk import result_path, table_path

    return build_report(
        data_date,
        province_t1_path=table_path(folder, data_date, TABLE_PROVINCE_T1),
        province_t2_path=table_path(folder, data_date, TABLE_PROVINCE_T2),
        city_path=table_path(folder, data_date, TABLE_CITY),
        org_path=table_path(folder, data_date, TABLE_ORG),
        output_path=result_path(folder, data_date),
        template_path=template_path,
        stage_targets=stage_targets,
    )


def build_result_workbook(
    folder: str,
    data_date: str,
    template_path: str | None = None,
) -> str:
    """生成结果工作簿并返回文件路径（对齐其它场景的便捷入口）。"""
    result = build_report_from_folder(
        folder, data_date, template_path=template_path
    )
    return result.output_path


def validate_result_workbook(
    path: str, data_date: str | None = None
) -> list[str]:
    """校验结果工作簿结构与日期表头（空列表 = 有效）。"""
    if not path or not os.path.isfile(path):
        return ["结果文件不存在：%s" % path]
    try:
        wb = openpyxl.load_workbook(path, data_only=False)
    except Exception as exc:  # noqa: BLE001
        return ["无法读取结果文件：%s" % exc]
    try:
        ws = wb.worksheets[0]
        reasons: list[str] = []
        if _cell_text(ws.cell(1, 1).value) != RESULT_TITLE:
            reasons.append("标题不符：%r" % ws.cell(1, 1).value)
        if _cell_text(ws.cell(2, 2).value) != "省份":
            reasons.append("列头不符：缺少 省份")
        if data_date:
            if _cell_text(ws.cell(2, 3).value) != _month_day(data_date):
                reasons.append("t-1 日期表头不符")
            previous = (
                dt.date.fromisoformat(normalize_data_date(data_date))
                - dt.timedelta(days=1)
            ).isoformat()
            if _cell_text(ws.cell(2, 4).value) != _month_day(previous):
                reasons.append("t-2 日期表头不符")
        try:
            total_row = _find_total_row(ws)
        except ValueError as exc:
            reasons.append(str(exc))
            return reasons
        data_rows = total_row - 3
        if data_rows != 31:
            reasons.append("省份行数应为 31，实际 %d" % data_rows)
        for row in range(3, total_row):
            if not _cell_text(ws.cell(row, 2).value):
                reasons.append("第 %d 行缺少省份" % row)
            for col in (3, 4):
                if not isinstance(ws.cell(row, col).value, (int, float)):
                    reasons.append("第 %d 行第 %d 列不是数值" % (row, col))
            if not str(ws.cell(row, 5).value or "").startswith("=C"):
                reasons.append("第 %d 行环比不是公式" % row)
            if not str(ws.cell(row, 7).value or "").startswith("=C"):
                reasons.append("第 %d 行距阶段目标差不是公式" % row)
        for col in (3, 4):
            if not isinstance(ws.cell(total_row, col).value, (int, float)):
                reasons.append("合计行第 %d 列不是数值" % col)
        if not str(ws.cell(total_row, 5).value or "").startswith("=C"):
            reasons.append("合计行环比不是公式")
        if not str(ws.cell(total_row, 7).value or "").startswith("=C"):
            reasons.append("合计行距阶段目标差不是公式")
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
