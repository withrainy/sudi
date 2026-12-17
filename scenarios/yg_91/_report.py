# -*- coding: utf-8 -*-
"""YG-91 结果文件加工与通报文字生成（纯读取 / 计算 / openpyxl 输出）。

结果工作簿 5 个 sheet（需求 3.1.2「结果文件生成」）：
1. 总量：默认 31 个省份，通知书 / 学生档案 / 合计的进口量、妥投量、未妥投数量、
   妥投率（按省份汇总原始监控表，无数据省份留空）；
2. 超24小时明细_全量数据：全部省份未妥投明细汇总（一次导出的数据表 3）；
3. 超24小时明细_筛选后数据：按需求内嵌截图中勾选的未妥投原因筛选；
4. 违规投递：违规投交包裹柜自提点详情（去掉机构名括号部分）；
5. 文字：三段通报文字（总量投递环节、筛选后超24小时明细投递环节、违规投递）。

本模块不登录、不发信，便于离线校验。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from typing import Iterable, Mapping, Sequence

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.yg_91._const import (
    DETAIL_FILTER_REASONS,
    DETAIL_HEADERS,
    NOTICE_ORG_HEADING,
    NOTICE_ORG_ITEM,
    NOTICE_PART1_TEMPLATE,
    NOTICE_PROVINCE_HEADING,
    NOTICE_PROVINCE_ITEM,
    NOTICE_TOP_N,
    NOTICE_VIOLATION_LETTER_HEADING,
    NOTICE_VIOLATION_LEAD,
    NOTICE_VIOLATION_STUDENT_HEADING,
    NOTICE_VIOLATION_TITLE,
    PROVINCES,
    SHEET_DETAIL_ALL,
    SHEET_DETAIL_FILTERED,
    SHEET_NOTICE,
    SHEET_TOTALS,
    SHEET_VIOLATION,
    TOTALS_HEADERS,
    TOTAL_ROW_NAMES,
    VIOLATION_HEADERS,
)

_PROVINCE_SUFFIX_RE = re.compile(
    r"(?:壮族自治区|维吾尔自治区|回族自治区|自治区|特别行政区|省|市)$"
)
_PARENS_RE = re.compile(r"[（(][^）)]*[）)]")


def short_province(name: str) -> str:
    """省份名简称：江苏省→江苏、北京市→北京、新疆维吾尔自治区→新疆。"""
    return _PROVINCE_SUFFIX_RE.sub("", (name or "").strip()).strip()


_PROVINCE_SHORT_MATCH = sorted(
    ((short_province(province), province) for province in PROVINCES),
    key=lambda item: -len(item[0]),
)


def province_short_from_text(text: str) -> str:
    """从明细「投递省」值（如 广东省寄递事业部 / 新疆区寄递事业部）提取省份简称。"""
    raw = (text or "").strip()
    if not raw:
        return ""
    for province in PROVINCES:
        if raw == province or raw.startswith(province):
            return short_province(province)
    for short, _province in _PROVINCE_SHORT_MATCH:
        if short and short in raw:
            return short
    cleaned = raw
    for suffix in ("寄递事业部", "速递物流公司", "寄递事业部"):
        if cleaned.endswith(suffix):
            cleaned = cleaned[: -len(suffix)]
            break
    return short_province(cleaned)


def strip_parentheses(name: str) -> str:
    """去掉所有括号及其内容：郑州市双铺路揽投部（收投）→ 郑州市双铺路揽投部。"""
    return _PARENS_RE.sub("", (name or "")).strip()


def _norm(value) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return ("%f" % value).rstrip("0").rstrip(".")
    return str(value).strip()


def _num_out(value: float):
    """数值落盘：整数写 int，非整数保留两位小数。"""
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if abs(value - round(value)) < 1e-9:
        return int(round(value))
    return round(float(value), 2)


def _rate_int(delivered: float, received: float) -> int:
    """妥投率（百分点，四舍五入整数）：妥投量 / 进口量 * 100。"""
    if received <= 0:
        return 0
    rate = (
        Decimal(str(delivered)) / Decimal(str(received)) * Decimal("100")
    ).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return int(rate)


def _canonical_province(name: str) -> str:
    """原始表省份名称 → 默认 31 省的规范全称；无法匹配返回空串。"""
    text = (name or "").strip()
    if not text:
        return ""
    if text in PROVINCES:
        return text
    short = short_province(text)
    for full in PROVINCES:
        if short_province(full) == short:
            return full
    return ""


def _pick_column(
    headers: Sequence[str], candidates: Sequence[str], field_name: str
) -> int:
    normalized = [_norm(h) for h in headers]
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
        "YG-91 原始表缺少预期列 %s（候选=%r，实际表头：%s）"
        % (field_name, tuple(candidates), " / ".join(headers))
    )


def _find_header_row(
    sheet,
    required_groups: Sequence[Sequence[str]],
    path: str,
    label: str,
) -> tuple[int, list[str]]:
    for row in range(min(sheet.nrows, 30)):
        headers = [
            _cell_text(sheet.cell_value(row, col)) for col in range(sheet.ncols)
        ]
        normalized = [_norm(value) for value in headers]
        matched = True
        for group in required_groups:
            targets = [_norm(candidate) for candidate in group]
            if not any(
                target == value or (target and target in value)
                for target in targets
                for value in normalized
            ):
                matched = False
                break
        if matched:
            return row, headers
    raise ValueError("YG-91 %s表未找到表头行：%s" % (label, path))


# ---------------- 原始表读取 ----------------

@dataclass
class SummaryRow:
    province: str
    org_name: str
    received: float
    delivered: float
    undelivered: float


@dataclass
class DetailRow:
    mail_no: str
    product_kind: str
    org_attr: str
    province: str
    city: str
    org_name: str
    org_code: str
    feedback_time: str
    reason: str


@dataclass
class ViolationRow:
    province: str
    city: str
    org_raw: str
    mail_no: str
    pickup_name: str
    receive_time: str
    deliverer: str
    product: str
    reason: str


def read_summary_rows(path: str) -> list[SummaryRow]:
    """读取重点业务邮件投递情况监控汇总表（按支局/所/网点行）。"""
    sheet = XlsReader.open_sheet(path)
    header_row, headers = _find_header_row(
        sheet,
        (
            ("省份名称", "省份", "省"),
            ("收寄总量",),
            ("妥投总量",),
            ("未妥投总量",),
        ),
        path,
        "监控汇总",
    )
    province_col = _pick_column(
        headers, ("省份名称", "省份", "省"), "省份名称列"
    )
    org_col = _pick_column(headers, ("机构名称", "机构"), "机构名称列")
    received_col = _pick_column(headers, ("收寄总量",), "收寄总量列")
    delivered_col = _pick_column(headers, ("妥投总量",), "妥投总量列")
    undelivered_col = _pick_column(headers, ("未妥投总量",), "未妥投总量列")

    rows: list[SummaryRow] = []
    for row in range(header_row + 1, sheet.nrows):
        province = _cell_text(sheet.cell_value(row, province_col))
        if not province or province in TOTAL_ROW_NAMES:
            continue
        org_name = _cell_text(sheet.cell_value(row, org_col))
        if org_name in TOTAL_ROW_NAMES:
            continue
        rows.append(
            SummaryRow(
                province=province,
                org_name=org_name,
                received=XlsReader.parse_number(
                    sheet.cell_value(row, received_col)
                ),
                delivered=XlsReader.parse_number(
                    sheet.cell_value(row, delivered_col)
                ),
                undelivered=XlsReader.parse_number(
                    sheet.cell_value(row, undelivered_col)
                ),
            )
        )
    return rows


def read_detail_rows(path: str) -> list[DetailRow]:
    """读取重点业务邮件投递情况监控明细（全部省份一次导出）。"""
    sheet = XlsReader.open_sheet(path)
    header_row, headers = _find_header_row(
        sheet,
        (("邮件号",), ("投递省",), ("产品",)),
        path,
        "监控明细",
    )
    mail_col = _pick_column(headers, ("邮件号",), "邮件号列")
    product_col = _pick_column(headers, ("产品",), "产品列")
    attr_col = _pick_column(
        headers,
        ("投递机构板块属性", "投递机构版块属性"),
        "投递机构板块属性列",
    )
    province_col = _pick_column(headers, ("投递省",), "投递省列")
    city_col = _pick_column(headers, ("投递市",), "投递市列")
    org_col = _pick_column(headers, ("投递机构名称",), "投递机构名称列")
    org_code_col = _pick_column(
        headers, ("投递机构编码", "投递机构代码"), "投递机构代码列"
    )
    time_col = _pick_column(
        headers, ("未妥投信息反馈时间",), "未妥投信息反馈时间列"
    )
    reason_col = _pick_column(headers, ("未妥投原因",), "未妥投原因列")

    rows: list[DetailRow] = []
    for row in range(header_row + 1, sheet.nrows):
        mail_no = _cell_text(sheet.cell_value(row, mail_col))
        if not mail_no or mail_no in TOTAL_ROW_NAMES:
            continue
        product_raw = _cell_text(sheet.cell_value(row, product_col))
        rows.append(
            DetailRow(
                mail_no=mail_no,
                product_kind=strip_parentheses(product_raw),
                org_attr=_cell_text(sheet.cell_value(row, attr_col)),
                province=_cell_text(sheet.cell_value(row, province_col)),
                city=_cell_text(sheet.cell_value(row, city_col)),
                org_name=_cell_text(sheet.cell_value(row, org_col)),
                org_code=_cell_text(sheet.cell_value(row, org_code_col)),
                feedback_time=_cell_text(sheet.cell_value(row, time_col)),
                reason=_cell_text(sheet.cell_value(row, reason_col)),
            )
        )
    return rows


def read_violation_rows(path: str) -> list[ViolationRow]:
    """读取违规投交包裹柜自提点邮件统计表详情。"""
    sheet = XlsReader.open_sheet(path)
    header_row, headers = _find_header_row(
        sheet,
        (("省",), ("地市",), ("机构",), ("邮件号",)),
        path,
        "违规投递详情",
    )
    province_col = _pick_column(headers, ("省",), "省列")
    city_col = _pick_column(headers, ("地市",), "地市列")
    org_col = _pick_column(headers, ("机构",), "机构列")
    mail_col = _pick_column(headers, ("邮件号",), "邮件号列")
    pickup_col = _pick_column(headers, ("自提点名称",), "自提点名称列")
    receive_col = _pick_column(headers, ("接收时间",), "接收时间列")
    deliverer_col = _pick_column(headers, ("投递人员",), "投递人员列")
    product_col = _pick_column(
        headers, ("产品", "违规种类"), "产品/违规种类列"
    )
    try:
        reason_col = _pick_column(headers, ("违规原因",), "违规原因列")
    except ValueError:
        reason_col = None

    rows: list[ViolationRow] = []
    for row in range(header_row + 1, sheet.nrows):
        mail_no = _cell_text(sheet.cell_value(row, mail_col))
        if not mail_no or mail_no in TOTAL_ROW_NAMES:
            continue
        rows.append(
            ViolationRow(
                province=_cell_text(sheet.cell_value(row, province_col)),
                city=_cell_text(sheet.cell_value(row, city_col)),
                org_raw=_cell_text(sheet.cell_value(row, org_col)),
                mail_no=mail_no,
                pickup_name=_cell_text(sheet.cell_value(row, pickup_col)),
                receive_time=_cell_text(sheet.cell_value(row, receive_col)),
                deliverer=_cell_text(sheet.cell_value(row, deliverer_col)),
                product=_cell_text(sheet.cell_value(row, product_col)),
                reason=(
                    _cell_text(sheet.cell_value(row, reason_col))
                    if reason_col is not None
                    else ""
                ),
            )
        )
    return rows


# ---------------- 报表计算 ----------------

def _province_buckets(
    student_rows: Sequence[SummaryRow], letter_rows: Sequence[SummaryRow]
) -> dict[str, dict[str, list[float]]]:
    buckets: dict[str, dict[str, list[float]]] = {}
    for category, rows in (("student", student_rows), ("letter", letter_rows)):
        for row in rows:
            full = _canonical_province(row.province)
            if not full:
                slog.warning("YG-91 汇总表出现未知省份：%r", row.province)
                continue
            bucket = buckets.setdefault(
                full, {"student": [0.0, 0.0, 0.0], "letter": [0.0, 0.0, 0.0]}
            )
            record = bucket[category]
            record[0] += row.received
            record[1] += row.delivered
            record[2] += row.undelivered
    return buckets


def _totals_row(
    province: str, bucket: Mapping[str, Sequence[float]] | None
):
    if bucket is None:
        return [province] + [None] * (len(TOTALS_HEADERS) - 1)
    letter_in, letter_del, letter_und = bucket["letter"]
    student_in, student_del, student_und = bucket["student"]
    total_in = letter_in + student_in
    total_del = letter_del + student_del
    total_und = letter_und + student_und
    return [
        province,
        _num_out(letter_in),
        _num_out(letter_del),
        _num_out(letter_und),
        _rate_int(letter_del, letter_in),
        _num_out(student_in),
        _num_out(student_del),
        _num_out(student_und),
        _rate_int(student_del, student_in),
        _num_out(total_in),
        _num_out(total_del),
        _num_out(total_und),
        _rate_int(total_del, total_in),
    ]


def _org_display(province_full: str, org_name: str) -> str:
    """突出机构显示名：省份简称 + 机构名（去括号内容，已带省名不重复）。"""
    clean = strip_parentheses(org_name)
    if not clean:
        return ""
    short = short_province(province_full)
    if short and not clean.startswith(short) and not clean.startswith(province_full):
        return short + clean
    return clean


def _org_display_from_short(
    province_short: str, province_raw: str, org_name: str
) -> str:
    """明细表机构显示名：省份简称 + 机构名（去括号内容，已带省名不重复）。"""
    clean = strip_parentheses(org_name)
    if not clean:
        return ""
    if province_short and not clean.startswith(province_short) and not (
        province_raw and clean.startswith(province_raw)
    ):
        return province_short + clean
    return clean


def _format_qty(value: float) -> str:
    if abs(value - round(value)) < 1e-9:
        return str(int(round(value)))
    return ("%.2f" % value).rstrip("0").rstrip(".")


def build_notice_part1(
    student_rows: Sequence[SummaryRow], letter_rows: Sequence[SummaryRow]
) -> str:
    """第一段通报：投递环节总量 + 突出省份/机构前五。"""
    student_undelivered = sum(row.undelivered for row in student_rows)
    letter_undelivered = sum(row.undelivered for row in letter_rows)
    total_undelivered = student_undelivered + letter_undelivered

    province_counts: dict[str, float] = {}
    org_counts: dict[str, float] = {}
    for rows in (letter_rows, student_rows):
        for row in rows:
            full = _canonical_province(row.province)
            if not full:
                continue
            province_counts[full] = (
                province_counts.get(full, 0.0) + row.undelivered
            )
            name = _org_display(full, row.org_name)
            if name:
                org_counts[name] = org_counts.get(name, 0.0) + row.undelivered

    province_items = [
        (short_province(full), province_counts[full])
        for full in PROVINCES
        if province_counts.get(full, 0.0) > 0
    ]
    province_items.sort(key=lambda item: -item[1])
    province_items = province_items[:NOTICE_TOP_N]

    org_items = [
        (name, count) for name, count in org_counts.items() if count > 0
    ]
    org_items.sort(key=lambda item: -item[1])
    org_items = org_items[:NOTICE_TOP_N]

    def _items_text(items, template):
        if not items:
            return "无"
        return "、".join(
            template.format(name=name, count=_format_qty(count))
            for name, count in items
        ) + "、"

    return "\n".join(
        [
            NOTICE_PART1_TEMPLATE.format(
                total=_format_qty(total_undelivered),
                letter=_format_qty(letter_undelivered),
                student=_format_qty(student_undelivered),
            ),
            NOTICE_PROVINCE_HEADING
            + _items_text(province_items, NOTICE_PROVINCE_ITEM),
            NOTICE_ORG_HEADING + _items_text(org_items, NOTICE_ORG_ITEM),
        ]
    )


def _classify_violation(row: ViolationRow) -> str:
    """按违规原因分类：录取通知书 / 学生档案。"""
    text = (row.reason or "") + " " + (row.product or "")
    if "录取通知书" in text or "高录" in text or "通知书" in text:
        return "letter"
    if "学生档案" in text or "档案" in text:
        return "student"
    product = (row.product or "").strip()
    if "产品类" in product:
        return "letter"
    if "增值服务" in product:
        return "student"
    slog.warning(
        "YG-91 违规原因无法分类，按学生档案处理：原因=%r 产品=%r",
        row.reason,
        row.product,
    )
    return "student"


def _violation_org_display(row: ViolationRow) -> str:
    """违规通报机构名：省全称 + 原始机构名（已带省名不重复）。"""
    province = (row.province or "").strip()
    org = (row.org_raw or "").strip()
    if not province or not org:
        return org or province
    short = short_province(province)
    if org.startswith(province) or (short and org.startswith(short)):
        return org
    return province + org


def build_notice_part2(detail_rows: Sequence[DetailRow]) -> str:
    """第二段通报：sheet3 超24小时明细_筛选后数据 的投递环节统计。"""
    total = len(detail_rows)
    letter_count = sum(
        1
        for row in detail_rows
        if "录取通知书" in (row.product_kind or "")
    )
    student_count = sum(
        1
        for row in detail_rows
        if "学生档案" in (row.product_kind or "")
    )

    province_counts: dict[str, int] = {}
    org_counts: dict[str, int] = {}
    for row in detail_rows:
        short = province_short_from_text(row.province)
        if short:
            province_counts[short] = province_counts.get(short, 0) + 1
        name = _org_display_from_short(short, row.province, row.org_name)
        if name:
            org_counts[name] = org_counts.get(name, 0) + 1

    province_items = sorted(
        province_counts.items(), key=lambda item: -item[1]
    )[:NOTICE_TOP_N]
    org_items = sorted(org_counts.items(), key=lambda item: -item[1])[
        :NOTICE_TOP_N
    ]

    def _items_text(items, template):
        if not items:
            return "无"
        return "、".join(
            template.format(name=name, count=_format_qty(count))
            for name, count in items
        ) + "、"

    return "\n".join(
        [
            NOTICE_PART1_TEMPLATE.format(
                total=_format_qty(total),
                letter=_format_qty(letter_count),
                student=_format_qty(student_count),
            ),
            NOTICE_PROVINCE_HEADING
            + _items_text(province_items, NOTICE_PROVINCE_ITEM),
            NOTICE_ORG_HEADING + _items_text(org_items, NOTICE_ORG_ITEM),
        ]
    )


def build_notice_part3(
    data_date: str, violation_rows: Sequence[ViolationRow]
) -> str:
    """第三段通报：违规投交包裹柜/自提点（查询日期为 data_date - 1）。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10]) - dt.timedelta(
        days=1
    )
    total = len(violation_rows)

    province_counts: dict[str, int] = {}
    letter_counts: dict[str, int] = {}
    student_counts: dict[str, int] = {}
    for row in violation_rows:
        short = short_province(row.province) or (row.province or "").strip()
        if short:
            province_counts[short] = province_counts.get(short, 0) + 1
        name = _violation_org_display(row)
        if not name:
            continue
        category = _classify_violation(row)
        bucket = letter_counts if category == "letter" else student_counts
        bucket[name] = bucket.get(name, 0) + 1

    def _sorted_items(counts):
        items = list(counts.items())
        items.sort(key=lambda item: -item[1])
        return items

    province_text = (
        "、".join(
            "%s（%s件）" % (name, _format_qty(count))
            for name, count in _sorted_items(province_counts)
        )
        or "无"
    )
    letter_text = (
        "、".join(
            "%s（%s件）" % (name, _format_qty(count))
            for name, count in _sorted_items(letter_counts)
        )
        or "无"
    )
    student_text = (
        "、".join(
            "%s——%s件" % (name, _format_qty(count))
            for name, count in _sorted_items(student_counts)
        )
        or "无"
    )
    return "\n".join(
        [
            NOTICE_VIOLATION_TITLE,
            "",
            NOTICE_VIOLATION_LEAD.format(
                month=day.month,
                day=day.day,
                total=_format_qty(total),
                provinces=province_text,
            ),
            NOTICE_VIOLATION_LETTER_HEADING,
            "   " + letter_text + (" " if letter_text == "无" else ""),
            NOTICE_VIOLATION_STUDENT_HEADING,
            "   " + student_text + (" " if student_text == "无" else ""),
        ]
    )


def _write_rows(ws, headers: Sequence[str], rows: Iterable[Sequence[object]]):
    for col, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=header)
    for row_index, values in enumerate(rows, start=2):
        for col_index, value in enumerate(values, start=1):
            if value is None or value == "":
                continue
            ws.cell(row=row_index, column=col_index, value=value)


def _detail_output_rows(rows: Sequence[DetailRow]):
    out = []
    for index, row in enumerate(rows, start=1):
        out.append(
            [
                index,
                row.mail_no,
                row.product_kind,
                row.org_attr,
                row.province,
                row.city,
                row.org_name,
                row.org_code,
                row.feedback_time,
                row.reason,
            ]
        )
    return out


def _violation_output_rows(rows: Sequence[ViolationRow]):
    return [
        [
            row.province,
            row.city,
            strip_parentheses(row.org_raw),
            row.mail_no,
            row.pickup_name,
            row.receive_time,
            row.deliverer,
            row.product,
        ]
        for row in rows
    ]


@dataclass
class ReportResult:
    output_path: str
    part1: str
    part2: str
    part3: str
    notice_text: str
    stats: dict[str, object] = field(default_factory=dict)


def build_report(
    data_date: str,
    *,
    student_path: str,
    letter_path: str,
    detail_path: str,
    violation_path: str,
    output_path: str,
) -> ReportResult:
    """读取四张原始表，生成结果工作簿并返回三段通报文字。"""
    for label, path in (
        ("学生档案汇总表", student_path),
        ("录取通知书汇总表", letter_path),
        ("监控明细表", detail_path),
        ("违规投递详情表", violation_path),
    ):
        if not os.path.isfile(path):
            raise FileNotFoundError("YG-91 缺少%s：%s" % (label, path))

    student_rows = read_summary_rows(student_path)
    letter_rows = read_summary_rows(letter_path)
    detail_rows = read_detail_rows(detail_path)
    violation_rows = read_violation_rows(violation_path)

    buckets = _province_buckets(student_rows, letter_rows)
    totals_rows = [
        _totals_row(province, buckets.get(province)) for province in PROVINCES
    ]
    filtered_detail_rows = [
        row
        for row in detail_rows
        if (row.reason or "").strip() in DETAIL_FILTER_REASONS
    ]

    part1 = build_notice_part1(student_rows, letter_rows)
    part2 = build_notice_part2(filtered_detail_rows)
    part3 = build_notice_part3(data_date, violation_rows)
    notice_text = part1 + "\n\n" + part2 + "\n\n" + part3

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_TOTALS
    _write_rows(ws, TOTALS_HEADERS, totals_rows)

    ws = wb.create_sheet(SHEET_DETAIL_ALL)
    _write_rows(
        ws, DETAIL_HEADERS, _detail_output_rows(detail_rows)
    )

    ws = wb.create_sheet(SHEET_DETAIL_FILTERED)
    _write_rows(
        ws, DETAIL_HEADERS, _detail_output_rows(filtered_detail_rows)
    )

    ws = wb.create_sheet(SHEET_VIOLATION)
    _write_rows(ws, VIOLATION_HEADERS, _violation_output_rows(violation_rows))

    ws = wb.create_sheet(SHEET_NOTICE)
    ws["A1"] = part1
    ws["A7"] = part2
    ws["A13"] = part3

    parent = os.path.dirname(output_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    wb.save(output_path)
    stats = {
        "detail_rows": len(detail_rows),
        "filtered_rows": len(filtered_detail_rows),
        "violation_rows": len(violation_rows),
        "total_undelivered": sum(row.undelivered for row in student_rows)
        + sum(row.undelivered for row in letter_rows),
    }
    slog.info(
        "YG-91 结果文件已生成：%s detail_rows=%d filtered_rows=%d violation_rows=%d",
        output_path,
        stats["detail_rows"],
        stats["filtered_rows"],
        stats["violation_rows"],
    )
    return ReportResult(
        output_path=output_path,
        part1=part1,
        part2=part2,
        part3=part3,
        notice_text=notice_text,
        stats=stats,
    )


def read_notice_text(result_path: str) -> str:
    """从已生成的结果文件 sheet「文字」回读三段通报正文。"""
    if not os.path.isfile(result_path):
        return ""
    wb = openpyxl.load_workbook(result_path, data_only=True, read_only=True)
    try:
        if SHEET_NOTICE not in wb.sheetnames:
            return ""
        ws = wb[SHEET_NOTICE]
        part1 = ws["A1"].value or ""
        part2 = ws["A7"].value or ""
        part3 = ws["A13"].value or ""
        return "\n\n".join(str(x) for x in (part1, part2, part3) if x)
    finally:
        wb.close()
