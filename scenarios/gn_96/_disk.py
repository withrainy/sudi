# -*- coding: utf-8 -*-
"""GN-96 落盘目录、报告月/文件名推导、原始表校验与幂等。"""
from __future__ import annotations

import datetime as dt
import html
import os
import re
import shutil
import zipfile
from typing import TYPE_CHECKING, Any

from sudi_rpa.scenarios.gn_96._const import (
    AGREE_DIR_NAME,
    AGREE_FILE_TEMPLATE,
    AGREE_SPECS,
    AGREE_TABLE_COUNT,
    OUTPUT_ROOT_PARTS,
    REPORT_TITLE_AGREE,
    REPORT_TITLE_TREND,
    TABLE_COUNT,
    TABLE_SPECS,
    TREND_DIR_NAME,
    TREND_FILE_TEMPLATE,
    TREND_SPECS,
    TREND_TABLE_COUNT,
    TableSpec,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_96._config import IntranetConfig


# ---------------------------------------------------------------------------
# 报告月 / 数据日期
# ---------------------------------------------------------------------------

def report_month_start_for_run(run_day: dt.date | None = None) -> dt.date:
    """运行日对应的默认报告月：上一自然月的 1 号。"""
    day = run_day or dt.date.today()
    last = day.replace(day=1) - dt.timedelta(days=1)
    return dt.date(last.year, last.month, 1)


def require_report_month_start(day_text: str) -> str:
    """校验并归一化报告月 1 号（yyyy-MM-01）。"""
    text = (day_text or "").strip()[:10]
    try:
        day = dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(
            "GN-96 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "GN-96 月报「数据日期」必须填目标报告月的1号，收到 %s"
            % day.isoformat()
        )
    return day.strftime("%Y-%m-%d")


def report_month_bounds(data_date: str) -> tuple[str, str]:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    if start.month == 12:
        end = dt.date(start.year, 12, 31)
    else:
        end = dt.date(start.year, start.month + 1, 1) - dt.timedelta(days=1)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def _month_for(data_date: str, year_offset: int = 0) -> dt.date:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return dt.date(start.year + int(year_offset), start.month, 1)


def report_month_param(data_date: str, year_offset: int = 0) -> str:
    """查询条件月份，形如 2026-11；year_offset=-1 为去年同期。"""
    return _month_for(data_date, year_offset).strftime("%Y-%m")


def report_month_compact(data_date: str, year_offset: int = 0) -> str:
    """年月紧凑格式，形如 202611（用于文件名）。"""
    return _month_for(data_date, year_offset).strftime("%Y%m")


def report_period_label(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%04d年%d月" % (start.year, start.month)


# ---------------------------------------------------------------------------
# 目录 / 文件名
# ---------------------------------------------------------------------------

def output_root_for_base(base: str) -> str:
    """基础文件夹路径 → 本需求输出根目录：``{base}/RPA/CRM客户明细表``。"""
    text = (base or "").strip()
    if not text:
        return os.path.join(*OUTPUT_ROOT_PARTS)
    return os.path.join(text, *OUTPUT_ROOT_PARTS)


def agree_dir(work_dir: str) -> str:
    return os.path.join(work_dir, AGREE_DIR_NAME)


def trend_dir(work_dir: str) -> str:
    return os.path.join(work_dir, TREND_DIR_NAME)


def family_dir(work_dir: str, family: str) -> str:
    if family == "agree":
        return agree_dir(work_dir)
    if family == "trend":
        return trend_dir(work_dir)
    raise ValueError("GN-96 未知报表族：%r" % (family,))


def month_output_dir(work_dir: str, data_date: str) -> str:
    """按报告月隔离的业务文件目录：``{work_dir}/{yyyy-MM}``。"""
    return os.path.join(work_dir, report_month_param(data_date))


def family_month_dir(
    work_dir: str, family: str, data_date: str
) -> str:
    """按「报表族 / 报告月」隔离的业务文件目录。"""
    return os.path.join(
        family_dir(work_dir, family), report_month_param(data_date)
    )


def agree_month_dir(work_dir: str, data_date: str) -> str:
    return family_month_dir(work_dir, "agree", data_date)


def trend_month_dir(work_dir: str, data_date: str) -> str:
    return family_month_dir(work_dir, "trend", data_date)


STATE_DIR_NAME = ".state"


def state_dir(work_dir: str, data_date: str) -> str:
    """按报告月隔离的幂等/发信状态目录（不污染业务文件目录）。"""
    return os.path.join(
        work_dir, STATE_DIR_NAME, report_month_compact(data_date)
    )


def table_file_name(spec: TableSpec, data_date: str) -> str:
    if spec.family == "agree":
        template = AGREE_FILE_TEMPLATE
    elif spec.family == "trend":
        template = TREND_FILE_TEMPLATE
    else:  # pragma: no cover - 常量固定
        raise ValueError("GN-96 未知报表族：%r" % (spec.family,))
    return template.format(
        label=spec.category.label,
        yyyymm=report_month_compact(data_date, spec.year_offset),
    )


def table_path(work_dir: str, spec: TableSpec, data_date: str) -> str:
    return os.path.join(
        family_month_dir(work_dir, spec.family, data_date),
        table_file_name(spec, data_date),
    )


def table_paths(work_dir: str, data_date: str) -> list[str]:
    return [table_path(work_dir, spec, data_date) for spec in TABLE_SPECS]


def agree_paths(work_dir: str, data_date: str) -> list[str]:
    return [table_path(work_dir, spec, data_date) for spec in AGREE_SPECS]


def trend_paths(work_dir: str, data_date: str) -> list[str]:
    return [table_path(work_dir, spec, data_date) for spec in TREND_SPECS]


# ---------------------------------------------------------------------------
# 下载结果校验（xlsx）
# ---------------------------------------------------------------------------

_ROW_RE = re.compile(r"<(?:\w+:)?row\b", re.I)
_CELL_RE = re.compile(r"<(?:\w+:)?c\b", re.I)
_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"\s+")


def _normalize_text(value: Any) -> str:
    return _WS_RE.sub("", str(value or ""))


def _xlsx_sheet_plain_text(path: str) -> tuple[str, str]:
    """返回 (第一个 sheet 的原始 XML, 含 sharedStrings 的去标签文本)。"""
    with zipfile.ZipFile(path, "r") as archive:
        names = set(archive.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("缺少 xl/workbook.xml")
        sheet_candidates = sorted(
            name
            for name in names
            if name.startswith("xl/worksheets/sheet")
            and name.endswith(".xml")
        )
        if not sheet_candidates:
            raise ValueError("xlsx 没有 worksheet")
        sheet_name = sheet_candidates[0]
        sheet_xml = archive.read(sheet_name).decode("utf-8", errors="replace")
        parts = [sheet_xml]
        if "xl/sharedStrings.xml" in names:
            parts.append(
                archive.read("xl/sharedStrings.xml").decode(
                    "utf-8", errors="replace"
                )
            )
    plain = html.unescape(_TAG_RE.sub(" ", "\n".join(parts)))
    return sheet_xml, plain


def validate_table_xlsx(
    path: str, spec: TableSpec, data_date: str = ""
) -> list[str]:
    """校验原始导出表，返回失败原因列表（空列表 = 通过）。

    只读取 zip 中的 sheet1/sharedStrings 并匹配标题与关键列头，
    避免把体量很大的原始表整本载入内存。
    """
    reasons: list[str] = []
    if spec is None or spec.family not in ("agree", "trend"):
        return ["未知原始表：%r" % (spec,)]
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        return ["无法读取文件大小：%s" % exc]
    if size < 256:
        return ["文件过小（%d 字节）" % size]
    try:
        sheet_xml, plain = _xlsx_sheet_plain_text(path)
    except (OSError, ValueError, zipfile.BadZipFile, KeyError) as exc:
        return ["无法解析为有效 xlsx：%s" % exc]
    norm = _normalize_text(plain)
    row_count = len(_ROW_RE.findall(sheet_xml))
    cell_count = len(_CELL_RE.findall(sheet_xml))
    if row_count < 3:
        reasons.append("数据行数不足：实际 %d 行" % row_count)
    if cell_count < 12:
        reasons.append("数据列/单元格不足：实际 %d 个单元格" % cell_count)

    if spec.family == "agree":
        title = REPORT_TITLE_AGREE
        required = ("省份编码", "网点机构", "协议客户名称")
        optional_metric = ("业务量(件)", "业务量（件）")
    else:
        title = REPORT_TITLE_TREND
        required = ("省份编码", "省份名称", "活跃法定客户数", "业务收入")
        optional_metric = ()
    alt_title = title.replace("（", "(").replace("）", ")")
    if _normalize_text(title) not in norm and _normalize_text(alt_title) not in norm:
        reasons.append("标题不符：缺少 %s" % title)
    for token in required:
        if _normalize_text(token) not in norm:
            reasons.append("缺少关键表头：%s" % token)
    if optional_metric and not any(
        _normalize_text(token) in norm for token in optional_metric
    ):
        reasons.append("缺少指标表头：业务量(件)")

    if data_date:
        try:
            require_report_month_start(data_date)
        except ValueError as exc:
            reasons.append(str(exc))
    return reasons


def is_valid_table_xlsx(
    path: str, spec: TableSpec, data_date: str = ""
) -> bool:
    return not validate_table_xlsx(path, spec, data_date)


def missing_tables(work_dir: str, data_date: str) -> list[TableSpec]:
    missing: list[TableSpec] = []
    for spec in TABLE_SPECS:
        path = table_path(work_dir, spec, data_date)
        if is_valid_table_xlsx(path, spec, data_date):
            continue
        missing.append(spec)
    return missing


def tables_complete(work_dir: str, data_date: str) -> bool:
    if (
        len(AGREE_SPECS) != AGREE_TABLE_COUNT
        or len(TREND_SPECS) != TREND_TABLE_COUNT
        or len(TABLE_SPECS) != TABLE_COUNT
    ):
        return False
    return not missing_tables(work_dir, data_date)


# ---------------------------------------------------------------------------
# 幂等 / 手工重做
# ---------------------------------------------------------------------------

def is_ready(work_dir: str, data_date: str) -> bool:
    return os.path.isfile(os.path.join(state_dir(work_dir, data_date), "ready.flag"))


def clear_scene_outputs(work_dir: str, data_date: str) -> None:
    """手工指定报告月重做：清该报告月的 24 张表、状态标记与发信记录。"""
    for path in table_paths(work_dir, data_date):
        for candidate in (
            path,
            path + ".part",
            path + ".invalid.xlsx",
            path + ".tmp",
        ):
            if not os.path.isfile(candidate):
                continue
            try:
                os.remove(candidate)
            except OSError:
                pass
    for folder_path in {
        os.path.dirname(path) for path in table_paths(work_dir, data_date)
    }:
        try:
            if os.path.isdir(folder_path) and not os.listdir(folder_path):
                os.rmdir(folder_path)
        except OSError:
            pass
    folder = state_dir(work_dir, data_date)
    if os.path.isdir(folder):
        for name in ("ready.flag", "processed.flag", "downloaded.flag"):
            path = os.path.join(folder, name)
            if os.path.isfile(path):
                try:
                    os.remove(path)
                except OSError:
                    pass
        mail_dir = os.path.join(folder, ".mail_sent")
        if os.path.isdir(mail_dir):
            shutil.rmtree(mail_dir, ignore_errors=True)


def plan_data_dates(
    config: "IntranetConfig",
    *,
    today: dt.date | None = None,
) -> list[str]:
    manual = [
        str(day).strip()[:10]
        for day in (config.data_dates or ())
        if str(day).strip()
    ]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_report_month_start(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out
    latest_text = report_month_start_for_run(today).strftime("%Y-%m-%d")
    if is_ready(config.work_dir, latest_text):
        return []
    return [latest_text]
