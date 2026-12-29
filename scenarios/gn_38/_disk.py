# -*- coding: utf-8 -*-
"""GN-38 落盘、报告月规划、文件命名、原始表校验与幂等。"""
from __future__ import annotations

import datetime as dt
import html
import os
import re
import shutil
import zipfile
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_38._const import (
    DOWNLOADED_FLAG_NAME,
    MERGED_FILE_NAME,
    MODE_LABELS,
    MODE_MARKER_NAME,
    MODE_ORDER,
    MODE_POST,
    PROCESSED_FLAG_NAME,
    RAW_FILE_TEMPLATE,
    READY_FLAG_NAME,
    TABLE_SPECS,
    TableSpec,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_38._config import IntranetConfig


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
            "GN-38 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "GN-38 月报「数据日期」必须填目标报告月的1号，收到 %s"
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


def report_month_param(data_date: str) -> str:
    """查询条件月份，形如 202611（事后 monthCode）。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def report_day_bounds_param(data_date: str) -> tuple[str, str]:
    """查询条件起止日，形如 (20261101, 20261130)（事中 dayCode）。"""
    start_text, end_text = report_month_bounds(data_date)
    return start_text.replace("-", ""), end_text.replace("-", "")


def report_month_compact(data_date: str) -> str:
    """年月紧凑格式，形如 202611（用于文件名）。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def report_period_label(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%04d年%d月" % (start.year, start.month)


def mode_label(mode: str) -> str:
    return MODE_LABELS.get(mode, mode)


# ---------------------------------------------------------------------------
# 目录 / 文件名
# ---------------------------------------------------------------------------

def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, require_report_month_start(data_date))


def raw_file_name(
    mode: str, spec: TableSpec, data_date: str
) -> str:
    template = RAW_FILE_TEMPLATE.get(mode)
    if not template:
        raise ValueError("GN-38 未知数据来源：%r" % (mode,))
    return template.format(
        label=spec.label,
        yyyymm=report_month_compact(data_date),
    )


def raw_path(
    folder: str, mode: str, spec: TableSpec, data_date: str
) -> str:
    return os.path.join(folder, raw_file_name(mode, spec, data_date))


def raw_paths(folder: str, mode: str, data_date: str) -> list[str]:
    return [
        raw_path(folder, mode, spec, data_date) for spec in TABLE_SPECS
    ]


def merged_file_name(mode: str) -> str:
    name = MERGED_FILE_NAME.get(mode)
    if not name:
        raise ValueError("GN-38 未知数据来源：%r" % (mode,))
    return name


def merged_path(folder: str, mode: str) -> str:
    return os.path.join(folder, merged_file_name(mode))


def mode_marker_path(folder: str) -> str:
    return os.path.join(folder, MODE_MARKER_NAME)


def read_mode(folder: str) -> str:
    path = mode_marker_path(folder)
    if not os.path.isfile(path):
        return ""
    try:
        with open(path, "r", encoding="utf-8") as handle:
            text = handle.read().strip().lower()
    except OSError:
        return ""
    return text if text in MODE_ORDER else ""


def write_mode(folder: str, mode: str) -> str:
    if mode not in MODE_ORDER:
        raise ValueError("GN-38 未知数据来源：%r" % (mode,))
    os.makedirs(folder, exist_ok=True)
    path = mode_marker_path(folder)
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(mode + "\n")
    return path


# ---------------------------------------------------------------------------
# 下载结果校验（xlsx）
# ---------------------------------------------------------------------------

_ROW_RE = re.compile(r"<(?:\w+:)?row\b", re.I)
_CELL_RE = re.compile(r"<(?:\w+:)?c\b", re.I)
_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"\s+")
_SHEET_NAME_RE = re.compile(r'<sheet\b[^>]*\bname="([^"]*)"', re.I)


def _normalize_text(value: str) -> str:
    return _WS_RE.sub("", str(value or ""))


def _xlsx_plain_text(path: str) -> tuple[str, str]:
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
        parts: list[str] = []
        row_count = 0
        cell_count = 0
        for sheet_name in sheet_candidates[:1]:
            sheet_xml = archive.read(sheet_name).decode(
                "utf-8", errors="replace"
            )
            parts.append(sheet_xml)
            row_count += len(_ROW_RE.findall(sheet_xml))
            cell_count += len(_CELL_RE.findall(sheet_xml))
        if "xl/sharedStrings.xml" in names:
            parts.append(
                archive.read("xl/sharedStrings.xml").decode(
                    "utf-8", errors="replace"
                )
            )
        plain = html.unescape(_TAG_RE.sub(" ", "\n".join(parts)))
    return plain, "%d:%d" % (row_count, cell_count)


def validate_table_xlsx(path: str) -> list[str]:
    """校验平台导出的原始表，返回失败原因（空=通过）。"""
    reasons: list[str] = []
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        return ["无法读取文件大小：%s" % exc]
    if size < 256:
        return ["文件过小（%d 字节）" % size]
    try:
        plain, counts = _xlsx_plain_text(path)
    except (OSError, ValueError, zipfile.BadZipFile, KeyError) as exc:
        return ["无法解析为有效 xlsx：%s" % exc]
    row_count, cell_count = (int(x) for x in counts.split(":"))
    if row_count < 3:
        reasons.append("数据行数不足：实际 %d 行" % row_count)
    if cell_count < 12:
        reasons.append("数据列/单元格不足：实际 %d 个单元格" % cell_count)
    norm = _normalize_text(plain)
    for token in ("机构", "产品种类"):
        if _normalize_text(token) not in norm:
            reasons.append("缺少关键表头：%s" % token)
    return reasons


def is_valid_table_xlsx(path: str) -> bool:
    return not validate_table_xlsx(path)


def missing_tables(
    folder: str, mode: str, data_date: str
) -> list[TableSpec]:
    missing: list[TableSpec] = []
    for spec in TABLE_SPECS:
        path = raw_path(folder, mode, spec, data_date)
        if is_valid_table_xlsx(path):
            continue
        missing.append(spec)
    return missing


def tables_complete(
    folder: str, mode: str, data_date: str
) -> bool:
    return not missing_tables(folder, mode, data_date)


def _sheet_names(path: str) -> list[str]:
    with zipfile.ZipFile(path, "r") as archive:
        workbook = archive.read("xl/workbook.xml").decode(
            "utf-8", errors="replace"
        )
    return [
        html.unescape(name)
        for name in _SHEET_NAME_RE.findall(workbook)
    ]


def expected_sheet_names(data_date: str, mode: str = MODE_POST) -> list[str]:
    def _title(value: str) -> str:
        text = re.sub(r"[\\/*?:\[\]]", "", str(value or "").strip())
        return (text or "Sheet")[:31]

    return [
        _title(os.path.splitext(raw_file_name(mode, spec, data_date))[0])
        for spec in TABLE_SPECS
    ]


def is_valid_merged_xlsx(
    path: str, data_date: str, mode: str = MODE_POST
) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        if os.path.getsize(path) < 256:
            return False
        with zipfile.ZipFile(path, "r") as archive:
            if archive.testzip() is not None:
                return False
        return _sheet_names(path) == expected_sheet_names(data_date, mode)
    except (OSError, KeyError, ValueError, zipfile.BadZipFile):
        return False


def merged_complete(
    folder: str, mode: str, data_date: str
) -> bool:
    return is_valid_merged_xlsx(
        merged_path(folder, mode), data_date, mode
    )


def download_complete(folder: str, data_date: str) -> bool:
    """四张原始表已按本次来源落齐且来源标记存在。"""
    mode = read_mode(folder)
    if not mode:
        return False
    return tables_complete(folder, mode, data_date)


# ---------------------------------------------------------------------------
# 幂等 / 手工重做 / 报告月规划
# ---------------------------------------------------------------------------

def is_ready(work_dir: str, data_date: str) -> bool:
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, READY_FLAG_NAME))


def clear_scene_outputs(work_dir: str, data_date: str) -> None:
    """手工指定报告月重做：清该月的原始表、合并文件、状态标记与发信记录。"""
    folder = scene_day_dir(work_dir, data_date)
    for mode in MODE_ORDER:
        for path in raw_paths(folder, mode, data_date):
            for candidate in (
                path,
                path + ".part",
                path + ".tmp",
            ):
                if not os.path.isfile(candidate):
                    continue
                try:
                    os.remove(candidate)
                except OSError:
                    pass
        merged = merged_path(folder, mode)
        for candidate in (merged, merged + ".part", merged + ".tmp"):
            if not os.path.isfile(candidate):
                continue
            try:
                os.remove(candidate)
            except OSError:
                pass
    if os.path.isdir(folder):
        for name in (
            READY_FLAG_NAME,
            PROCESSED_FLAG_NAME,
            DOWNLOADED_FLAG_NAME,
            MODE_MARKER_NAME,
        ):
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
