# -*- coding: utf-8 -*-
"""GN-36 落盘、报告月规划与文件命名。

月报口径（对齐 AGENTS.md §6.3）：落盘键 = 报告月 1 号（yyyy-MM-01）。
留空取运行日的上一自然月 1 号；已齐跳过；手工指定报告月 1 号即强制重做。
"""
from __future__ import annotations

import datetime as dt
import os
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_36._const import (
    RAW_FILE_TEMPLATE,
    TABLE_CANDIDATE_EXTENSIONS,
    TABLE_DEFAULT_EXTENSIONS,
    TABLE_KEYS,
    TABLE_LABELS,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_36._config import IntranetConfig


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
            "GN-36 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "GN-36 月报「数据日期」必须填目标报告月的1号，收到 %s"
            % day.isoformat()
        )
    return day.strftime("%Y-%m-%d")


def report_month_bounds(data_date: str) -> tuple[str, str]:
    """报告月首末日 (yyyy-MM-01, yyyy-MM-末)。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    if start.month == 12:
        end = dt.date(start.year, 12, 31)
    else:
        end = dt.date(start.year, start.month + 1, 1) - dt.timedelta(days=1)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def report_month_param(data_date: str) -> str:
    """查询条件「月份」，形如 2026-11。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y-%m")


def report_month_compact(data_date: str) -> str:
    """年月紧凑格式，形如 202611（文件名与查询字段用）。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{报告月1号}/``（work_dir 已含 GN-36）。"""
    return os.path.join(work_dir, require_report_month_start(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    """报告月全流程完成（ready.flag）。"""
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def table_file_stem(data_date: str, table_key: str) -> str:
    """``客户量收分析报表_<类别>_<YYYYMM>``（不含扩展名）。"""
    label = TABLE_LABELS.get(table_key)
    if not label:
        raise ValueError("GN-36 未知原始表：%r" % (table_key,))
    return RAW_FILE_TEMPLATE.format(
        label=label,
        month=report_month_compact(data_date),
        ext="",
    )


def table_file_name(
    data_date: str, table_key: str, ext: str | None = None
) -> str:
    """原始表文件名；未指定扩展名时用样例默认格式。"""
    suffix = (ext or TABLE_DEFAULT_EXTENSIONS.get(table_key) or ".csv").strip()
    if not suffix.startswith("."):
        suffix = "." + suffix
    return table_file_stem(data_date, table_key) + suffix


def table_path(
    folder: str, data_date: str, table_key: str, ext: str | None = None
) -> str:
    return os.path.join(folder, table_file_name(data_date, table_key, ext))


def table_candidate_paths(
    folder: str, data_date: str, table_key: str
) -> tuple[str, ...]:
    """同一条目可能的落盘路径（CSV / XLS 分支扩展名）。"""
    extensions = TABLE_CANDIDATE_EXTENSIONS.get(table_key) or (".csv", ".xls")
    return tuple(
        os.path.join(folder, table_file_stem(data_date, table_key) + ext)
        for ext in extensions
    )


def find_table_path(
    folder: str, data_date: str, table_key: str
) -> str | None:
    """返回已有且有效的原始表路径；没有则 None。"""
    from sudi_rpa.scenarios.gn_36._export import validate_raw_table

    for path in table_candidate_paths(folder, data_date, table_key):
        if validate_raw_table(path):
            return path
    return None


def raw_table_paths(folder: str, data_date: str) -> dict[str, str]:
    """已有且有效的三张原始表：{表键: 路径}。"""
    out: dict[str, str] = {}
    for table_key in TABLE_KEYS:
        path = find_table_path(folder, data_date, table_key)
        if path:
            out[table_key] = path
    return out


def tables_complete(folder: str, data_date: str) -> bool:
    """三张原始表都已落盘且内容有效。"""
    return all(
        find_table_path(folder, data_date, table_key)
        for table_key in TABLE_KEYS
    )


def remove_table_files(folder: str, data_date: str, table_key: str) -> None:
    """删除某张原始表的所有候选落盘文件（重试/强制重做前清理）。"""
    if not folder:
        return
    for path in table_candidate_paths(folder, data_date, table_key):
        if os.path.isfile(path):
            try:
                os.remove(path)
            except OSError:
                pass


def plan_data_dates(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[str]:
    """手工：报告月 1 号列表（强制重做，不因 ready 过滤）。

    留空：当期报告月（上一自然月）1 号；已有 ready 则空。
    """
    manual = [
        str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()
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
