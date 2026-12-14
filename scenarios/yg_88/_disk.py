# -*- coding: utf-8 -*-
"""YG-88 落盘与数据日规划：三张原始表 + 通报文字，按数据日目录幂等。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.scenarios.yg_88._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    NOTICE_FILE_NAME,
    REPORT_TITLE,
    STAT_END_OFFSET_DAYS,
    STAT_WINDOW_DAYS,
    TABLE_NAME_TEMPLATE,
    TABLE_SUFFIXES,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.yg_88._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def data_date_for_run(run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS) -> str:
    """运行日 → 数据日（yyyy-MM-dd）。"""
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def yyyymmdd(data_date: str) -> str:
    """'2026-12-10' → '20261210'（文件名用）。"""
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text).strftime("%Y%m%d")
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{数据日}/``（work_dir 已含 YG-88）。"""
    return os.path.join(work_dir, (data_date or "").strip()[:10])


def table_file_name(data_date: str, suffix: str) -> str:
    """``自提点取件异常情况监控表（含包裹柜）yyyyMMdd_按省份.xls``。"""
    return TABLE_NAME_TEMPLATE % (REPORT_TITLE, yyyymmdd(data_date), suffix)


def table_path(folder: str, data_date: str, suffix: str) -> str:
    """某数据日目录下的三张原始表路径。"""
    return os.path.join(folder, table_file_name(data_date, suffix))


def notice_path(folder: str) -> str:
    """某数据日目录下的通报文字路径。"""
    return os.path.join(folder, NOTICE_FILE_NAME)


def stat_window(data_date: str) -> tuple[str, str]:
    """统计窗口 (起始日, 结束日)：结束日 = 数据日 − 7，起始日 = 结束日 − 29。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    end = day - dt.timedelta(days=STAT_END_OFFSET_DAYS)
    start = end - dt.timedelta(days=STAT_WINDOW_DAYS - 1)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def is_ready(work_dir: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
    return os.path.isfile(os.path.join(scene_day_dir(work_dir, data_date), "ready.flag"))


def tables_complete(folder: str, data_date: str) -> bool:
    """三张原始表都已落盘且内容有效（登录页 HTML 不算有效）。"""
    return all(
        is_valid_download_file(table_path(folder, data_date, suffix))
        for suffix in TABLE_SUFFIXES
    )


def list_ready_dates(work_dir: str) -> set[str]:
    """``work_dir`` 下已有 ``ready.flag`` 的数据日。"""
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return set()
    out: set[str] = set()
    for name in os.listdir(root):
        if not _DAY_DIR_RE.match(name):
            continue
        if os.path.isfile(os.path.join(root, name, "ready.flag")):
            out.add(name)
    return out


def plan_data_dates(config: "IntranetConfig") -> list[str]:
    """手工指定（可多日）则按给定列表；否则自动规划（对齐 AGENTS.md §6.4）：

    - 盘上**完全没有** ready：只跑当前应跑日一次，不扫满近窗；
    - 已有历史 ready：从 ``max(近窗起点, 最早就绪日)`` 扫到当前应跑日，只补缺口。
    """
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10 or day in seen:
                continue
            seen.add(day)
            out.append(day)
        return out

    today = dt.date.today()
    latest = today - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    latest_text = latest.strftime("%Y-%m-%d")
    ready = list_ready_dates(config.work_dir)

    if not ready:
        return [latest_text]

    earliest = min(dt.date.fromisoformat(d) for d in ready)
    lookback_start = latest - dt.timedelta(days=BACKFILL_LOOKBACK_DAYS - 1)
    first = max(lookback_start, earliest)

    out: list[str] = []
    day = first
    while day <= latest:
        text = day.strftime("%Y-%m-%d")
        if text not in ready:
            out.append(text)
        day += dt.timedelta(days=1)
    return out
