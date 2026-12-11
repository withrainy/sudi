# -*- coding: utf-8 -*-
"""GN-34 落盘与区间规划：日报近窗补缺 + 月报单月幂等。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_34._const import (
    BACKFILL_LOOKBACK_DAYS,
    CSV_NAME_DAILY,
    CSV_NAME_MONTHLY,
    DEFAULT_OFFSET_DAYS,
)
from sudi_rpa.scenarios.gn_34._export import is_valid_detail_csv

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_34._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_PERIOD_DIR_RE = re.compile(
    r"^(\d{4}-\d{2}-\d{2})(?:_(\d{4}-\d{2}-\d{2}))?$"
)


def period_dir_name(start: str, end: str) -> str:
    s = (start or "").strip()[:10]
    e = (end or "").strip()[:10]
    if not s or not e:
        raise ValueError("区间起止日期不能为空")
    if s == e:
        return s
    return "%s_%s" % (s, e)


def period_dir(work_dir: str, start: str, end: str) -> str:
    return os.path.join(work_dir, period_dir_name(start, end))


def is_ready(work_dir: str, start: str, end: str) -> bool:
    """区间全流程完成（含发信成功或无需发信）；仅下载成功不算已齐。"""
    flag = os.path.join(period_dir(work_dir, start, end), "ready.flag")
    return os.path.isfile(flag)


def _csv_name_for_entry(entry: str) -> str:
    if (entry or "").strip().lower() == "monthly":
        return CSV_NAME_MONTHLY
    return CSV_NAME_DAILY


def period_export_done(work_dir: str, start: str, end: str, entry: str) -> bool:
    """平台导出落盘有效（可只补发邮件，无需再开浏览器）。"""
    folder = period_dir(work_dir, start, end)
    csv_path = os.path.join(folder, _csv_name_for_entry(entry))
    if not is_valid_detail_csv(csv_path):
        return False
    return os.path.isfile(os.path.join(folder, "downloaded.flag"))


def _prev_month_range(today: dt.date) -> tuple[str, str]:
    first_this = today.replace(day=1)
    last_prev = first_this - dt.timedelta(days=1)
    start = last_prev.replace(day=1)
    end = last_prev
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def data_date_for_run(
    run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS
) -> str:
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def list_ready_daily_dates(work_dir: str) -> set[str]:
    """日报单日目录（``yyyy-MM-dd/``）且已有 ``ready.flag``。"""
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


def _expand_date_range(start: str, end: str) -> list[tuple[str, str]]:
    s = dt.date.fromisoformat(start[:10])
    e = dt.date.fromisoformat(end[:10])
    if e < s:
        raise ValueError("end_date 早于 start_date")
    out: list[tuple[str, str]] = []
    day = s
    while day <= e:
        text = day.strftime("%Y-%m-%d")
        out.append((text, text))
        day += dt.timedelta(days=1)
    return out


def plan_daily_periods(config: "IntranetConfig") -> list[tuple[str, str]]:
    """日报区间规划（对齐 GJ-8 / AGENTS.md §6.4.4）：

    - 手工 ``数据日期``：按列表逐日（不在这里过滤已齐；执行层跳过）；
    - 手工 ``start_date``/``end_date``：按起止逐日展开，不做近窗补数；
    - 自动：盘上无 ready → 只跑当前应跑日（T−1）一次；有历史 → 近窗内只补缺口。
    """
    manual_days = [
        str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()
    ]
    if manual_days:
        seen: set[str] = set()
        out: list[tuple[str, str]] = []
        for day in manual_days:
            if len(day) < 10 or day in seen:
                continue
            seen.add(day)
            out.append((day, day))
        return out

    manual_start = (config.start_date or "").strip()[:10]
    manual_end = (config.end_date or "").strip()[:10]
    if manual_start and manual_end:
        return _expand_date_range(manual_start, manual_end)

    today = dt.date.today()
    latest = today - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    latest_text = latest.strftime("%Y-%m-%d")
    ready = list_ready_daily_dates(config.work_dir)

    if not ready:
        return [(latest_text, latest_text)]

    earliest = min(dt.date.fromisoformat(d) for d in ready)
    lookback_start = latest - dt.timedelta(days=BACKFILL_LOOKBACK_DAYS - 1)
    first = max(lookback_start, earliest)

    out = []
    day = first
    while day <= latest:
        text = day.strftime("%Y-%m-%d")
        if text not in ready:
            out.append((text, text))
        day += dt.timedelta(days=1)
    return out


def plan_periods(config: "IntranetConfig") -> list[tuple[str, str]]:
    """返回待跑 (start, end) 列表；已齐则 []（月报）或补缺列表（日报）。"""
    entry = (config.entry or "").strip().lower()
    manual_start = (config.start_date or "").strip()[:10]
    manual_end = (config.end_date or "").strip()[:10]
    if bool(manual_start) ^ bool(manual_end):
        raise ValueError("start_date 与 end_date 须同时填写或同时留空")

    if entry == "monthly":
        if manual_start and manual_end:
            return [(manual_start, manual_end)]
        today = dt.date.today()
        start, end = _prev_month_range(today)
        if is_ready(config.work_dir, start, end):
            return []
        return [(start, end)]

    return plan_daily_periods(config)


def list_ready_periods(work_dir: str) -> set[str]:
    """已有 ready.flag 的区间目录名（用于排障）。"""
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return set()
    out: set[str] = set()
    for name in os.listdir(root):
        if not _PERIOD_DIR_RE.match(name):
            continue
        if os.path.isfile(os.path.join(root, name, "ready.flag")):
            out.add(name)
    return out