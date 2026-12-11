# -*- coding: utf-8 -*-
"""GJ-9 周更：按周五数据日目录 ready.flag 规划（滚存预警，offset=0）。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_9._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    WEEKDAY_FRIDAY,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_9._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def data_date_for_run(run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS) -> str:
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def latest_friday_on_or_before(day: dt.date) -> dt.date:
    """含当天：若 day 为周五则返回 day，否则回退到最近周五。"""
    delta = (day.weekday() - WEEKDAY_FRIDAY) % 7
    return day - dt.timedelta(days=delta)


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, (data_date or "").strip()[:10])


def is_ready(work_dir: str, data_date: str) -> bool:
    return os.path.isfile(os.path.join(scene_day_dir(work_dir, data_date), "ready.flag"))


def list_ready_dates(work_dir: str) -> set[str]:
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
    """手工指定则按列表；否则只规划周五：

    - 无 ready：只跑「今天及以前最近周五」一次；
    - 有历史：近窗内缺失的周五补缺（窗长 BACKFILL_LOOKBACK_DAYS）。
    """
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            d = dt.date.fromisoformat(day)
            if d.weekday() != WEEKDAY_FRIDAY:
                raise ValueError(
                    "GJ-9 周报「数据日期」必须填目标周的周五（周起始/业务日），收到 %s（weekday=%s）"
                    % (day, d.weekday())
                )
            if day in seen:
                continue
            seen.add(day)
            out.append(day)
        return out

    today = dt.date.today()
    anchor = today - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    latest = latest_friday_on_or_before(anchor)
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
        if day.weekday() == WEEKDAY_FRIDAY:
            text = day.strftime("%Y-%m-%d")
            if text not in ready:
                out.append(text)
        day += dt.timedelta(days=1)
    return out
