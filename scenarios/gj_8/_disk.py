# -*- coding: utf-8 -*-
"""GJ-8 日更补数：按数据日目录 ready.flag 判定（口径对齐服质 84）。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_8._const import BACKFILL_LOOKBACK_DAYS, DEFAULT_OFFSET_DAYS

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_8._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def data_date_for_run(run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS) -> str:
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{data_date}/``（work_dir 已含 GJ-8）。"""
    return os.path.join(work_dir, (data_date or "").strip()[:10])


def is_ready(work_dir: str, data_date: str) -> bool:
    return os.path.isfile(os.path.join(scene_day_dir(work_dir, data_date), "ready.flag"))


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
    """手工指定（可多日）则按给定列表；否则自动规划（对齐服质）：

    - 盘上**完全没有** ready：只跑当前应跑日（今日 T−2）一次，不扫满近窗；
    - 已有历史 ready：从 ``max(近窗起点, 最早就绪日)`` 扫到今日 T−2，只补缺口。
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
