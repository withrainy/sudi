# -*- coding: utf-8 -*-
"""GN-41 周更：落盘键=目标周五；留空幂等，手工周五强制重做。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_41._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    WEEKDAY_FRIDAY,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_41._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_WEEKDAY_CN = "一二三四五六日"


def latest_friday_on_or_before(day: dt.date) -> dt.date:
    """含当天：若 day 为周五则返回 day，否则回退到最近周五。"""
    delta = (day.weekday() - WEEKDAY_FRIDAY) % 7
    return day - dt.timedelta(days=delta)


def require_friday(day_text: str) -> str:
    day = dt.date.fromisoformat((day_text or "").strip()[:10])
    if day.weekday() != WEEKDAY_FRIDAY:
        raise ValueError(
            "GN-41 周报「数据日期」必须填目标周五，收到 %s（周%s）"
            % (day.isoformat(), _WEEKDAY_CN[day.weekday()])
        )
    return day.strftime("%Y-%m-%d")


def target_friday(run_day: dt.date | None = None) -> str:
    day = (run_day or dt.date.today()) - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    return latest_friday_on_or_before(day).strftime("%Y-%m-%d")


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
    """手工指定：每个日期必须是周五（强制重做，plan 不因 ready 过滤）；

    留空：无 ready 只跑最近周五；有历史则近窗补缺周五。
    """
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_friday(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out

    latest_text = target_friday()
    latest = dt.date.fromisoformat(latest_text)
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
