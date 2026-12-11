# -*- coding: utf-8 -*-
"""GJ-83 周报规划：落盘键=目标周周二；查询窗固定周二～周一。

手工「数据日期」必须填该周**周二**（周起始），其它星期直接报错；留空则自动取
最近已结束周的周二。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_83._const import DEFAULT_OFFSET_DAYS, WEEKDAY_TUESDAY

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_83._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_WEEKDAY_CN = "一二三四五六日"


def latest_completed_tuesday_monday(run_day: dt.date) -> tuple[dt.date, dt.date]:
    """最近已结束周二～周一：end=运行日所在周周一，start=end−6（周二）。"""
    end = run_day - dt.timedelta(days=run_day.weekday())
    start = end - dt.timedelta(days=6)
    return start, end


def week_bounds_from_tuesday(tuesday: dt.date) -> tuple[dt.date, dt.date]:
    if tuesday.weekday() != WEEKDAY_TUESDAY:
        raise ValueError(
            "GJ-83 周报「数据日期」必须填目标周的周二（周起始），收到 %s（周%s）"
            % (tuesday.isoformat(), _WEEKDAY_CN[tuesday.weekday()])
        )
    return tuesday, tuesday + dt.timedelta(days=6)


def require_tuesday(day_text: str) -> str:
    day = dt.date.fromisoformat((day_text or "").strip()[:10])
    start, _end = week_bounds_from_tuesday(day)
    return start.strftime("%Y-%m-%d")


def target_week_tuesday(run_day: dt.date | None = None) -> str:
    day = run_day or dt.date.today()
    start, _end = latest_completed_tuesday_monday(
        day - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    )
    return start.strftime("%Y-%m-%d")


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


def week_bounds_for_data_date(data_date: str) -> tuple[str, str]:
    """``data_date`` 必须是周二；返回该周周二～周一。"""
    start, end = week_bounds_from_tuesday(dt.date.fromisoformat(data_date[:10]))
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def plan_data_dates(config: "IntranetConfig") -> list[str]:
    """手工指定：每个日期必须是周二；否则自动取当期周二，已齐则空。"""
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_tuesday(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out

    latest_text = target_week_tuesday()
    if is_ready(config.work_dir, latest_text):
        return []
    return [latest_text]
