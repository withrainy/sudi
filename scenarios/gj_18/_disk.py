# -*- coding: utf-8 -*-
"""GJ-18 月报规划：落盘键=报告月1号；留空幂等，手工指定才强制重做。

手工「数据日期」必须填**目标报告月的1号**；留空则取运行日上一自然月的1号。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_18._const import DEFAULT_OFFSET_DAYS

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_18._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def report_month_start_for_run(run_day: dt.date | None = None) -> dt.date:
    """运行日对应的默认报告月：上一自然月的1号。"""
    day = (run_day or dt.date.today()) - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    last = day.replace(day=1) - dt.timedelta(days=1)
    return dt.date(last.year, last.month, 1)


def require_report_month_start(day_text: str) -> str:
    day = dt.date.fromisoformat((day_text or "").strip()[:10])
    if day.day != 1:
        raise ValueError(
            "GJ-18 月报「数据日期」必须填目标报告月的1号，收到 %s"
            % day.isoformat()
        )
    return day.strftime("%Y-%m-%d")


def report_month_bounds(data_date: str) -> tuple[str, str]:
    start = dt.date.fromisoformat(data_date[:10])
    if start.day != 1:
        raise ValueError(
            "GJ-18 月报落盘键必须是报告月1号，收到 %s" % data_date
        )
    if start.month == 12:
        end = dt.date(start.year, 12, 31)
    else:
        end = dt.date(start.year, start.month + 1, 1) - dt.timedelta(days=1)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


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
    """手工：报告月1号列表（强制重做，plan 不因 ready 过滤）。

    留空：当期报告月1号；已有 ready 则空。
    """
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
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

    latest_text = report_month_start_for_run().strftime("%Y-%m-%d")
    if is_ready(config.work_dir, latest_text):
        return []
    return [latest_text]
