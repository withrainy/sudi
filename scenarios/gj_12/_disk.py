# -*- coding: utf-8 -*-
"""GJ-12 周期规划与落盘路径。业务周 = 周六～周五；落盘键 / 手工「数据日期」= 该周**周六**。"""
from __future__ import annotations

import datetime as dt
import os
import re
import shutil
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_12._const import REPORT_PREFIX, TEMPLATE_NAME

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_12._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_WEEKDAY_CN = "一二三四五六日"
WEEK = dt.timedelta(days=7)


def week_bounds(week_start: str) -> tuple[dt.date, dt.date]:
    """校验周六并返回（周六, 周五）。"""
    day = dt.date.fromisoformat((week_start or "").strip()[:10])
    if day.weekday() != 5:
        raise ValueError("GJ-12 周报「数据日期」必须填目标周的周六（周起始），收到 %s（周%s）"
                         % (day.isoformat(), _WEEKDAY_CN[day.weekday()]))
    return day, day + dt.timedelta(days=6)


def target_week_start(run_day: dt.date | None = None) -> str:
    """当前应跑周：上一个自然周的周五及其前 6 天（旧应用 -2w6 ～ -1w5）。"""
    day = run_day or dt.date.today()
    monday = day - dt.timedelta(days=day.weekday())
    return (monday - dt.timedelta(days=9)).isoformat()


def week_dir(work_dir: str, week_start: str) -> str:
    return os.path.join(work_dir, week_start)


def ready_weeks(work_dir: str) -> set[str]:
    if not work_dir or not os.path.isdir(work_dir):
        return set()
    return {n for n in os.listdir(work_dir) if _DAY_DIR_RE.match(n)
            and os.path.isfile(os.path.join(work_dir, n, "ready.flag"))}


def plan_weeks(config: "IntranetConfig", run_day: dt.date | None = None) -> list[str]:
    """手工指定优先；留空时无历史只跑应跑周，有历史则从最近完成周的下一周补到应跑周。

    GJ-13 每周都要用本周报的 N21，中间不能缺周，因此不套 10 日近窗。
    """
    if config.data_dates:
        return sorted({week_bounds(d)[0].isoformat() for d in config.data_dates})
    target = target_week_start(run_day)
    done = ready_weeks(config.work_dir)
    if not done:
        return [target]
    cursor = dt.date.fromisoformat(max(done)) + WEEK
    out: list[str] = []
    while cursor.isoformat() <= target:
        out.append(cursor.isoformat())
        cursor += WEEK
    return out


def source_path(folder: str, week_start: str) -> str:
    start, end = week_bounds(week_start)
    return os.path.join(folder, "出口全程时限_%s_%s.xls" % (start, end))


def report_path(folder: str, week_start: str) -> str:
    start, end = week_bounds(week_start)
    return os.path.join(folder, "%s_%s_%s.xlsx" % (REPORT_PREFIX, start, end))


def template_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", TEMPLATE_NAME)


def clear_week_outputs(work_dir: str, week_start: str) -> None:
    """手工指定日期 = 强制重做：清掉该周的标记和源文件，成表留待覆盖。"""
    folder = week_dir(work_dir, week_start)
    for path in (
        os.path.join(folder, "downloaded.flag"),
        os.path.join(folder, "processed.flag"),
        os.path.join(folder, "ready.flag"),
        source_path(folder, week_start),
    ):
        if os.path.isfile(path):
            os.remove(path)
    shutil.rmtree(os.path.join(folder, ".mail_sent"), ignore_errors=True)
