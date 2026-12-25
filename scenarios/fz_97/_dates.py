# -*- coding: utf-8 -*-
"""FZ-97 日期窗口与区间目录。

FZ-97 是 **按周** 需求：每周一跑上一自然周（周一~周日）。
不指定日期时，**任何一天运行**都固定取「上周一 ~ 上周日」= ``-1w1 ~ -1w7``，
不是按执行日滚动的 T-7~T-1（以周中周四运行为例，上一自然周仍是上周一~上周日）。

例：执行日落在 2026-12-21（周一）这一周内（12-21 ~ 12-27 任意一天）
    → 查询 2026-12-14 ~ 2026-12-20（上周一~上周日）。
"""
from __future__ import annotations

import datetime as dt
import os

from sudi_rpa.scenarios.fz_97._const import (
    WINDOW_END_OFFSET_DAYS,
    WINDOW_START_OFFSET_DAYS,
)


def calc_window(run_date: dt.date | None = None) -> tuple[str, str]:
    """默认窗口 = 当前日期所在周的**上一个自然周**（上周一 ~ 上周日）。

    以「本周一」为锚点，套用 ``WINDOW_START_OFFSET_DAYS=-7`` /
    ``WINDOW_END_OFFSET_DAYS=-1``；因此周一~周日任意一天运行结果相同。
    """
    t = run_date or dt.date.today()
    if isinstance(t, dt.datetime):
        t = t.date()
    this_monday = t - dt.timedelta(days=t.weekday())
    start = this_monday + dt.timedelta(days=WINDOW_START_OFFSET_DAYS)
    end = this_monday + dt.timedelta(days=WINDOW_END_OFFSET_DAYS)
    return start.isoformat(), end.isoformat()


def implied_run_date(start: str, end: str) -> dt.date:
    """业务窗口（上周一~上周日）→ 对应的周一执行锚点（止日次日）。"""
    return dt.date.fromisoformat(str(end)[:10]) + dt.timedelta(days=1)


def period_tag(start: str, end: str) -> str:
    """需求文件/邮件主题里的日期段 ``YYYYMMDD-MMDD``。"""
    s = dt.date.fromisoformat(str(start)[:10])
    e = dt.date.fromisoformat(str(end)[:10])
    return "%s-%s" % (s.strftime("%Y%m%d"), e.strftime("%m%d"))


def period_dir_name(start: str, end: str) -> str:
    return "%s_%s" % (str(start)[:10], str(end)[:10])


def period_work_dir(work_dir: str, start: str, end: str) -> str:
    return os.path.join(work_dir, period_dir_name(start, end))


def prepare_dirs(work_dir: str, start: str, end: str) -> str:
    """建业务区间目录 ``{work_dir}/{start}_{end}/`` 并返回。"""
    folder = period_work_dir(work_dir, start, end)
    os.makedirs(folder, exist_ok=True)
    return folder
