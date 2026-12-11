# -*- coding: utf-8 -*-
"""81-FZ 理赔及时率日、周通报（内网）。

壳复用「FZ质量管理平台登录下载邮件」：定时任务步骤代码用 ``FZ-81-1``。
同一次先补日报缺口，再补周报缺口。飞书群与摆渡邮箱由该壳的流程参数传入。
"""
from __future__ import annotations

from sudi_rpa.scenarios.fz_81._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.fz_81._const import (
    BACKFILL_LOOKBACK_DAYS,
    BROWSER_HOME_PAGE,
    BIZ_BY_SIDE_NUM,
    DAILY_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    SIDE_BY_NUM,
    STEP_CODES,
    SUBJECT_PREFIX,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.fz_81._disk import plan_download_periods
from sudi_rpa.scenarios.fz_81._intranet import run_intranet

ENTRY_RUNNERS = {name: run_intranet for name in ENTRY_NAMES}


def plan_work_items(entry: str, params):
    """壳 ``browser_open_plan`` 用：只列出仍缺结果表、需要开页面的区间。"""
    config = config_for_entry(entry, params)
    return plan_download_periods(config)


__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "BIZ_BY_SIDE_NUM",
    "DAILY_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "SUBJECT_PREFIX",
    "config_for_entry",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
