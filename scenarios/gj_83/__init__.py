# -*- coding: utf-8 -*-
"""GJ-83 互换局处理时限每周通报（新一代寄递平台，原 task 125 / 登记册 83-GJ）。

查询窗固定为最近已结束的周二～周一；落盘键 / 手工「数据日期」均为该周**周二**。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gj_83._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gj_83._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gj_83._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BIZ_BY_SIDE_NUM",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
