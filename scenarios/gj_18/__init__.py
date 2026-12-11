# -*- coding: utf-8 -*-
"""GJ-18 商业快件直封封发数据自助取数（新一代寄递平台，原 task 117 / 登记册 18-GJ）。

一步内网：下载 + 制表 + 直发邮件；登录 ``platforms.xinyidai``。
模板：``scenarios/gj_18/templates/template_GJ-18.xlsx``。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gj_18._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gj_18._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gj_18._intranet import (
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
