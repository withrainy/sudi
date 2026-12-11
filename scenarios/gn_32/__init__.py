# -*- coding: utf-8 -*-
"""GN-32 国内部平台处业务通报自助取数（新一代寄递平台，原 task 201 / 登记册 32-GN）。

一步内网：下载 + 制表 + 直发邮件；登录 ``platforms.xinyidai``。
模板：``scenarios/gn_32/templates/template_GN-32.xlsx``。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_32._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_32._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_32._intranet import (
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
