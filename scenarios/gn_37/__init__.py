# -*- coding: utf-8 -*-
"""GN-37 国内业务账期外欠费通报（新一代寄递平台，登记册 37-GN）。

当前一步内网只下载「大客户欠费账龄分析月报」原始 CSV。登录走
``platforms.xinyidai``，机构代码固定 ``00000100``。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_37._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_37._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    ORG_CODE,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_37._intranet import (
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
    "ORG_CODE",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
