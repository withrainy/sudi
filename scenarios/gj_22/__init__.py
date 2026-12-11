# -*- coding: utf-8 -*-
"""GJ-22 国际口岸运行质量通报（新一代寄递平台，原场景19+20 / task 119+120）。

一步：下载 21 张原始表 + 套模板制表 + 直发邮件。登记册 ``22-GJ``。
模板：``scenarios/gj_22/templates/template_GJ-22.xlsx``。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gj_22._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gj_22._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gj_22._intranet import (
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
