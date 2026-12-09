# -*- coding: utf-8 -*-
"""GN-34 重量稽核自助取数：新一代导出原始 CSV + 内网直发邮件（日报 / 月报）。"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_34._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_34._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_34._disk import is_ready, plan_periods
from sudi_rpa.scenarios.gn_34._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "daily": run_intranet,
    "monthly": run_intranet,
}

BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEFAULT_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "STEP_CODES",
    "config_for_entry",
    "is_ready",
    "plan_need_browser",
    "plan_periods",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]