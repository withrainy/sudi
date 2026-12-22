# -*- coding: utf-8 -*-
"""GN-94 CRM 政务行业客户明细导出（登记册 94-GN）。

一步内网：登录 CRM → 按报告月区间导出 31 个省「行业客户分析明细（月）-按揽收机构」
→ 打包 ZIP → 内网直发邮件。登录态与 URL 参数取 CRM sessionStorage.USER_INFO。
"""
from __future__ import annotations

from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.gn_94._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_94._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    PROVINCE_LIST,
    REPORT_TITLE,
    SCENE_NAME,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_94._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}


BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "PROVINCE_LIST",
    "REPORT_TITLE",
    "SCENE_NAME",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
