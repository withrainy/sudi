# -*- coding: utf-8 -*-
"""GN-93 CRM 商企电商行业数据统计（登记册 93-GN）。

一步内网：登录 CRM → 按报告月导出表1~表14「行业客户量收分析（月）」
→ 生成十张结果 sheet 的《行业客户量收 - yyyy年M月.xlsx》→ 内网直发邮件。
URL 员工身份参数取登录后 CRM sessionStorage.USER_INFO。
"""
from __future__ import annotations

from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.gn_93._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_93._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    REPORT_TITLE,
    SCENE_NAME,
    STEP_CODES,
    TABLE_COUNT,
    TABLE_SPECS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_93._intranet import (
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
    "REPORT_TITLE",
    "SCENE_NAME",
    "STEP_CODES",
    "TABLE_COUNT",
    "TABLE_SPECS",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
