# -*- coding: utf-8 -*-
"""SC-21 市场部两法通报取数（登记册 21-SC）—— 本期接入月报（周报待办）。

一步内网：登录 CRM → 导出 22 张月报（1 月无区间轮为 13 张：
21/12 张帆软报表 + 1 张预警简报）→ 按主干名核对完整并打包 ZIP → 内网直发邮件。
URL 员工身份参数及预警简报鉴权头均取登录后 CRM sessionStorage.USER_INFO。
"""
from __future__ import annotations

from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.sc_21._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.sc_21._const import (
    ARCHIVE_FILE_TEMPLATE,
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    SCENE_NAME,
    STEP_CODES,
    WARNING_GROUP_ID,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.sc_21._disk import TableSpec, build_table_specs
from sudi_rpa.scenarios.sc_21._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "ARCHIVE_FILE_TEMPLATE",
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "SCENE_NAME",
    "STEP_CODES",
    "TableSpec",
    "WARNING_GROUP_ID",
    "build_table_specs",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
