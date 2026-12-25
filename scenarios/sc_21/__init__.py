# -*- coding: utf-8 -*-
"""SC-21 市场部两法通报取数（登记册 21-SC）—— 月报 + 周报 + 周报月度。

1. 月报（``SC-21-月报``，入口 ``intranet``）：
   登录 CRM → 导出 22 张月报（1 月 13 张：帆软报表 + 预警简报）→ 打包 ZIP → 内网直发邮件。
2. 周报（``SC-21-周报``，入口 ``weekly``）：
   登录 CRM → 导出 8 张周报（前 7 张取上周日，第 8 张客户收入分析取上周一～上周日）→ 打包 ZIP → 内网直发邮件。
   「数据日期」留空默认取上一周的周日。
3. 周报月度（``SC-21-周报-月度``，入口 ``weekly_monthly``）：
   登录 CRM → 导出同 8 张表（前 7 张取上月月末，第 8 张客户收入分析取上月1号～月末）→ 打包 ZIP → 内网直发邮件。
   「数据日期」留空默认取上月（手填目标月1号）。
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
    WEEKLY_ARCHIVE_FILE_TEMPLATE,
    WEEKLY_MONTHLY_ARCHIVE_FILE_TEMPLATE,
    WEEKLY_MONTHLY_SCENE_NAME,
    WEEKLY_SCENE_NAME,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.sc_21._disk import (
    TableSpec,
    build_table_specs,
    build_weekly_monthly_table_specs,
    build_weekly_table_specs,
)
from sudi_rpa.scenarios.sc_21._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
    run_weekly,
    run_weekly_monthly,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
    "weekly": run_weekly,
    "weekly_monthly": run_weekly_monthly,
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
    "WEEKLY_ARCHIVE_FILE_TEMPLATE",
    "WEEKLY_MONTHLY_ARCHIVE_FILE_TEMPLATE",
    "WEEKLY_MONTHLY_SCENE_NAME",
    "WEEKLY_SCENE_NAME",
    "build_table_specs",
    "build_weekly_monthly_table_specs",
    "build_weekly_table_specs",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
    "run_weekly",
    "run_weekly_monthly",
]
