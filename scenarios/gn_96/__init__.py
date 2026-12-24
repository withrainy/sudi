# -*- coding: utf-8 -*-
"""GN-96 国内业务客户变动情况监控（登记册 478-GN）——本期只做 GN96-1。

GN96-1：登录 CRM → 导出《寄递业务协议客户交寄情况表（月）》12 张 +
《客户收入趋势分析（月）》12 张原始 xlsx → 落盘到需求指定目录 →
仅发送提醒邮件（文件过大，不附带下载文件）。

登录后 URL 的人员身份参数取 CRM sessionStorage.USER_INFO。GN96-2
（边际贡献客户明细报表）不在本期范围；需求 4.1 的异常邮件预警按业务要求忽略。
"""
from __future__ import annotations

from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.gn_96._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_96._const import (
    AGREE_SPECS,
    BACKFILL_LOOKBACK_DAYS,
    CATEGORY_SPECS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    REPORT_TITLE_AGREE,
    REPORT_TITLE_TREND,
    SCENE_NAME,
    STEP_CODES,
    TABLE_COUNT,
    TABLE_SPECS,
    TREND_SPECS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_96._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "AGREE_SPECS",
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "CATEGORY_SPECS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "REPORT_TITLE_AGREE",
    "REPORT_TITLE_TREND",
    "SCENE_NAME",
    "STEP_CODES",
    "TABLE_COUNT",
    "TABLE_SPECS",
    "TREND_SPECS",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
