# -*- coding: utf-8 -*-
"""GN-38 快递包裹质效通报处理。

登录寄递资费管理平台 → 优先下载事后分析四张表；事后查询不到数据时
自动切换到事中分析下载 → 四张原始表合并为表5 → 邮件发送原始数据。
需求 4.1 的异常邮件预警按业务要求忽略。
"""
from __future__ import annotations

from sudi_rpa.platforms.ems_postage.const import HOME_PAGE
from sudi_rpa.scenarios.gn_38._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_38._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    MERGED_FILE_NAME,
    MODE_LABELS,
    MODE_MARKER_NAME,
    MODE_MID,
    MODE_MENU_IDS,
    MODE_ORDER,
    MODE_POST,
    NEEDS_BROWSER_ENTRIES,
    RAW_FILE_TEMPLATE,
    SCENE_NAME,
    STEP_CODES,
    TABLE_COUNT,
    TABLE_SPECS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_38._disk import (
    merged_file_name,
    raw_file_name,
    report_month_bounds,
    report_month_compact,
    report_period_label,
)
from sudi_rpa.scenarios.gn_38._intranet import (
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
    "MERGED_FILE_NAME",
    "MODE_LABELS",
    "MODE_MARKER_NAME",
    "MODE_MID",
    "MODE_MENU_IDS",
    "MODE_ORDER",
    "MODE_POST",
    "NEEDS_BROWSER_ENTRIES",
    "RAW_FILE_TEMPLATE",
    "SCENE_NAME",
    "STEP_CODES",
    "TABLE_COUNT",
    "TABLE_SPECS",
    "config_for_entry",
    "merged_file_name",
    "plan_need_browser",
    "plan_work_items",
    "raw_file_name",
    "report_month_bounds",
    "report_month_compact",
    "report_period_label",
    "resolve_entry_nums",
    "run_intranet",
]
