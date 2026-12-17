# -*- coding: utf-8 -*-
"""GN-36 客户资费监控自助取数（新一代寄递平台，登记册 36-GN）。

一步内网：登录新一代（机构固定 00003500）→ 进入「客户量收分析报表(归属国内部)」
→ 按月导出三张原始表（国内快递包裹 / 国内电商标快 / 时效件）→ 内网直发邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_36._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_36._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    ORG_CODE,
    SCENE_NAME,
    STEP_CODES,
    TABLE_KEYS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_36._disk import (
    plan_data_dates,
    report_month_bounds,
    report_month_param,
    report_month_start_for_run,
    require_report_month_start,
    scene_day_dir,
    table_path,
    tables_complete,
)
from sudi_rpa.scenarios.gn_36._intranet import (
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
    "ORG_CODE",
    "SCENE_NAME",
    "STEP_CODES",
    "TABLE_KEYS",
    "config_for_entry",
    "plan_data_dates",
    "plan_need_browser",
    "plan_work_items",
    "report_month_bounds",
    "report_month_param",
    "report_month_start_for_run",
    "require_report_month_start",
    "resolve_entry_nums",
    "run_intranet",
    "scene_day_dir",
    "table_path",
    "tables_complete",
]
