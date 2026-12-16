# -*- coding: utf-8 -*-
"""GN-35 客户单价监控自助取数（新一代寄递平台，登记册 35-GN）。

一步内网：登录新一代（机构固定 00003500）→ 导出六张「机构量收分析表(个计)」
原始表 → 合并表1/3/5 为《机构量收分析表.xlsx》→ 生成《机构量收分析表{当天}.xlsx》
（快包 / 电标 / 时效件）→ 内网直发邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_35._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_35._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    ORG_CODE,
    SCENE_NAME,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_35._disk import (
    plan_data_dates,
    report_queries,
    result_path,
)
from sudi_rpa.scenarios.gn_35._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

# 新一代壳：插件直接打开 CAS 登录页
BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEFAULT_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "ORG_CODE",
    "SCENE_NAME",
    "STEP_CODES",
    "config_for_entry",
    "plan_data_dates",
    "plan_need_browser",
    "plan_work_items",
    "report_queries",
    "resolve_entry_nums",
    "result_path",
    "run_intranet",
]
