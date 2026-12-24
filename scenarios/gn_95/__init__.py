# -*- coding: utf-8 -*-
"""GN-95 混合收寄和集包完成情况通报和考核（登记册 477-GN → 95-GN）。

一步内网：登录新一代寄递平台 → 导出表1 混合收寄统计表、表2 应集必集情况
月报考核统计 → 按参考口径生成《混合收寄和集包率计算mmDD.xlsx》→
内网直发邮件（原始数据 + 结果文件）。

需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_95._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_95._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    ENTRY_NAMES,
    MIX_TARGETS,
    NEEDS_BROWSER_ENTRIES,
    ORG_CODE,
    PROVINCE_COUNT,
    SCENE_NAME,
    SHOULD_TARGETS,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_95._intranet import (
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
    "MIX_TARGETS",
    "NEEDS_BROWSER_ENTRIES",
    "ORG_CODE",
    "PROVINCE_COUNT",
    "SCENE_NAME",
    "SHOULD_TARGETS",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
