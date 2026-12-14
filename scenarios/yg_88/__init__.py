# -*- coding: utf-8 -*-
"""YG-88 拼多多平台出库缺失邮件提取及通报（新一代寄递平台，登记册 88-YG）。

一步内网：导出「自提点取件异常情况监控表（含包裹柜）」按省/市/机构三张原始表
→ 生成通报文字 → 内网直发邮件；登录 ``platforms.xinyidai``，与服质分离。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.yg_88._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_88._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    REPORT_TITLE,
    SCENE_NAME,
    STAT_END_OFFSET_DAYS,
    STAT_WINDOW_DAYS,
    STEP_CODES,
)
from sudi_rpa.scenarios.yg_88._disk import stat_window
from sudi_rpa.scenarios.yg_88._intranet import (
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
    "REPORT_TITLE",
    "SCENE_NAME",
    "STAT_END_OFFSET_DAYS",
    "STAT_WINDOW_DAYS",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "run_intranet",
    "stat_window",
]
