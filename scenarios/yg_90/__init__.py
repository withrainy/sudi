# -*- coding: utf-8 -*-
"""YG-90 投递逾限率报表自动取数（新一代寄递平台，登记册 90-YG）。

两个入口逻辑一致，仅数据日偏移不同：
- ``t1``：每周二 11:00，数据日 = 运行日 - 1；
- ``t2``：每周二 8:30，数据日 = 运行日 - 2。

一步内网：导出按省 / 地市 / 机构三张原始表 → 最后一列追加
「超24小时特快逾限率」→ 生成两段通报文字 → 内网直发邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.yg_90._config import (
    IntranetConfig,
    config_for_entry,
    resolve_auto_entry,
)
from sudi_rpa.scenarios.yg_90._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_FILE_LABEL,
    ENTRY_NAMES,
    ENTRY_OFFSET_DAYS,
    NEEDS_BROWSER_ENTRIES,
    OVER24_COLUMN,
    REPORT_TITLE,
    SCENE_NAME,
    STEP_CODES,
    normalize_entry,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_90._disk import (
    baseline_province_path,
    find_previous_province_table,
    is_ready,
    plan_data_dates,
    query_window,
    require_target_data_date,
    scene_day_dir,
    target_data_date,
)
from sudi_rpa.scenarios.yg_90._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "auto": run_intranet,
    "t1": run_intranet,
    "t2": run_intranet,
}

# 新一代壳：插件直接打开 CAS 登录页
BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEFAULT_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_FILE_LABEL",
    "ENTRY_NAMES",
    "ENTRY_OFFSET_DAYS",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "OVER24_COLUMN",
    "REPORT_TITLE",
    "SCENE_NAME",
    "STEP_CODES",
    "baseline_province_path",
    "config_for_entry",
    "find_previous_province_table",
    "is_ready",
    "normalize_entry",
    "plan_data_dates",
    "plan_need_browser",
    "plan_work_items",
    "query_window",
    "require_target_data_date",
    "resolve_auto_entry",
    "resolve_entry_nums",
    "run_intranet",
    "scene_day_dir",
    "target_data_date",
]
