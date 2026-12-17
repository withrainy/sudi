# -*- coding: utf-8 -*-
"""YG-91 全国各省录取通知书邮件超时未妥投逾限邮件明细统计（新一代寄递平台）。

一步内网：导出学生档案 / 录取通知书汇总表、全部省份监控明细、违规投交
包裹柜自提点详情 → 生成《投递环节高录通报》结果文件与三段通报文字 → 内网直发邮件。

明细按实际取数方式一次导出全部省份（按投递省区分），不逐省点击下载。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.yg_91._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_91._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    SCENE_NAME,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_91._disk import (
    summary_window,
    violation_window,
)
from sudi_rpa.scenarios.yg_91._intranet import (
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
    "SCENE_NAME",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
    "summary_window",
    "violation_window",
]
