# -*- coding: utf-8 -*-
"""84-FZ 场景入口（内网）。

落盘：``{work_dir}/{start}_{end}/`` 平铺；自动补数按区间目录；
内网缺表时调用 ``logins.quality_platform`` 登录后再开报表页；
``run_*`` 恒返回 outcome 数组（每业务区间一项）。

外网不走本包步骤码：用壳「服质外网邮箱摆渡飞书」+ ``extranet_pipeline``。

对外入口
--------
    run_intranet(config)   取数 + 制表 + 摆渡
    run_report(config)     仅取数 + 制表
    run_ferry(config)      仅摆渡
"""
from __future__ import annotations

from sudi_rpa.scenarios.fz_84._config import (
    IntranetConfig,
    config_for_entry,
)
from sudi_rpa.scenarios.fz_84._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    SUBJECT_PREFIX,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.fz_84._disk import (
    complete_periods_on_disk,
    load_pipeline_from_disk,
    plan_auto_backfill_periods,
    plan_intranet_periods,
)
from sudi_rpa.scenarios.fz_84._intranet import run_ferry, run_intranet, run_report

ENTRY_RUNNERS = {
    "intranet": run_intranet,
    "report": run_report,
    "ferry": run_ferry,
}

# 壳 OpenBrowser：仅启动浏览器（不先打开登录页）；真正登录时由 quality_platform 再打开
NEEDS_BROWSER_ENTRIES = frozenset({"intranet", "report"})
BROWSER_HOME_PAGE = ""

# 兼容旧名
_SUBJECT_PREFIX = SUBJECT_PREFIX

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BIZ_BY_SIDE_NUM",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "IntranetConfig",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "SUBJECT_PREFIX",
    "complete_periods_on_disk",
    "config_for_entry",
    "load_pipeline_from_disk",
    "plan_auto_backfill_periods",
    "plan_intranet_periods",
    "resolve_entry_nums",
    "run_ferry",
    "run_intranet",
    "run_report",
]
