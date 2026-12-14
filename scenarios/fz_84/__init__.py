# -*- coding: utf-8 -*-
"""84-FZ 场景入口。

内网：取数 / 制表 / 摆渡邮件（步骤码）。
外网飞书：本包 ``ferry_feishu`` + ``FERRY_KEY``，由 ``ferry_registry`` 按主题 DEMAND 调用。

对外入口
--------
    run_intranet(config)   取数 + 制表 + 摆渡
    run_report(config)     仅取数 + 制表
    run_ferry(config)      仅摆渡
    ferry_feishu(...)      外网推飞书（文本+附件）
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
from sudi_rpa.scenarios.fz_84._ferry import (
    FERRY_KEY,
    FERRY_MAIL_EARLIEST,
    ferry_feishu,
)
from sudi_rpa.scenarios.fz_84._intranet import run_ferry, run_intranet, run_report

ENTRY_RUNNERS = {
    "intranet": run_intranet,
    "report": run_report,
    "ferry": run_ferry,
}

# 壳 OpenBrowser：仅启动浏览器；真正登录由 platforms.quality_platform 再打开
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
    "FERRY_KEY",
    "FERRY_MAIL_EARLIEST",
    "IntranetConfig",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "SUBJECT_PREFIX",
    "complete_periods_on_disk",
    "config_for_entry",
    "ferry_feishu",
    "load_pipeline_from_disk",
    "plan_auto_backfill_periods",
    "plan_intranet_periods",
    "resolve_entry_nums",
    "run_ferry",
    "run_intranet",
    "run_report",
]
