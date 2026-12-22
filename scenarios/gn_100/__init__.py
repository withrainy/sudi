# -*- coding: utf-8 -*-
"""GN-100 量收日报（新一代寄递平台 / 量收分析应用，登记册 100-GN）。

一步内网：登录新一代（机构固定 00003500）→ 打开量收分析「业务分析-基本分析
报表-按产品-日报」→ 分别提取两组产品汇总数据 → 写入月度累计结果表
（特快业务 TOP 省 / 快包 TOP 省）→ 内网直发邮件（两份结果文件）。

需求来源：集团公司寄递事业部国内业务部《量收日报》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_100._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_100._const import (
    BACKFILL_LOOKBACK_DAYS,
    DATA1,
    DATA2,
    DATA_KEYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    ORG_CODE,
    SCENE_NAME,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_100._disk import (
    is_ready,
    plan_data_dates,
    raw_path,
    result_file_name,
    result_path,
    run_date_for_data_date,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_100._ferry import (
    FERRY_KEY,
    FERRY_MAIL_EARLIEST,
    ferry_feishu,
)
from sudi_rpa.scenarios.gn_100._intranet import (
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
    "DATA1",
    "DATA2",
    "DATA_KEYS",
    "DEFAULT_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "FERRY_KEY",
    "FERRY_MAIL_EARLIEST",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "ORG_CODE",
    "SCENE_NAME",
    "STEP_CODES",
    "config_for_entry",
    "ferry_feishu",
    "is_ready",
    "plan_data_dates",
    "plan_need_browser",
    "plan_work_items",
    "raw_path",
    "resolve_entry_nums",
    "result_file_name",
    "result_path",
    "run_date_for_data_date",
    "run_intranet",
    "scene_day_dir",
]
