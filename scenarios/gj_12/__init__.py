# -*- coding: utf-8 -*-
"""GJ-12 重点路向国际邮件时限考核指标通报（新一代寄递平台，登记册 12-GJ / 原场景十）。

业务周=周六～周五；落盘键 / 手工「数据日期」均为该周**周六**。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gj_12._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gj_12._const import (
    BIZ_BY_SIDE_NUM,
    DEMAND,
    ENTRY_NAMES,
    SIDE_BY_NUM,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gj_12._intranet import plan_work_items, run_intranet

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BIZ_BY_SIDE_NUM",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "config_for_entry",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
]
