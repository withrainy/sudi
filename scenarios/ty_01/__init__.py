# -*- coding: utf-8 -*-
"""TY-01 通用需求：新一代寄递平台批量账密检测（异常账号 HTML + 邮件通知）。"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.ty_01._config import (
    AccountCredential,
    IntranetConfig,
    config_for_entry,
)
from sudi_rpa.scenarios.ty_01._const import (
    ACCOUNT_INTERVAL_SECONDS,
    DEMAND,
    ENTRY_NAMES,
    MAIL_SUBJECT_TEMPLATE,
    NEEDS_BROWSER_ENTRIES,
    REPORT_FILE_NAME,
    SCENE_NAME,
    STATUS_LABELS,
    STEP_CODES,
)
from sudi_rpa.scenarios.ty_01._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "ACCOUNT_INTERVAL_SECONDS",
    "AccountCredential",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "MAIL_SUBJECT_TEMPLATE",
    "NEEDS_BROWSER_ENTRIES",
    "REPORT_FILE_NAME",
    "SCENE_NAME",
    "STATUS_LABELS",
    "STEP_CODES",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "run_intranet",
]
