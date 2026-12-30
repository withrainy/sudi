# -*- coding: utf-8 -*-
"""GN-96 国内业务客户变动情况监控（登记册 478-GN）。

GN96-1（入口 intranet，CRM）：
  登录 CRM → 按报告月导出《寄递业务协议客户交寄情况表（月）》12 张 +
  《客户收入趋势分析（月）》12 张原始 xlsx → 落盘 → 仅发送提醒邮件（无附件）。
  登录后 URL 的人员身份参数取 CRM sessionStorage.USER_INFO。

GN96-2（入口 margin，寄递资费管理平台）：
  登录寄递资费管理平台 → 事后分析「客户明细报表-普通查询」→ 通过离线下载
  生成 12 张《边际贡献客户明细报表》（单项业务 10 张 + 合并汇总 2 张）→
  先查离线列表（已下载→点击下载，无可用任务→触发离线下载）→ 落盘 →
  仅发送提醒邮件（文件过大，不附带下载文件）。

需求 4.1 的异常邮件预警按业务要求忽略。
"""
from __future__ import annotations

from sudi_rpa.platforms.crm.const import HOME_PAGE as CRM_HOME_PAGE
from sudi_rpa.platforms.ems_postage.const import LOGIN_PAGE as POSTAGE_LOGIN_PAGE
from sudi_rpa.scenarios.gn_96._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_96._const import (
    AGREE_SPECS,
    BACKFILL_LOOKBACK_DAYS,
    CATEGORY_SPECS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    REPORT_TITLE_AGREE,
    REPORT_TITLE_TREND,
    SCENE_NAME,
    STEP_CODES,
    TABLE_COUNT,
    TABLE_SPECS,
    TREND_SPECS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_96._intranet import (
    plan_need_browser as _plan_need_browser_1,
    plan_work_items as _plan_work_items_1,
    run_intranet,
)
from sudi_rpa.scenarios.gn_96._margin_config import MarginConfig
from sudi_rpa.scenarios.gn_96._margin_const import (
    MARGIN_TABLE_COUNT,
    MARGIN_TABLE_SPECS,
    SCENE_NAME as MARGIN_SCENE_NAME,
)
from sudi_rpa.scenarios.gn_96._margin_intranet import (
    plan_need_browser as _plan_need_browser_2,
    plan_work_items as _plan_work_items_2,
    run_margin,
)


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """按入口分发：intranet=GN96-1（CRM）；margin=GN96-2（边际贡献）。"""
    name = (entry or "").strip().lower()
    if name == "margin":
        return _plan_work_items_2(name, params)
    return _plan_work_items_1(name, params)


def plan_need_browser(entry: str, params) -> bool:
    name = (entry or "").strip().lower()
    if name == "margin":
        return _plan_need_browser_2(name, params)
    return _plan_need_browser_1(name, params)


ENTRY_RUNNERS = {
    "intranet": run_intranet,
    "margin": run_margin,
}

# 兼容旧壳读取 BROWSER_HOME_PAGE；新壳可按入口读取 BROWSER_HOME_PAGES。
BROWSER_HOME_PAGE = CRM_HOME_PAGE
HOME_PAGE = CRM_HOME_PAGE
BROWSER_HOME_PAGES = {
    "intranet": CRM_HOME_PAGE,
    "margin": POSTAGE_LOGIN_PAGE,
}

__all__ = [
    "AGREE_SPECS",
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "BROWSER_HOME_PAGES",
    "CATEGORY_SPECS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "MARGIN_SCENE_NAME",
    "MARGIN_TABLE_COUNT",
    "MARGIN_TABLE_SPECS",
    "MarginConfig",
    "NEEDS_BROWSER_ENTRIES",
    "REPORT_TITLE_AGREE",
    "REPORT_TITLE_TREND",
    "SCENE_NAME",
    "STEP_CODES",
    "TABLE_COUNT",
    "TABLE_SPECS",
    "TREND_SPECS",
    "config_for_entry",
    "plan_need_browser",
    "plan_work_items",
    "resolve_entry_nums",
    "run_intranet",
    "run_margin",
]
