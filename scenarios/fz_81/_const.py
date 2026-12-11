# -*- coding: utf-8 -*-
"""FZ-81 常量与步骤码。

内网不新做壳：设计器沿用「FZ质量管理平台登录下载邮件」，
把步骤代码设成下面任一码即可。外网不走步骤码。
飞书群、摆渡邮箱都由壳的流程参数传入，本包不写死。
"""
from __future__ import annotations

DEMAND = "FZ-81"
SUBJECT_PREFIX = "[FZ-81]"

# 日报创建日：需求书「T-15 个自然日」（例 9/20→9/5）。录制偶发 T-14 不采用。
# 近窗补缺见 AGENTS.md §6.4.4
DAILY_OFFSET_DAYS = 15
BACKFILL_LOOKBACK_DAYS = 10
TARGET_RATE = 0.97
DOWNLOAD_RETRY_TIMES = 3

DEFAULT_BASE_URL = "http://10.5.166.250:8012"
FERRY_DONE_FILENAME = ".ferry_done.json"

ENTRY_NAMES = (
    "all",
    "all_report",
    "all_ferry",
    "daily",
    "daily_report",
    "daily_ferry",
    "weekly",
    "weekly_report",
    "weekly_ferry",
)

# 定时任务用 FZ-81-1：同一次跑完日报缺口和周报缺口。
# 日报 / 周报步骤码仍可单独重做一侧。
STEP_CODES: dict[str, str] = {
    "FZ-81-1": "all",
    "FZ-81-日报": "daily",
    "FZ-81-日报-制表": "daily_report",
    "FZ-81-日报-摆渡": "daily_ferry",
    "FZ-81-周报": "weekly",
    "FZ-81-周报-制表": "weekly_report",
    "FZ-81-周报-摆渡": "weekly_ferry",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "all",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {
    1: {1: "all_report", 2: "all_ferry"},
}

# 要开浏览器的入口（摆渡只读盘，不开页）
NEEDS_BROWSER_ENTRIES = frozenset(
    {"all", "all_report", "daily", "daily_report", "weekly", "weekly_report"}
)
BROWSER_HOME_PAGE = ""


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is None:
        return SIDE_BY_NUM.get(side)
    return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)


def _entry_name(entry: str) -> str:
    return (entry or "").strip().lower()


def covers_daily(entry: str) -> bool:
    name = _entry_name(entry)
    return name.startswith("daily") or name.startswith("all")


def covers_weekly(entry: str) -> bool:
    name = _entry_name(entry)
    return name.startswith("weekly") or name.startswith("all")


def is_daily_entry(entry: str) -> bool:
    return covers_daily(entry) and not covers_weekly(entry)


def wants_download(entry: str) -> bool:
    return not _entry_name(entry).endswith("_ferry")


def wants_ferry(entry: str) -> bool:
    return not _entry_name(entry).endswith("_report")
