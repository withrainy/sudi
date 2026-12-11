# -*- coding: utf-8 -*-
"""GN-34 重量稽核自助取数（新一代 KPI 报表导出原始 CSV + 内网发信）。"""
from __future__ import annotations

DEMAND = "GN-34"
ENTRY_NAMES = ("daily", "monthly")

STEP_CODES = {
    "GN-34-日报": "daily",
    "GN-34-月报": "monthly",
}

NEEDS_BROWSER_ENTRIES = frozenset({"daily", "monthly"})

SCENE_NAME = "重量稽核自助取数"
REPORT_TITLE = "重量不符的问题邮件预公示(归属运营部)"

REPORT_TOLIST = (
    "/kpi-web/a/transquality/kpiweightdiscrepancyerrmailcount/tolist"
)
REPORT_LIST = (
    "/kpi-web/a/transquality/kpiweightdiscrepancyerrmailcount/list"
)
REPORT_EXPORT_OSS = (
    "/kpi-web/a/transquality/kpiweightdiscrepancyerrmailcount/exportOss"
)

# 与录制 HAR 一致：统计周期=日报（countType=1）、收寄来源=寄递收寄（pkpSource=1）
EXPORT_COUNT_TYPE = "1"
EXPORT_IS_ELIMINATE = "2"
EXPORT_PKP_SOURCE = "1"

CSV_NAME_DAILY = "重量不符的问题邮件预公示_每日.csv"
CSV_NAME_MONTHLY = "重量不符的问题邮件预公示_每月.csv"

# 邮件直发：超过该大小时改为 ZIP 压缩附件（字节，10 MiB）
MAIL_ATTACH_CSV_MAX_BYTES = 10 * 1024 * 1024

EXPORT_RETRY_TIMES = 3
EXPORT_FETCH_TIMEOUT_DAILY = 120
EXPORT_FETCH_TIMEOUT_MONTHLY = 600

# 日报数据日 = 运行日 − 1；近窗补缺 BACKFILL_LOOKBACK_DAYS=10（见 AGENTS.md §6.4.4）
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

SIDE_BY_NUM: dict[int, str] = {}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)