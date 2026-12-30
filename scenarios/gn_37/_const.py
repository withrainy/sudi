# -*- coding: utf-8 -*-
"""GN-37 国内业务账期外欠费通报（登记册 37-GN）。

当前只做原始 CSV 离线下载。制表、发信后续再接。
月份口径：留空取运行日的上一自然月作为报告月。
12 月 8 日跑：下载 11 月原始表；生成通报还要 10 月原始表（上月末欠费），
以及 11 月特快/快包经营汇总。手工指定报告月 1 号则按该月。
"""
from __future__ import annotations

DEMAND = "GN-37"
ENTRY_NAMES = ("intranet",)
SCENE_NAME = "国内业务账期外欠费通报"

STEP_CODES: dict[str, str] = {
    "GN-37": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 月报不扫近窗；常量保留以对齐统一约定
BACKFILL_LOOKBACK_DAYS = 10

# 登录机构与查询机构都固定，不读流程参数里的机构代码
ORG_CODE = "00000100"
INST_NAME = "中国邮政集团有限公司"

# 离线导出（2026-12-11 重录）：含下级 lowerFlag=1 + orgLower=on
# 业务：特快专递 BZKD、电商标快 DSBK、快递包裹 KDBG
EXPORT_OFFLINE = (
    "/settlement-web/a/settlement/reportquery/new/"
    "newoverduearrearageagebycustmonth/exportOffline"
)
REPORT_PAGE = (
    "/settlement-web/a/settlement/reportquery/new/"
    "newoverduearrearageagebycustmonth/listMon?lowerFlag=1"
)
LOWER_FLAG = "1"
ORG_LOWER = "on"
PRODUCT_NAME = "BZKD,DSBK,KDBG"
OVER_CONTRACT_PERIOD = "0"
SORT_TYPE = "billAmount"
EXPORT_PAGE_NO = "1"
EXPORT_PAGE_SIZE = "100"

# 报表导出数据离线下载管理
EXPORT_LIST = "/billing-web/a/billing/exportcsv/list"
EXPORT_GET_URL = "/billing-web/a/billing/blsserviceorderask/getUrl"
LIST_PAGE_NO = "1"
LIST_PAGE_SIZE = "20"

MENU_NAME = "大客户欠费账龄分析月报"
FILE_TITLE = "大客户欠费账龄分析月报00000100"
ATTACHMENT_TOKEN = "overduearrearageagebycustmonth_billing"

CSV_HEADER_COLUMNS = ("统计月份", "省份", "业务", "账期外欠费")

# 单表下载失败重试 3 次；离线任务本身约 10～20 分钟
EXPORT_RETRY_TIMES = 3
POLL_INTERVAL_SEC = 30
POLL_TIMEOUT_SEC = 30 * 60
FETCH_TIMEOUT_SEC = 120
# 实测全量 CSV 约 318MB、63 万行。直链落盘，超时按慢速内网留余量。
OSS_TIMEOUT_SEC = 30 * 60
# 列表时间不晚于触发时刻时，允许的时钟偏差
CLOCK_SKEW_SEC = 5 * 60
