# -*- coding: utf-8 -*-
"""GN-94 CRM 政务行业客户明细导出（登记册 94-GN）。

一步内网：登录 CRM（FineReport 报表）→ 按月份区间导出 31 个省
「行业客户分析明细（月）-按揽收机构」→ 打包 ZIP → 内网直发邮件。

需求来源：集团公司寄递事业部国内业务部
《CRM政务行业客户明细导出》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

DEMAND = "GN-94"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-94": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "CRM政务行业客户明细导出"
REPORT_TITLE = "行业客户分析明细（月）-按揽收机构"

# 月报：仅本期报告月（默认上一个月）
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# FineReport 报表路径
REPORT_PATH = "/WebReport_SD/decision/view/report"
MAIN_REPORTLET = "ps/jd_fbis/202212_ls/004_ST_CMS_FBIS_TR_CUST_DTL_ANALY_M.cpt"
# 明细报表（跳转后）
DETAIL_REPORT_PATH = "/ps/jd_fbis/202212_ls/004_ST_CMS_FBIS_TR_CUST_DTL_ANALY_M_1.cpt"
# 跳转 URL 中的 viewlet 参数（录制的双重 URL 编码形式）
DETAIL_VIEWLET_ENCODED = (
    "%252Fps%252Fjd_fbis%252F202212_ls%252F004_ST_CMS_FBIS_TR_CUST_DTL_ANALY_M_1.cpt"
)

EXPORT_FLAG = "0"

# 查询条件（需求文档「筛选条件」表）
IND_1ST_CATE_ID = "ZW"
SPEC_TYPE_ID = "01','06"
PRD_1ST_CATE_ID = "CP"
PRD_2ND_CATE_ID = "CP01-P','CP07-P"
PRD_3RD_CATE_ID = "CP0701-P','CP0704-P"
PRD_4TH_CATE_ID = (
    "CP0701','CP070101-P','CP070103','CP070104','CP070105',"
    "'CP0704','CP070401','CP070402','CP070403','CP070404','CP070405"
)

TOTAL_LEVEL = "2"
TOTAL_TYPE = "0"
STATISTICAL_UNIT_1 = "1"
STATISTICAL_UNIT_2 = "0"
WITH_THEN_LOWER = "1"
STOCK_INCREASE = "2"
PROV_ORG_RANGE = "00003500','00000100"
TEXTEDITOR0_C_VALUE = (
    'PROV_ID+"||"+CITY_ID+"||"+COUNTY_ID+"||"+DOT_ORG_ID+"||"+orgId+"||"+operatorCode'
)

# 主表「显示记录数」与明细「显示记录数」
MAIN_TOP_1 = "10000"
MAIN_TOP_2 = "340000"
TOP_FACTOR = 34
EXPORT_ROW_COUNT = "1000000"

# 31 个省级区划（省代码、省名称）
PROVINCE_LIST: tuple[tuple[str, str], ...] = (
    ("110000", "北京市"),
    ("120000", "天津市"),
    ("130000", "河北省"),
    ("140000", "山西省"),
    ("150000", "内蒙古自治区"),
    ("210000", "辽宁省"),
    ("220000", "吉林省"),
    ("230000", "黑龙江省"),
    ("310000", "上海市"),
    ("320000", "江苏省"),
    ("330000", "浙江省"),
    ("340000", "安徽省"),
    ("350000", "福建省"),
    ("360000", "江西省"),
    ("370000", "山东省"),
    ("410000", "河南省"),
    ("420000", "湖北省"),
    ("430000", "湖南省"),
    ("440000", "广东省"),
    ("450000", "广西壮族自治区"),
    ("460000", "海南省"),
    ("500000", "重庆市"),
    ("510000", "四川省"),
    ("520000", "贵州省"),
    ("530000", "云南省"),
    ("540000", "西藏自治区"),
    ("610000", "陕西省"),
    ("620000", "甘肃省"),
    ("630000", "青海省"),
    ("640000", "宁夏回族自治区"),
    ("650000", "新疆维吾尔自治区"),
)
PROVINCE_COUNT = 31

# 省明细文件名：01 北京市 1-11月政务行业客户量收分析（月）.xlsx
PROVINCE_FILE_TEMPLATE = "%02d %s 1-%d月政务行业客户量收分析（月）.xlsx"

# 单个省表下载重试次数（需求：异常后尝试三次）
EXPORT_RETRY_TIMES = 3

PAGE_LOAD_TIMEOUT_SEC = 180
EXPORT_TIMEOUT_SEC = 300
POLL_INTERVAL_SEC = 0.5
RETRY_PAUSE_SEC = 2.0

ARCHIVE_FILE_TEMPLATE = "政务行业客户量收分析（月）_{yyyymm}.zip"
MAIL_SUBJECT = "【CRM政务行业客户明细导出 {period}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据周期 {period} 的 CRM 政务行业客户明细已自动导出，请查收附件。\n"
    "{attachment_lines}\n\n"
    "原始数据共 31 个省文件，已统一打包为 ZIP 附件发送；"
    "附件内容为 CRM 报表「{report_title}」原样导出的原始数据，未经二次加工。"
)

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
