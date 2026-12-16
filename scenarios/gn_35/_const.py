# -*- coding: utf-8 -*-
"""GN-35 客户单价监控自助取数（登记册 35-GN）。

一步内网：登录新一代寄递平台（机构固定 00003500）→ 导出 6 张
「机构量收分析表(个计)」原始表（表1~表6）→ 合并表1/3/5 为
《机构量收分析表.xlsx》（表7）→ 生成《机构量收分析表{当天日期}.xlsx》
（快包 / 电标 / 时效件 三张结果 sheet）→ 内网直发邮件（表7 + 结果文件）。

需求来源：集团公司寄递事业部国内业务部
《客户单价监控自助取数需求处理》（2026-12）。
"""
from __future__ import annotations

DEMAND = "GN-35"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-35": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "客户单价监控自助取数"
REPORT_TITLE = "机构量收分析表(个计)"

# 数据日 = 运行日 − 1（昨日）；结果文件名的 yyyyMMdd 为运行日（当天日期）。
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

# 新一代寄递平台查询机构（需求 3.1.2 功能描述）。
ORG_CODE = "00003500"
REPORT_PAGE = "/report-web2/a/report/ltgl/orgCountReceiveProduct/list"
REPORT_RESULT = "/report-web2/a/report/ltgl/orgCountReceiveProduct/result"
REPORT_EXPORT = "/report-web2/a/report/ltgl/orgCountReceiveProduct/export"

# 查询条件：基础产品多选（HAR 实测顺序）与固定业务口径。
BASE_PRODUCT_CODES = ("11610", "11210", "11312", "11111", "11510")
BASE_PRODUCT_NAME = (
    "国内标准快递(11610)国内特快专递(11210)国内快递包裹(11312)"
    "国内即日(11111)国内电商标快(11510)"
)
BASE_PRODUCT_CSV = ",".join(BASE_PRODUCT_CODES)
QUERY_STATISTICS_LEVEL = "03"
QUERY_STATISTICS_TYPE = "2"
QUERY_REPORT_TYPE = "1"
QUERY_PRODUCT_REACH_AREA = ""
QUERY_DELIVERY = "3"
QUERY_SENDER_TYPE = "2"
QUERY_MAIL_TYPE = "5"
QUERY_DISCOUNT_RATE1 = "0"
QUERY_IS_BASE_PRODUCT = "1"
QUERY_YWL_DW = "1"

# 单表下载异常重试三次（需求 4.1 异常处理 1）。
EXPORT_RETRY_TIMES = 3
EXPORT_FETCH_TIMEOUT = {
    "daily_cur": 300,
    "daily_prev": 300,
    "month_cur": 300,
    "month_prev": 300,
    "year_cur": 900,
    "year_prev": 600,
}

# ---------------- 六张原始表 ----------------
TABLE_DAILY_CUR = "daily_cur"      # 表1：昨日
TABLE_DAILY_PREV = "daily_prev"    # 表2：去年昨日（同比）
TABLE_MONTH_CUR = "month_cur"      # 表3：本月1号~昨日
TABLE_MONTH_PREV = "month_prev"    # 表4：去年本月1号~去年昨日（同比）
TABLE_YEAR_CUR = "year_cur"        # 表5：当年1月~上月
TABLE_YEAR_PREV = "year_prev"      # 表6：去年1月~去年上月（同比）

TABLE_KEYS = (
    TABLE_DAILY_CUR,
    TABLE_DAILY_PREV,
    TABLE_MONTH_CUR,
    TABLE_MONTH_PREV,
    TABLE_YEAR_CUR,
    TABLE_YEAR_PREV,
)
# 表7 合并表1/3/5
MERGED_TABLE_KEYS = (TABLE_DAILY_CUR, TABLE_MONTH_CUR, TABLE_YEAR_CUR)

RAW_FILE_PREFIX = "机构量收分析表_"
RAW_FILE_SUFFIX = ".xls"
MERGED_FILE_NAME = "机构量收分析表.xlsx"
RESULT_FILE_TEMPLATE = "机构量收分析表{D}.xlsx"

# 原始表表头必需列（导出文件表头在第 4 行，兼容其它版本从第 2 行开始）。
RAW_REQUIRED_HEADERS = (
    "省份名称",
    "基础产品",
    "产品",
    "收寄业务量(件)",
    "业务收入(元)",
)
TOTAL_ROW_NAMES = frozenset({"合计", "总计", "全国合计"})

# ---------------- 结果 sheet 口径 ----------------
GROUP_KK = "快包"
GROUP_DB = "电标"
GROUP_SJ = "时效件"
GROUP_NAMES = (GROUP_KK, GROUP_DB, GROUP_SJ)

# 基础产品编码 → 结果 sheet 分组。
GROUP_BASE_PRODUCT_CODES: dict[str, frozenset[str]] = {
    GROUP_KK: frozenset({"11312"}),          # 国内快递包裹
    GROUP_DB: frozenset({"11510"}),          # 国内电商标快
    GROUP_SJ: frozenset({"11111", "11210", "11610"}),  # 即日/特快专递/标准快递
}
# 时效件需剔除的产品（按产品名去掉括号编码后匹配）。
SIJIAN_EXCLUDED_PRODUCT_NAMES = frozenset(
    {
        "EMS集运专线",
        "抖音退换货上门取件物品",
        "拼多多退换货物品",
        "菜鸟裹裹上门取件物品",
        "EMS电商大件物品",
    }
)

PRICE_DIVISOR = 1.06
UNIT_WAN = 10000.0

SHEET_TITLE_TEMPLATE = "{date_cn}{group}业务量收分析（元/件）"
COLUMN_GROUP_TITLES = (
    "平均单价（元/件）",
    "日均量(万件）",
    "日均收入（万元）",
)
SUBHEADERS = ("当日", "同比(%)", "当月", "同比", "年累计", "同比")

NATIONAL_NAME = "全国"
PROVINCE_SHORT_NAMES = (
    "北京",
    "天津",
    "河北",
    "山西",
    "内蒙古",
    "辽宁",
    "吉林",
    "黑龙江",
    "上海",
    "江苏",
    "浙江",
    "安徽",
    "福建",
    "江西",
    "山东",
    "河南",
    "湖北",
    "湖南",
    "广东",
    "广西",
    "海南",
    "重庆",
    "四川",
    "贵州",
    "云南",
    "西藏",
    "陕西",
    "甘肃",
    "青海",
    "宁夏",
    "新疆",
)
RESULT_ROW_LABELS = (NATIONAL_NAME,) + PROVINCE_SHORT_NAMES

# ---------------- 邮件 ----------------
MAIL_SUBJECT = "【客户单价监控自助取数 {data_date}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据日期 {data_date} 的客户单价监控自助取数已自动完成，请查收附件：\n"
    "1. 表7：{merged_name}（表1/3/5 原始数据合并）；\n"
    "2. 结果文件：{result_name}（快包 / 电标 / 时效件）。\n\n"
    "附件基于新一代寄递平台「寄递报告(归属国内部)」导出数据生成。"
)
