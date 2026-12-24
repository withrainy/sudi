# -*- coding: utf-8 -*-
"""GN-95 混合收寄和集包完成情况通报和考核（登记册 477-GN -> 95-GN）。

一步内网：登录新一代寄递平台（机构代码 00000100）→ 导出
  表1「混合收寄统计表_yyyyMMdd省.xlsx」（当月1号 ~ t-2，国内快递包裹+电商标快）
  表2「应集必集情况月报考核统计_yyyyMMdd省.xls」（当月1号 ~ t-1，省际+省内）
→ 按参考文件口径生成「混合收寄和集包率计算mmDD.xlsx」→ 内网直发邮件。

需求来源：集团公司寄递事业部国内业务部
《混合收寄和集包完成情况通报和考核》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

DEMAND = "GN-95"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-95": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "混合收寄和集包完成情况通报和考核"

# 按数据日（当天日期，t）；留空时自动补近窗缺口。
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# 需求：每周一、周四下午两点，每月 4 号下午两点。
SCHEDULE_WEEKDAYS = (0, 3)  # 周一、周四（date.weekday()）
SCHEDULE_MONTH_DAY = 4

# 新一代寄递平台登录后选择的目标机构（需求 3.1.2）。
ORG_CODE = "00000100"

# ---- 新一代寄递平台报表入口（网络录制 HAR 实测路径） ----
MIX_REPORT_PAGE = "/pkm-web/a/pkm/mixpostreport/main"
MIX_QUERY_PATH = "/pkm-web/a/pkm/mixpostreport/queryList"
MIX_EXPORT_PATH = "/pkm-web/a/pkm/mixpostreport/queryListExport"

SHOULD_REPORT_PAGE = "/report-web/a/report/urspcsshouldmust/list"
SHOULD_RESULT_PATH = "/report-web/a/report/urspcsshouldmust/result"
SHOULD_EXPORT_LOG_PATH = "/report-web/a/report/urspcsshouldmust/setFindExportlog"

# ---- 表1 混合收寄统计表查询条件（HAR: queryList / queryListExport） ----
MIX_QUERY_TYPE = 0          # 日报
MIX_QUERY_TYPE_NAME = "日报"
MIX_QUERY_LEVEL = 0         # 省
MIX_QUERY_LEVEL_NAME = "省"
MIX_BASE_PRODUCT_NO = "11312,11510"  # 国内快递包裹、电商标快
MIX_BASE_PRODUCT_NAME = "国内快递包裹,电商标快"
MIX_ADJUST_TYPE = ""
MIX_ADJUST_TYPE_NAME = "全部"
MIX_DEFAULT_PROVINCE_NAME = "--选择省--"
MIX_DEFAULT_CITY_NAME = "--选择市--"
MIX_DEFAULT_COUNTY_NAME = "--选择区/县--"
MIX_PAGE_NO = 1
MIX_PAGE_SIZE = 50

# ---- 表2 应集必集情况月报考核统计查询条件（HAR: result 表单） ----
SHOULD_STATISTICS_TYPE = 1     # 省
SHOULD_SCOPE_FLAGS = (1, 2)    # 省际、省内
SHOULD_WEIGHT_FLAGS = (1, 2, 3)  # 0-1kg、1-2kg、2-3kg
SHOULD_VOLUME_FLAG = 1         # 符合尺寸
SHOULD_FRESH_FLAG = 0
SHOULD_DISP_TYPE = 1
SHOULD_CYCLE_STATE = 1
SHOULD_IS_SCOPE_ALL = 1
SHOULD_BASE_PRODUCT_CODES = (11312, 11510)

# ---- 原始数据文件名（需求 3.1.2「原始数据下载」） ----
MIX_RAW_FILE_TEMPLATE = "混合收寄统计表_{yyyymmdd}省.xlsx"
SHOULD_RAW_FILE_TEMPLATE = "应集必集情况月报考核统计_{yyyymmdd}省.xls"
RAW_FILE_TITLES = {
    "mix": "混合收寄统计表",
    "should": "应集必集情况月报考核统计",
}

# ---- 结果文件（需求 3.1.2「结果文件处理」） ----
RESULT_FILE_TEMPLATE = "混合收寄和集包率计算{mmdd}.xlsx"
RESULT_TITLE_TEMPLATE = "{year}年{month}月1-{day}日各省国内业务混收与集包完成情况"
RESULT_SHEET_NAME = "Sheet1"
TOTAL_LABEL = "全国"
PROVINCE_COUNT = 31

# 表1 原始表必需表头（校验用）
MIX_REQUIRED_HEADERS = (
    "序号",
    "省份名称",
    "总收寄量",
    "混合业务量",
    "混合收入",
    "混合占比",
)
MIX_TOTAL_NAME = "合计"

# 表2 原始表必需表头（校验用）
SHOULD_REQUIRED_HEADERS = (
    "序号",
    "省份",
    "应集邮件量",
    "已集邮件量",
    "未集邮件量",
    "集包百分比",
)

# ---- 目标值（固定值，取参考结果文件《混合收寄和集包率计算1212.xlsx》） ----
MIX_TARGETS: dict[str, float] = {
    "全国": 0.842627522668164,
    "广东": 0.943550600774671,
    "安徽": 0.921209249993946,
    "浙江": 0.949837149269432,
    "江苏": 0.927856615266776,
    "江西": 0.818963194532569,
    "湖北": 0.896501624356049,
    "福建": 0.854619956539558,
    "河南": 0.842540508613791,
    "上海": 0.832640986049592,
    "四川": 0.772570636742295,
    "湖南": 0.816595398449456,
    "辽宁": 0.514504592249009,
    "山东": 0.686727462491431,
    "吉林": 0.702576881221046,
    "重庆": 0.699721479472492,
    "天津": 0.512004931129392,
    "河北": 0.625044567335528,
    "陕西": 0.646051796818838,
    "宁夏": 0.548375411341923,
    "北京": 0.477586649660713,
    "新疆": 0.51349355497407,
    "内蒙古": 0.713029835782325,
    "广西": 0.517990591871322,
    "西藏": 0.452472958011697,
    "山西": 0.447752555572676,
    "黑龙江": 0.477848195140217,
    "云南": 0.432891226162059,
    "贵州": 0.479342605242594,
    "甘肃": 0.463939598844063,
    "海南": 0.480027705147822,
    "青海": 0.334513268395507,
}

SHOULD_TARGETS: dict[str, float] = {
    "全国": 0.95,
    "广东": 0.96,
    "安徽": 0.95,
    "浙江": 0.98,
    "江苏": 0.95,
    "江西": 0.95,
    "湖北": 0.95,
    "福建": 0.95,
    "河南": 0.95,
    "上海": 0.95,
    "四川": 0.95,
    "湖南": 0.95,
    "辽宁": 0.95,
    "山东": 0.95,
    "吉林": 0.95,
    "重庆": 0.95,
    "天津": 0.95,
    "河北": 0.95,
    "陕西": 0.95,
    "宁夏": 0.95,
    "北京": 0.96,
    "新疆": 0.95,
    "内蒙古": 0.95,
    "广西": 0.95,
    "西藏": 0.95,
    "山西": 0.95,
    "黑龙江": 0.95,
    "云南": 0.95,
    "贵州": 0.95,
    "甘肃": 0.95,
    "海南": 0.95,
    "青海": 0.95,
}

# 模拟考核系数（需求：混合收寄 0.05、应集必集 0.2，结果单位万元）
MIX_ASSESS_FACTOR = 0.05
SHOULD_ASSESS_FACTOR = 0.2
ASSESS_DIVISOR = 10000.0
# 应集必集奖励使用全国模拟考核金额的一半
SHOULD_REWARD_POOL_RATIO = 0.5

# 单个原始表下载异常重试三次（需求 4.1 异常处理 1）
EXPORT_RETRY_TIMES = 3
MIX_LIST_TIMEOUT_SEC = 180
MIX_EXPORT_TIMEOUT_SEC = 300
SHOULD_RESULT_TIMEOUT_SEC = 300
RETRY_PAUSE_SEC = 2.0

# ---- 邮件 ----
MAIL_SUBJECT = "【混合收寄和集包完成情况通报和考核 {data_date}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据日期 {data_date} 的混合收寄和集包完成情况通报和考核已自动完成，请查收附件：\n"
    "{attachment_lines}\n\n"
    "附件包含新一代寄递平台导出的原始数据（表1 混合收寄统计表、"
    "表2 应集必集情况月报考核统计）及生成的结果文件《{result_name}》。"
)

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
