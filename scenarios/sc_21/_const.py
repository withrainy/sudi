# -*- coding: utf-8 -*-
"""SC-21 市场部两法通报取数（登记册 21-SC）常量定义。

包含两个入口：
1. 月报（``intranet``，步骤码 ``SC-21-月报``，22 张表；1 月 13 张）：
  - 客户收入分析（月）       3 态（全部/存量/新增）× 2 轮 = 6
  - 流失客户分析（月）       6 态 × 2 轮                  = 12
  - 重点关注客户情况月表-业财                             = 1
  - 流失挽回客户跟进情况统计报表（月）                    = 1
  - 流失客户跟进情况统计报表（月）                        = 1
  - 预警简报（CRM Vue/API）                               = 1

2. 周报（``weekly``，步骤码 ``SC-21-周报``，8 张表，默认统计日=上一周的周日）：
  - 多活动报表（省份 + 全国明细）                         = 2（统计日=上周日）
  - 寄递营销目标完成进度监控表                            = 1（统计日=上周日）
  - 各省营销人员队伍建设及业绩完成情况表（汇总 + 明细）   = 2（统计日=上周日）
  - 存量提升成效监控报表                                  = 1（统计日=上周日）
  - 竞品策反成效监控报表                                  = 1（统计日=上周日）
  - 客户收入分析（日）                                    = 1（区间=上周一～上周日）

3. 周报月度运行（``weekly_monthly``，步骤码 ``SC-21-周报-月度``，同 8 张表，默认上月）：
  - 前 7 张单日快照表                                     = 7（统计日=上月月末）
  - 客户收入分析（日）                                    = 1（区间=上月1号～上月月末）

需求 4.1 整体运行异常预警邮件按业务要求忽略，仅返回失败 outcome。
"""
from __future__ import annotations

DEMAND = "SC-21"
ENTRY_NAMES = ("intranet", "weekly", "weekly_monthly")

STEP_CODE_MONTHLY = "SC-21-月报"
STEP_CODE_WEEKLY = "SC-21-周报"
STEP_CODE_WEEKLY_MONTHLY = "SC-21-周报-月度"

STEP_CODES: dict[str, str] = {
    STEP_CODE_MONTHLY: "intranet",
    STEP_CODE_WEEKLY: "weekly",
    STEP_CODE_WEEKLY_MONTHLY: "weekly_monthly",
}

WORK_DIR_NAME_BY_ENTRY: dict[str, str] = {
    "intranet": STEP_CODE_MONTHLY,
    "weekly": STEP_CODE_WEEKLY,
    "weekly_monthly": STEP_CODE_WEEKLY_MONTHLY,
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet", "weekly", "weekly_monthly"})
SCENE_NAME = "两法通报取数（每月）"
WEEKLY_SCENE_NAME = "两法通报取数（每周）"
WEEKLY_MONTHLY_SCENE_NAME = "两法通报取数（周报月度）"

# 月报：仅本期报告月（默认上一自然月）
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# ---- FineReport 固定路径 ----
REPORT_PATH = "/WebReport_SD/decision/view/report"
EXPORT_FLAG = "0"

REPORTLET_C002 = "ps/jd_fbis/202212_yx/002_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt"
REPORTLET_C006 = "ps/jd_fbis/202212_yx/006_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt"
REPORTLET_C014 = "ps/jd/wz/14_ST_EMS_BCK_FOCUS_CUST_INCOME_ANALY_YYYYMM_V2_1.cpt"
REPORTLET_C005 = "ps/jd/wz/05_EMS_KNOW_CHANGE_LOST_RECOVER_CUST_1.cpt"
REPORTLET_C001 = "ps/jd/wz/01_ST_EMS_CUST_LOST_FOLLOW_M_20230420.cpt"

# ---- HAR 实测公共参数常量 ----
LEVEL_FIXED = "1"
TOTAL_LEVEL_PROVINCE = "2"  # 省 / 省份
TOTAL_TYPE_ZONE = "0"  # 按区划
WITH_THEN_LOWER_YES = "1"
STATISTICAL_UNIT_1 = "1"
STATISTICAL_UNIT_2 = "0"
IS_CANCEL_CUST_NO = "0"
TOP_1 = "10000"
TOP_2 = "340000"
PROV_ID_HQ = "00000100','00003500"
PROV_ID_HQ_WITH_UNKNOWN = "00000100','00003500','999998"

# c002 客户收入分析（月）
C002_SHOW_TYPE_BY_SPEC = "1"  # 按专业展开
C002_IS_STATIS_TYPE_LEGAL = "1"  # 法定客户
C002_IS_SHOW = "1"
C002_TEXTEDI_C = (
    'PROV_ID+"||"+CITY_ID+"||"+COUNTY_ID+"||"+DOT_ORG_ID+"||"+orgId+'
    '"||"+operatorCode+"||"+STAT_START_DATE+"||"+STAT_END_DATE+'
    '"||"+CONT_START_DATE+"||"+CONT_END_DATE'
)
# (中文标签, STOCK_INCREASE_1, IS_STATIS_TIME)
C002_STATES: tuple[tuple[str, str, str], ...] = (
    ("全部", "2", "+"),
    ("存量", "0", "1"),
    ("新增", "1", "1"),
)

# c006 流失客户分析（月）
C006_IS_STATIS_TYPE_LEGAL = "1"  # 法定客户
C006_SHOW_TYPE = "1"
C006_LOST_CUST_ALL = "1"  # 全部
C006_LOST_CUST_NON_ECO = "0"  # 非电商（crm2.har 实测）
C006_SPEC_ALL = "01','02','03','04','06','999998"
# (中文标签, SPEC_TYPE_ID_1, LOST_CUST_TYPE_1)
C006_VARIANTS: tuple[tuple[str, str, str], ...] = (
    ("全选", C006_SPEC_ALL, C006_LOST_CUST_ALL),
    ("特快", "01", C006_LOST_CUST_ALL),
    ("快包", "02", C006_LOST_CUST_ALL),
    ("国际", "03", C006_LOST_CUST_ALL),
    ("特快加快包", "01','02", C006_LOST_CUST_ALL),
    ("全选-非电商", C006_SPEC_ALL, C006_LOST_CUST_NON_ECO),
)

# c014 重点关注客户情况月表-业财（crm3.har 实测）
C014_CUST_STAT_LEGAL = "1"  # 法定客户
C014_FULL_SPEC = "0"
C014_LAST_Y_CUST_LVL = "100"
C014_SHOW_TYPE = "1"

# c005 / c001 流失挽回与流失跟进（op=view）
ACC_TYPE_CURRENT_YEAR = "2"  # 当年
IS_MAX_FLAG = "1"

# ---- 预警简报（CRM Vue / JSON POST 接口） ----
WARNING_API_PATH = "/keyCustomersWarning/v2/rules/exportSummaryData"
WARNING_PAGE_PATH = "/retention/customerAlertRiseRule/alertBriefReport"
WARNING_GROUP_ID = 33
WARNING_RULE_GROUP = "总部、集团规则组"
WARNING_SUMMARY_TAB = "按收入预警汇总表"
WARNING_BUSINESS_LINE_DEFAULT = "B"

# ---- 周报 FineReport 报表与 HAR 实测常量（8 张表） ----
WEEKLY_REPORTLET_ACT_PROV = "ps/jt/202212_dhd/003_SHIJIAN_YX_SD_1_V2.cpt"
WEEKLY_VIEWLET_ACT_NAT_ENCODED = (
    "%252Fps%252Fjt%252F202212_dhd%252F003_SHIJIAN_YX_SD_2_V2.cpt"
)
WEEKLY_REPORTLET_TARGET = (
    "ps/jd_fbis/202407_yx/17_ST_CNPS_MKT_TARGET_CUST_INCOME_STAT_YYYYMMDD_1.cpt"
)
WEEKLY_REPORTLET_TEAM_SUM = (
    "/ps/jt/202212_dhd/38_ST_EMS_REP_MARKET_SEC_ABNORMAL_DTL_YYYYMMDD_V1.cpt"
)
WEEKLY_VIEWLET_TEAM_DTL_ENCODED = (
    "%252Fps%252Fjt%252F202212_dhd%252F"
    "38_ST_EMS_REP_MARKET_SEC_ABNORMAL_DTL_YYYYMMDD_1_V1.cpt"
)
WEEKLY_REPORTLET_STOCK = (
    "/ps/jt/kh_2/32_ST_CNPS_LIST_STOCK_ICR_LEGAL_CUST_MONITOR_DTL_M.cpt"
)
WEEKLY_REPORTLET_COMPETE = (
    "/ps/jt/kh_2/30_ST_CNPS_LIST_COMPETE_STRATEGY_LEGAL_CUST_MONITOR_DTL_M.cpt"
)
WEEKLY_REPORTLET_INCOME_D = (
    "ps/jd_fbis/202212_yx/001_ST_CMS_FBIS_MC_CUST_DTL_ANALY_D.cpt"
)

# 多活动报表常量（sd.crm.chinapost.com.cn-活动省.har / .har 实测）
W_ACT_BUSI_1 = "B"
W_ACT_BELONG_PLATE = "A"
W_ACT_CREATE_LVL_ALL = "0"  # 全国
W_ACT_LEVEL_60 = "60"
W_ACT_STATUS_RUNNING = "3"  # 执行中
W_ACT_UNIT_AMT = "2"
W_ACT_UNIT_NUM = "1"

# 寄递营销目标完成进度监控表常量（all.har 实测）
W_TARGET_DECIMAL_1 = "2"
W_TARGET_DECIMAL_2 = "#0.00"
W_TARGET_UNIT_AMT = "2"  # 亿
W_TARGET_UNIT_CUST = "1"  # 万
W_TARGET_TYPE_ISSUED = "1"  # 下发目标
W_TARGET_PROV_ALL = (
    "100000','110000','120000','130000','140000','150000','210000','220000',"
    "'230000','310000','320000','330000','340000','350000','360000','370000',"
    "'410000','420000','430000','440000','450000','460000','500000','510000',"
    "'520000','530000','540000','610000','620000','630000','640000','650000',"
    "'810000','860000','870000','880000"
)
W_TARGET_AAA = (
    'PROV_ID+"||"+CITY_ID+"||"+COUNTY_ID+"||"+DOT_ORG_ID+"||"+orgId+'
    '"||"+operatorCode'
)

# 各省营销人员队伍建设及业绩完成情况表常量（all.har / 营销省明细.har 实测）
W_TEAM_AMT_TYPE = "2"  # 折算后
W_TEAM_BUSI_CODE = "A','B"
W_TEAM_CUST_STATUS = "1"  # 生效
W_TEAM_CUST_TYPE = "1"  # 正式
W_TEAM_MARKETER_TYPE = "客户经理','行业经理"
W_TEAM_NATURE = "1"  # 专职
W_TEAM_SALE_EMP_SIGN = "1"
W_TEAM_TOTAL_LEVEL_PROV = "1"  # 省份
W_TEAM_DTL_SHOW_1 = "0"
W_TEAM_DTL_TOP_1 = "100000"  # 需求书 3.1：明细表显示记录数 100000

# 存量提升 / 竞品策反成效监控报表常量（all.har 实测）
W_MONITOR_CREATE_LEVEL = "0"
W_MONITOR_SHOW_LEVEL = "1"
W_MONITOR_TOTAL_LEVEL_PROV = "1"  # 省份
W_MONITOR_UNIT_AMT = "2"
W_MONITOR_UNIT_NUM = "1"

# 客户收入分析（日）常量（all.har 实测）
W_INCOME_D_STOCK_ALL = "2"
W_INCOME_D_STATIS_TIME = "+"
W_INCOME_D_CY = "1"
W_INCOME_D_LY = "0"

# ---- 产物与邮件模板（按需求书 3.3） ----
ARCHIVE_FILE_TEMPLATE = "市场营销部每月RPA取数-{yyyymm}.zip"
MAIL_SUBJECT = "市场营销部每月RPA取数-{yyyymm}"
MAIL_BODY = (
    "两法通报取数已执行完成。\n\n"
    "报告月：{period}\n"
    "实际打包：{packed_count} 个表（应有 {expected_count} 个）\n"
    "压缩包：{zip_name}\n\n"
    "包含文件：\n"
    "{file_lines}"
)

WEEKLY_ARCHIVE_FILE_TEMPLATE = "市场营销部每周RPA取数-{yyyymmdd}.zip"
WEEKLY_MAIL_SUBJECT = "市场营销部每周RPA取数-{yyyymmdd}"
WEEKLY_MAIL_BODY = (
    "两法通报取数（每周）已执行完成。\n\n"
    "统计日期：{stat_date}（客户收入分析区间：{income_start}～{income_end}）\n"
    "实际打包：{packed_count} 个表（应有 {expected_count} 个）\n"
    "压缩包：{zip_name}\n\n"
    "包含文件：\n"
    "{file_lines}"
)

WEEKLY_MONTHLY_ARCHIVE_FILE_TEMPLATE = "市场营销部每周RPA取数-月度-{yyyymm}.zip"
WEEKLY_MONTHLY_MAIL_SUBJECT = "市场营销部每周RPA取数-月度-{yyyymm}"
WEEKLY_MONTHLY_MAIL_BODY = (
    "两法通报取数（周报月度）已执行完成。\n\n"
    "报告月：{period}\n"
    "统计日期：{stat_date}（客户收入分析区间：{income_start}～{income_end}）\n"
    "实际打包：{packed_count} 个表（应有 {expected_count} 个）\n"
    "压缩包：{zip_name}\n\n"
    "包含文件：\n"
    "{file_lines}"
)

# ---- 超时与重试（需求 4.1：单表尝试三次） ----
EXPORT_RETRY_TIMES = 3
PAGE_LOAD_TIMEOUT_SEC = 180
EXPORT_TIMEOUT_SEC = 300
WARNING_API_TIMEOUT_SEC = 60
WARNING_UI_TIMEOUT_SEC = 240
POLL_INTERVAL_SEC = 0.5
RETRY_PAUSE_SEC = 2.0

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
    2: "weekly",
    3: "weekly_monthly",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
