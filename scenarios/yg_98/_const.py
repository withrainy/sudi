# -*- coding: utf-8 -*-
"""YG-98 投递环节平衡合拢通报（登记册 8481-YG98）。

一步内网：登录新一代寄递平台（机构代码 00003500）→ 查询并导出两张原始表
→ 生成《揽投部平衡合拢情况统计_yyyyMMdd.xlsx》和通报文字 → 内网直发邮件。

日期口径（与需求 3.1.2 的「当日日期」一致）::

    数据日 data_date = 运行当日（也是所有文件名里的 yyyyMMdd）
    统计截止日 stats_date = data_date - 1（昨日，即 t-1）
    t-2 查询日 baseline_date = data_date - 2

    数据表1（t-1）: 查询 开始日期=结束日期=stats_date
    数据表2（t-2）: 查询 开始日期=结束日期=baseline_date

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件；
单表下载异常仍按需求重试三次。
"""
from __future__ import annotations

DEMAND = "YG-98"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "YG-98": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {1: "intranet"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "投递环节平衡合拢通报"

# 文件/目录日期 = 当日日期（运行日）；统计截止日 = 数据日 - 1。
DEFAULT_OFFSET_DAYS = 0
STATS_OFFSET_DAYS = 1
BASELINE_OFFSET_DAYS = 2
BACKFILL_LOOKBACK_DAYS = 10

# 需求固定登录机构代码：00003500；流程参数「机构代码」可覆盖。
ORG_CODE = "00003500"

# ---------------- 新一代寄递平台接口（HAR：去掉“其它”新录制） ----------------
# 监控类报表走 monitor-web；「投递勾挑平衡合拢操作率统计(归属运管部)」页面
# 即 deliverybalanceoperationrate（HAR 中页面标题为投递勾挑平衡操作率统计）。
REPORT_LIST = "/monitor-web/a/monitor/deliverybalanceoperationrate/list"
REPORT_RESULT = "/monitor-web/a/monitor/deliverybalanceoperationrate/result"
REPORT_EXPORT = "/monitor-web/a/monitor/deliverybalanceoperationrate/export"
REPORT_IS_QUERY_ING = (
    "/monitor-web/a/monitor/deliverybalanceoperationrate/isQueryIng"
)

# 查询条件（需求 3.1.2 筛选表 / HAR 录制）
QUERY_STATISTICS_LEVEL = "06"   # 按支局/所/网点
QUERY_BUSINESS_UNIT = "B"       # 作业模式：寄递
QUERY_STATISTICS_TYPE = "2"     # 统计类型：行政区划
QUERY_REPORT_TYPE = "1"         # 日报
QUERY_ORG_LEVEL = "02"
QUERY_PROVINCE_CODE = "110000"
QUERY_CITY_CODE = "110100"
QUERY_IS_LIST_DRILL_DOWN = "1"
QUERY_IS_ALL = "2"
QUERY_PAGE_NO = "1"
QUERY_PAGE_SIZE = "100"
QUERY_PLAN_NAME = "--请选择--,"

# 核心范围：城市核心 / 城市非核心 / 辖县核心 / 辖县非核心（A/B/C/D）。
# 业务反馈导出条件需去掉「其他」(E)，新录制 HAR 的 result 为重复字段
# core=A&core=B&core=C&core=D，结果页 exportForm 的 core 为逗号串 A,B,C,D。
QUERY_CORE_VALUES = ("A", "B", "C", "D")
QUERY_CORE_EXPORT = ",".join(QUERY_CORE_VALUES)

# ---------------- 两张原始数据表 ----------------
TABLE_T1 = "t1"
TABLE_T2 = "t2"
TABLE_KINDS = (TABLE_T1, TABLE_T2)

TABLE_LABELS = {
    TABLE_T1: "表1 数据表1(t-1)",
    TABLE_T2: "表2 数据表2(t-2)",
}

# 文件名里的 {D} = 数据日 yyyyMMdd（当日日期，不是统计截止日）。
TABLE_FILE_TEMPLATES = {
    TABLE_T1: "揽投生产机构投递勾挑平衡操作率明细表{D}_（t-1）.xls",
    TABLE_T2: "揽投生产机构投递勾挑平衡操作率明细表{D}_（t-2）.xls",
}

# 查询日期相对数据日的偏移天数：t-1 为昨日，t-2 为前日。
TABLE_QUERY_OFFSET_DAYS = {
    TABLE_T1: STATS_OFFSET_DAYS,
    TABLE_T2: BASELINE_OFFSET_DAYS,
}

RESULT_FILE_TEMPLATE = "揽投部平衡合拢情况统计_{D}.xlsx"
NOTICE_FILE_NAME = "通报文字.txt"
RESULT_TEMPLATE_NAME = "template_YG-98.xlsx"
RESULT_TITLE_PREFIX = "揽投部平衡合拢情况统计-"
RESULT_TITLE_TEMPLATE = "揽投部平衡合拢情况统计-{month}月{day}日"
RESULT_SHEET_TITLE = "输出表格"

RESULT_HEADERS = (
    "序号",
    "省份",
    "生产机构数",
    "不合格生产机构数",
    "环比(个)",
    "未平衡合拢机构占比",
)
TOTAL_ROW_LABEL = "全国"

# 原始表字段（严格按导出表头）
RAW_REQUIRED_HEADERS = (
    "省份名称",
    "地市名称",
    "县市名称",
    "投递部代码",
    "投递部名称",
    "核心范围",
    "生产天数",
    "勾挑核对天数",
    "勾挑核对操作率(%)",
    "平衡合拢天数",
    "平衡合拢操作率(%)",
    "合计天数",
    "合计操作率(%)",
)

TOTAL_ROW_NAMES = frozenset({"合计", "总计", "全国合计"})

# 不合格：合计操作率(%) < 100
UNQUALIFIED_RATE_THRESHOLD = 100.0

# 重点问题省份：不合格机构数 >= 4。需求文字写“>4”，但需求样例与参考
# 《通报文字.docx》都包含内蒙古 4 个，故按 >=4 实现。
FOCUS_PROVINCE_MIN_COUNT = 4
# 重点问题地市：不合格机构数 >= 2。
FOCUS_CITY_MIN_COUNT = 2
# 通报中连续 2 天未落实平衡合拢操作的问题机构：按省份行政顺序取前 4 个，
# 其余用“等”省略（与参考《通报文字.docx》一致）。
CONTINUOUS_INSTITUTION_LIMIT = 4

# 结果文件固定 31 个省份（简称顺序 = 行政区划惯例顺序；同值按该顺序稳定排序）。
PROVINCES = (
    "北京市",
    "天津市",
    "河北省",
    "山西省",
    "内蒙古自治区",
    "辽宁省",
    "吉林省",
    "黑龙江省",
    "上海市",
    "江苏省",
    "浙江省",
    "安徽省",
    "福建省",
    "江西省",
    "山东省",
    "河南省",
    "湖北省",
    "湖南省",
    "广东省",
    "广西壮族自治区",
    "海南省",
    "重庆市",
    "四川省",
    "贵州省",
    "云南省",
    "西藏自治区",
    "陕西省",
    "甘肃省",
    "青海省",
    "宁夏回族自治区",
    "新疆维吾尔自治区",
)

# ---------------- 通报文字（需求 3.1.2「通报文字生成」） ----------------
NOTICE_CHANGE_UP = "增加"
NOTICE_CHANGE_DOWN = "下降"
NOTICE_CHANGE_FLAT = "持平"
NOTICE_EMPTY = "无"

NOTICE_PART1_TEMPLATE = (
    "【揽投部平衡合拢操作】{date_cn}全网未落实平衡合拢制度揽投部"
    "{total}个，环比昨日{change_desc}{change_abs}个。"
)
NOTICE_PART2_PREFIX = "❗❗❗重点问题省份："
NOTICE_PART3_PREFIX = (
    "❗❗❗重点问题地市：揽投部勾挑平衡合拢操作不达标数量较多地市："
)
NOTICE_PART4_PREFIX = "❗❗❗连续2天未落实平衡合拢操作问题机构："
NOTICE_PART4_ZERO_SUFFIX = "昨日100%落实平衡合拢"
NOTICE_PART4_TAIL = (
    "等省不平衡机构较多，请上述省份终端组逐地市逐机构分析原因并上报原因，"
    "督办责任单位落实整改，做到班清日结。"
)

# ---------------- 邮件 ----------------
# 需求未固定主题，取通报名称 + 统计截止日。
MAIL_SUBJECT = "运营管理部—投递环节平衡合拢通报（{date_cn}）"

# ---------------- 下载重试 / 超时 ----------------
EXPORT_RETRY_TIMES = 3
RETRY_PAUSE_SEC = 2.0
EXPORT_FETCH_TIMEOUT = {
    TABLE_T1: 600,
    TABLE_T2: 600,
}
