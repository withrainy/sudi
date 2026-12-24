# -*- coding: utf-8 -*-
"""YG-99 违规投交包裹柜自提点邮件统计表取数（登记册 8482-YG99）。

一步内网：登录新一代寄递平台（机构代码 00003500）→ 按需求条件导出四张原始表
→ 生成《违规投交包裹柜自提点邮件统计_yyyyMMdd.xlsx》并生成五段通报文字
→ 内网直发邮件（原始数据 + 结果文件 + 通报文字）。

数据日 ``data_date`` 是统计日 t-1（运行日 - 1 天），也是文件名里的 yyyyMMdd：

* 数据表1：省维度 t-1（statisticsLevel=03，查询 data_date）；
* 数据表2：省维度 t-2（statisticsLevel=03，查询 data_date - 1）；
* 数据表3：地市维度（statisticsLevel=04，查询 data_date）；
* 数据表4：机构维度（statisticsLevel=06，查询 data_date）。

需求来源：集团公司寄递事业部运营管理部
《违规投交包裹柜自提点邮件统计表取数需求文档》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件；
单表下载异常仍按需求 4.1 重试三次。
"""
from __future__ import annotations

DEMAND = "YG-99"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "YG-99": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "违规投交包裹柜自提点邮件统计表取数"

# 文件/查询日期：数据日 D = 运行日 - 1（昨日日期，t-1）。
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

# 需求固定登录机构代码：00003500；流程参数「机构代码」可覆盖。
ORG_CODE = "00003500"

# ---------------- 新一代寄递平台接口（HAR：10.4.188.1） ----------------
VIOLATION_LIST = "/report-web2/a/report/tdgl/violationpackagemail/list"
VIOLATION_RESULT = "/report-web2/a/report/tdgl/violationpackagemail/result"
VIOLATION_EXPORT = "/report-web2/a/report/tdgl/violationpackagemail/export"

# HAR 实测统计层级码值：按省 03 / 按市 04 / 按支局所网点 06。
STATISTICS_LEVEL_PROVINCE = "03"
STATISTICS_LEVEL_CITY = "04"
STATISTICS_LEVEL_ORG = "06"

# 查询条件固定值（HAR 2026-12-24 录制）
QUERY_ORG_LEVEL = "02"
QUERY_BUSINESS_UNIT = ""
QUERY_STATISTICS_TYPE = "2"
QUERY_SELF_TYPE = "2"
QUERY_IS_DETAIL = "1"
QUERY_IS_SHOW_COMPANY = "0"
QUERY_IS_DATE = "0"
QUERY_IS_BRAND = "0"
QUERY_REPORT_TYPE = "1"
# 邮件种类：即日达、特快专递、标快、电商标快（HAR 表单值）
QUERY_YJZL_VALUES = ("402", "400", "403", "404")
QUERY_YJZL_EXPORT = ",".join(QUERY_YJZL_VALUES)

# ---------------- 四张原始数据表 ----------------
TABLE_PROVINCE_T1 = "province_t1"
TABLE_PROVINCE_T2 = "province_t2"
TABLE_CITY = "city"
TABLE_ORG = "org"
TABLE_KINDS = (
    TABLE_PROVINCE_T1,
    TABLE_PROVINCE_T2,
    TABLE_CITY,
    TABLE_ORG,
)

TABLE_LABELS = {
    TABLE_PROVINCE_T1: "表1 省维度t-1",
    TABLE_PROVINCE_T2: "表2 省维度t-2",
    TABLE_CITY: "表3 地市维度",
    TABLE_ORG: "表4 机构维度",
}

TABLE_STATISTICS_LEVELS = {
    TABLE_PROVINCE_T1: STATISTICS_LEVEL_PROVINCE,
    TABLE_PROVINCE_T2: STATISTICS_LEVEL_PROVINCE,
    TABLE_CITY: STATISTICS_LEVEL_CITY,
    TABLE_ORG: STATISTICS_LEVEL_ORG,
}

# 查询日期相对数据日的偏移：表2 查 t-2（数据日 - 1），其余查 t-1（数据日）。
TABLE_QUERY_OFFSET_DAYS = {
    TABLE_PROVINCE_T1: 0,
    TABLE_PROVINCE_T2: 1,
    TABLE_CITY: 0,
    TABLE_ORG: 0,
}

# 原始表文件名（需求 3.1.2）；{D} = yyyyMMdd（昨日日期）。
TABLE_FILE_TEMPLATES = {
    TABLE_PROVINCE_T1: "违规投交包裹柜自提点邮件统计表（省维度t-1）{D}.xls",
    TABLE_PROVINCE_T2: "违规投交包裹柜自提点邮件统计表（省维度t-2）{D}.xls",
    TABLE_CITY: "违规投交包裹柜自提点邮件统计表（地市维度）{D}.xls",
    TABLE_ORG: "违规投交包裹柜自提点邮件统计表（机构维度）{D}.xls",
}

# 结果文件与通报文字。
RESULT_FILE_TEMPLATE = "违规投交包裹柜自提点邮件统计_{D}.xlsx"
NOTICE_FILE_NAME = "通报文字.txt"
RESULT_TEMPLATE_NAME = "template_YG-99.xlsx"
RESULT_TITLE = "特快邮件擅自投交自提点"

TOTAL_ROW_NAMES = frozenset({"合计", "总计", "全国合计"})
# 结果文件固定 31 个省份（顺序为行政区划惯例顺序，同 t-1 数值时保持该顺序）。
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

# 通报第三部分剔除的四个直辖市（省份简称）。
MUNICIPALITIES = frozenset({"北京", "上海", "天津", "重庆"})
TOP_N = 10

# 阶段目标固定值取参考结果模板《表格明细.xlsx》（省份简称 → 目标值）。
# 运行时优先从随包模板 template_YG-99.xlsx 的「省份 / 阶段目标」两列读取，
# 此表作为模板缺少某省时的兜底；模板里某省阶段目标留空时保持为空。
STAGE_TARGETS: dict[str, int] = {
    "浙江": 1500,
    "广东": 1500,
    "江苏": 1000,
    "湖北": 350,
    "福建": 440,
    "安徽": 300,
    "河北": 460,
    "重庆": 130,
    "河南": 430,
    "湖南": 250,
    "江西": 230,
    "贵州": 70,
    "辽宁": 160,
    "上海": 240,
    "云南": 110,
    "甘肃": 70,
    "山东": 410,
    "山西": 80,
    "黑龙江": 100,
    "广西": 140,
    "北京": 160,
    "新疆": 120,
    "陕西": 130,
    "青海": 40,
    "四川": 250,
    "海南": 70,
    "内蒙古": 100,
    "天津": 70,
    "吉林": 70,
    "宁夏": 20,
    "西藏": 40,
}

# ---------------- 通报文字（需求 3.1.2 表：五部分） ----------------
NOTICE_PART1_TITLE = "【运营管理部—特快邮件擅自投交自提点】"
NOTICE_PART1_BODY = (
    "{date_cn}，全网特快邮件擅自投交自提点邮件共计{total}件，"
    "环比昨日{change_desc}{change_abs}件。"
)
NOTICE_PART2_PREFIX = "❗❗❗特快擅自投交自提点突出省份："
NOTICE_PART3_PREFIX = "❗❗❗特快擅自投交自提点突出地市："
NOTICE_PART4_PREFIX = "❗❗❗特快擅自投交自提点突出机构："
NOTICE_PART5_TEMPLATE = (
    "请{provinces}等省终端管理组要针对特快邮件不预约、不上门、虚假签收等违规问题，"
    "重点督办问题机构规范投递作业，特快邮件要严格落实电话预约，按址投递，"
    "揽投员日常要及时接听客户电话，按客户要求处理投递邮件，确保投递服务质量。"
)
NOTICE_CHANGE_UP = "增加"
NOTICE_CHANGE_DOWN = "减少"
NOTICE_CHANGE_FLAT = "持平"
NOTICE_EMPTY = "无"
NOTICE_ITEM_TEMPLATE = "{name}（{qty}件）"

# ---------------- 邮件 ----------------
# 邮件主题按业务指定：运营管理部—违规投交包裹柜自提点（统计日期）。
MAIL_SUBJECT = "运营管理部—违规投交包裹柜自提点（{date_cn}）"

# ---------------- 下载重试 / 超时 ----------------
EXPORT_RETRY_TIMES = 3
RETRY_PAUSE_SEC = 2.0
EXPORT_FETCH_TIMEOUT = {
    TABLE_PROVINCE_T1: 300,
    TABLE_PROVINCE_T2: 300,
    TABLE_CITY: 300,
    TABLE_ORG: 900,
}

SIDE_BY_NUM: dict[int, str] = {1: "intranet"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
