# -*- coding: utf-8 -*-
"""YG-91 全国各省录取通知书邮件超时未妥投逾限邮件明细统计（登记册 91-YG）。

一步内网：登录新一代寄递平台 → 导出三张重点业务邮件监控原始表
（学生档案 / 录取通知书两张汇总表 + 各省明细一张）和一张违规投交包裹柜
自提点详情表 → 生成《投递环节高录通报》结果文件 → 内网直发邮件。

需求来源：集团公司寄递事业部运营管理部
《全国各省录取通知书邮件超时未妥投逾限邮件明细统计需求书》（2026-11）。
实际取数口径：明细数据不逐省点击下载，直接一次导出全部省份（按投递省区分），
再在本地按投递省汇总。
"""
from __future__ import annotations

DEMAND = "YG-91"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "YG-91": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {1: "intranet"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "全国各省录取通知书邮件超时未妥投逾限邮件明细统计"

# 文件名里的 yyyyMMdd 为当日日期（运行日）；数据日 = 运行日。
DEFAULT_OFFSET_DAYS = 0
BACKFILL_LOOKBACK_DAYS = 10

# 汇总表 / 明细表查询窗：固定起始 yyyy-07-08，结束 t-2（运行日 - 2）。
STAT_START_MONTH_DAY = (7, 8)
STAT_END_OFFSET_DAYS = 2
# 违规详情查询窗：起始/结束均为 t-1（运行日 - 1 当天）。
VIOLATION_OFFSET_DAYS = 1

# ---------------- 落盘文件名（对齐需求 3.1.2 数据表 1/2/3/4 与结果文件） ----------------
SUMMARY_STUDENT_FILE = "重点业务邮件投递情况监控{D}_国内学生档案.xls"
SUMMARY_LETTER_FILE = "重点业务邮件投递情况监控{D}_国内录取通知书.xls"
DETAIL_FILE = "重点业务邮件投递情况监控明细{D}.xls"
VIOLATION_FILE = "违规投交包裹柜自提点邮件统计表详情{D}.xls"
RESULT_FILE = "投递环节高录通报_{D}.xlsx"

TABLE_STUDENT = "学生档案"
TABLE_LETTER = "录取通知书"
TABLE_DETAIL = "明细"
TABLE_VIOLATION = "违规"
TABLE_KINDS = (TABLE_STUDENT, TABLE_LETTER, TABLE_DETAIL, TABLE_VIOLATION)

# ---------------- 新一代寄递平台接口（HAR：10.4.188.1） ----------------
REPORT_LIST = "/report-web2/a/report/tdgl/keyMailDlvMonitor/list"
REPORT_RESULT = "/report-web2/a/report/tdgl/keyMailDlvMonitor/result"
REPORT_EXPORT = "/report-web2/a/report/tdgl/keyMailDlvMonitor/export"
REPORT_DETAIL_PAGE = "/report-web2/a/report/tdgl/keyMailDlvMonitor/detailedMail"
REPORT_DETAIL_EXPORT = "/report-web2/a/report/tdgl/keyMailDlvMonitor/detailMailExport"

VIOLATION_LIST = "/report-web2/a/report/tdgl/violationpackagemail/list"
VIOLATION_RESULT = "/report-web2/a/report/tdgl/violationpackagemail/result"
VIOLATION_EXPORT = "/report-web2/a/report/tdgl/violationpackagemail/export"
VIOLATION_DETAIL_PAGE = "/report-web2/a/report/tdgl/violationpackagemail/detailedMail"
VIOLATION_DETAIL_EXPORT_FALLBACKS = (
    "/report-web2/a/report/tdgl/violationpackagemail/detailMailExport",
    VIOLATION_EXPORT,
)

# ---------------- 产品/邮件种类（HAR 实测） ----------------
PRODUCT_STUDENT_ITEM = ("112104301600991", "国内学生档案物品")
PRODUCT_STUDENT_FILE = ("112104101600991", "国内学生档案文件")
PRODUCT_LETTER = ("112104102200991", "国内录取通知书文件")

# 学生档案汇总表：国内学生档案物品 + 国内学生档案文件
STUDENT_PRODUCTS = (PRODUCT_STUDENT_ITEM, PRODUCT_STUDENT_FILE)
LETTER_PRODUCTS = (PRODUCT_LETTER,)
# 明细接口产品顺序对齐 HAR：学生档案物品、国内录取通知书文件、学生档案文件
DETAIL_PRODUCTS = (
    PRODUCT_STUDENT_ITEM,
    PRODUCT_LETTER,
    PRODUCT_STUDENT_FILE,
)

# 固定查询字段（HAR 2026-12-15 录制值）
QUERY_BUSINESS_UNIT = "B"
QUERY_ORG_LEVEL = "02"
SUMMARY_STATISTICS_TYPE = "2"   # 行政区划
SUMMARY_STATISTICS_LEVEL = "06" # 按支局/所/网点
DETAIL_STATISTICS_LEVEL = "01"  # 按总部（汇总行，明细一次取全部省份）
VIOLATION_STATISTICS_TYPE = "1" # 机构关系
VIOLATION_STATISTICS_LEVEL = "02"
VIOLATION_SELF_TYPE = "2"       # 自提类型：全部
VIOLATION_IS_DETAIL = "1"

# 单表下载异常重试三次（需求 4.1 异常处理 1）
EXPORT_RETRY_TIMES = 3
EXPORT_FETCH_TIMEOUT = {
    TABLE_STUDENT: 300,
    TABLE_LETTER: 300,
    TABLE_DETAIL: 300,
    TABLE_VIOLATION: 300,
}

# 邮件主题（需求未固定主题，取通报名称 + 数据日）
MAIL_SUBJECT = "运营管理部—投递环节高录通报（{date_cn}）"

# ---------------- 结果文件工作簿 ----------------
SHEET_TOTALS = "总量"
SHEET_DETAIL_ALL = "超24小时明细_全量数据"
SHEET_DETAIL_FILTERED = "超24小时明细_筛选后数据"
SHEET_VIOLATION = "违规投递"
SHEET_NOTICE = "文字"

SHEET_NAMES = (
    SHEET_TOTALS,
    SHEET_DETAIL_ALL,
    SHEET_DETAIL_FILTERED,
    SHEET_VIOLATION,
    SHEET_NOTICE,
)

# 总量 sheet：默认 31 个省份（顺序对齐需求/样例）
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

TOTALS_HEADERS = (
    "省份",
    "通知书_进口量",
    "通知书_妥投量",
    "通知书_未妥投数量",
    "通知书_妥投率",
    "学生档案_进口量",
    "学生档案_妥投量",
    "学生档案_未妥投数量",
    "学生档案_妥投率",
    "合计_进口量",
    "合计_妥投量",
    "合计_未妥投数量",
    "合计_妥投率",
)

DETAIL_HEADERS = (
    "序号",
    "邮件号",
    "产品种类",
    "投递机构板块属性",
    "投递省",
    "投递市",
    "投递机构名称",
    "投递机构代码",
    "未妥投信息反馈时间",
    "未妥投原因",
)

VIOLATION_HEADERS = (
    "省",
    "地市",
    "机构",
    "邮件号",
    "自提点名称",
    "接收时间",
    "投递人员",
    "产品",
)

# sheet3 筛选条件（需求文档内嵌 Excel 筛选截图勾选的未妥投原因）
DETAIL_FILTER_REASONS = frozenset(
    {
        "待收费后在投递存局汇总",
        "等待退回仓库或者发货方存局汇总",
        "寄件人该地址再投汇总",
        "其他",
        "收件人换地址无法联系退回汇总",
        "转营业窗口转窗口投交",
    }
)

TOTAL_ROW_NAMES = frozenset({"合计", "总计", "全国合计"})

# ---------------- 通报文字（对齐需求示例格式，2026-12-16 修改版） ----------------
# 第一部分：总量（sheet1）投递环节
# 第二部分：超24小时明细_筛选后数据（sheet3）投递环节
# 第三部分：违规投递（sheet4）
NOTICE_PART1_TEMPLATE = "投递环节：{total}件（高录{letter}件/学生档案{student}件）"
NOTICE_PROVINCE_HEADING = "突出省份："
NOTICE_ORG_HEADING = "突出机构："
NOTICE_PROVINCE_ITEM = "{name}（{count}件）"
NOTICE_ORG_ITEM = "{name}({count}件)"
NOTICE_TOP_N = 5

NOTICE_VIOLATION_TITLE = "【高考录取通知书、学生档案违规投交包裹柜/自提点通报】"
NOTICE_VIOLATION_LEAD = (
    "    {month}月{day}日，全国高考录取通知书、学生档案违规投交包裹柜/自提点"
    "共计{total}件，违规投递省份：{provinces}。"
)
NOTICE_VIOLATION_LETTER_HEADING = "一、高考录取通知书违规投递机构"
NOTICE_VIOLATION_STUDENT_HEADING = " 二、学生档案违规投递机构"
NOTICE_VIOLATION_KEYWORD_LETTER = "高考录取通知书"
NOTICE_VIOLATION_KEYWORD_STUDENT = "学生档案"
