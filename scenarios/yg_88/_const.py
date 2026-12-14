# -*- coding: utf-8 -*-
"""YG-88 拼多多平台出库缺失邮件提取及通报（登记册 88-YG）。

一步内网：登录新一代寄递平台 → 按统计周期导出「自提点取件异常情况监控表（含包裹柜）」
按省 / 按地市 / 按机构三张原始数据表 → 生成通报文字 → 内网直发邮件。

需求来源：运营管理部《拼多多平台出库缺失邮件提取及通报场景业务需求书》（2026-11）。
"""
from __future__ import annotations

DEMAND = "YG-88"
ENTRY_NAMES = ("intranet",)

# 一步入口：下载 + 通报文字 + 直发邮件（无外网、无摆渡）
STEP_CODES: dict[str, str] = {
    "YG-88": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})

SCENE_NAME = "拼多多平台出库缺失邮件提取及通报"
REPORT_TITLE = "自提点取件异常情况监控表（含包裹柜）"

# 报表接口（录制 HAR：10.4.188.14 / 10.4.188.1 同源，统一走 const.SERVER_BASE）
REPORT_LIST = "/report-web2/a/report/tdgl/selfraisedexception/list"
REPORT_RESULT = "/report-web2/a/report/tdgl/selfraisedexception/result"
REPORT_EXPORT = "/report-web2/a/report/tdgl/selfraisedexception/export"

# 统计层级：显示名 → 平台码值（HAR 实测 03/04/06）
STATISTICS_LEVELS: tuple[tuple[str, str], ...] = (
    ("省份", "03"),
    ("地市", "04"),
    ("机构", "06"),
)

# 文件名：自提点取件异常情况监控表（含包裹柜）yyyyMMdd_按省份.xls（需求 3.1.2 数据表 1/2/3）
TABLE_NAME_TEMPLATE = "%s%s_按%s.xls"
TABLE_SUFFIXES = ("省份", "地市", "机构")
NOTICE_FILE_NAME = "通报文字.txt"
# 邮件主题（需求未固定主题，取通报名 + 数据日）
MAIL_SUBJECT = "运营管理部—拼多多平台超5天未出库邮件量（{date_cn}）"
# 运行异常预警（需求 4.1 异常处理 2/3：页面元素整体异常 / 整体运行异常 → 发邮件给业务）
ALERT_SUBJECT = "【YG-88】拼多多平台出库缺失通报运行异常预警（{data_date}）"
ALERT_BODY = (
    "数据日 {data_date} 的「拼多多平台出库缺失邮件提取及通报」运行异常，需人工介入。\n\n"
    "异常类型：{error_type}\n"
    "异常信息：{detail}\n"
)

# ---------------- 查询条件（需求 3.1.2「原始数据下载及处理」） ----------------
QUERY_ECONOMY_NO = "PINDUODUO"          # 渠道 = 拼多多
QUERY_MAILS_PRODUCT_CODES = ("1", "6", "2", "5", "7")  # 快递包裹/即日达/特快专递/标快/电商标快
QUERY_STATISTICS_TYPE = "2"
QUERY_XTLY = "1"                        # 系统来源 = 邮政快递
QUERY_ORG_LEVEL = "02"
QUERY_IS_DATE = "0"                     # 是否按日期 = 否
QUERY_IS_SHOW_ZTDPP = "0"               # 是否展示自提点品牌 = 否
QUERY_IS_SELF_TYPE = "2"                # 自提类型 = 全部
QUERY_REPORT_TYPE = "1"

# 导出接口的 count 字段：HAR 录制值随层级变化（省 31 / 市 364 / 机构 38311），
# 页面 HTML 与录制里都取不到稳定的来源，统一给一个足够大的上界，避免导出被截断。
EXPORT_ROW_COUNT = "1000000"

# 单表下载异常需尝试三次（需求 4.1 异常处理 1）
EXPORT_RETRY_TIMES = 3
# 机构表数据量大（录制实测 ~15MB），超时单独放宽
EXPORT_FETCH_TIMEOUT = {"省份": 180, "地市": 300, "机构": 900}

# ---------------- 日期口径 ----------------
# 数据日 = 运行日：文件名里的 yyyyMMdd 即「当日日期」（需求 3.1.2），
# 落盘 {基础路径}/YG-88/{数据日}/，补数按数据日滚动，重跑同一数据日幂等。
DEFAULT_OFFSET_DAYS = 0
# 统计结束日期 = 数据日 − 7；统计起始日期 = 统计结束日期 − 29（共 30 天，需求查询条件表）
STAT_END_OFFSET_DAYS = 7
STAT_WINDOW_DAYS = 30
BACKFILL_LOOKBACK_DAYS = 10

# ---------------- 通报口径 ----------------
# 合计：按数据表 1（按省份）「至今未取(30天内)_未取量」合计列（需求通报规则 1）。
TOTAL_COLUMN = "至今未取(30天内)_未取量"
# 排名：需求写作「分时段统计-24小时以上(不含7天)」；报表实际列名为分档「超N小时_未取量」，
# 与标题「超5天未出库」对应的一档是 5 天 = 120 小时，故取 120 小时档。
RANK_COLUMN = "超120小时_未取量"
# 排名列候选：报表改版后若高档位列改名/缺失，按此顺序取第一个存在的列
RANK_COLUMN_FALLBACKS = (
    "超120小时_未取量",
    "超96小时_未取量",
    "超240小时_未取量",
)
# 取前 N 名（需求：省份 10、地市 11、机构 9）
RANK_LIMITS: dict[str, int] = {"省份": 10, "地市": 11, "机构": 9}

# 表头定位与取值列的候选名（平台改版时按顺序匹配第一个存在的列）
HEADER_ROW_KEYS = ("省公司名称", "省公司编号", "地市名称", "机构名称")
NAME_COLUMN_CANDIDATES: dict[str, tuple[str, ...]] = {
    "省份": ("省公司名称", "省份", "省分公司"),
    "地市": ("地市名称", "地市", "地市公司名称"),
    "机构": ("机构名称", "机构", "支局所名称"),
}
PROVINCE_COLUMN_CANDIDATES = ("省公司名称", "省分公司名称", "省份")
TOTAL_ROW_NAMES = ("合计", "总计", "全国合计")

# ---------------- 通报文字模板（对齐《通报文字样式.docx》） ----------------
NOTICE_INDENT = "       "  # 样式文档正文行 7 个半角空格缩进
NOTICE_TITLE = "【运营管理部—拼多多平台超5天未出库邮件量】"
NOTICE_TOTAL = "截至{date_cn}，拼多多平台超5天未出库邮件量共计{total}件。"
NOTICE_RANK = "❗❗❗超5天未出库突出{label}：{items}"
NOTICE_TAIL = (
    "请广东、江苏、浙江、福建、河北、江西、山东、广西、吉林、辽宁等省终端管理组"
    "督导问题机构做好甩点邮件监控，加强现场巡点，沟通收件人及时取件，"
    "针对已出库邮件做好出库扫描。"
)

SIDE_BY_NUM: dict[int, str] = {}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
