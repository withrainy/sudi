# -*- coding: utf-8 -*-
"""YG-90 投递逾限率报表自动取数（登记册 90-YG）。

两个入口：
- ``t1``：每周二 11:00 取 T-1 数据；
- ``t2``：每周二 8:30 取 T-2 数据。

两者逻辑一致：登录新一代寄递平台 → 按省 / 地市 / 机构导出三张
「分环节逾限率投递」原始表 → 在每张表最后追加「超24小时特快逾限率」
→ 生成两段通报文字（特快投递逾限率 / 超24小时特快投递逾限率）
→ 内网直发邮件。

需求来源：集团公司寄递事业部运营管理部《投递逾限率报表自动取数需求书》
（2026-11，文档日期 2026-11-20/24）。
"""
from __future__ import annotations

DEMAND = "YG-90"
ENTRY_NAMES = ("t1", "t2")

# 两个入口都走同一条内网流程；步骤码保留 T-1/T-2 两种写法，便于壳侧选择。
STEP_CODES: dict[str, str] = {
    # 壳侧直接填需求号时走自动入口：按手工数据日期判断 T-1 / T-2，
    # 留空则按运行时间（11:00 前 = T-2，11:00 起 = T-1）。
    "YG-90": "auto",
    "YG-90-T1": "t1",
    "YG-90-T2": "t2",
    "YG-90-T-1": "t1",
    "YG-90-T-2": "t2",
}

# 兼容 runner 的「YG-90-1 / YG-90-2」兜底解析。
SIDE_BY_NUM: dict[int, str] = {1: "t1", 2: "t2"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


NEEDS_BROWSER_ENTRIES = frozenset({"auto", "t1", "t2"})

SCENE_NAME = "投递逾限率报表自动取数"

# 周调度：每周二出数（t1 11:00 / t2 8:30）。数据日 = 周二 - 偏移。
WEEKDAY_TUESDAY = 1  # datetime.weekday(): Mon=0 … Tue=1
WEEKDAY_CN = "一二三四五六日"


def normalize_entry(entry: str) -> str:
    """入口归一：t1 / t-1 / T1 / t_1 等统一成 t1、t2。无法识别返回空串。"""
    text = (entry or "").strip().lower().replace("_", "-")
    if text in ("t1", "t-1", "1", "-1"):
        return "t1"
    if text in ("t2", "t-2", "2", "-2"):
        return "t2"
    return ""

# 数据日相对运行日的偏移：t1 = 运行日 - 1，t2 = 运行日 - 2。
ENTRY_OFFSET_DAYS: dict[str, int] = {"t1": 1, "t2": 2}
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

# 文件名中的 (t-1) / (t-2) 标识。
ENTRY_FILE_LABEL: dict[str, str] = {"t1": "t-1", "t2": "t-2"}

# 需求 3.1.2 / 3.2.2 数据表名：
#   分环节逾限率投递（t-1）_yyyyMMdd_按省份.xls
# 样例文件实际以「分环节逾限投递」落盘，读取历史底表时两种标题都兼容。
REPORT_TITLE = "分环节逾限率投递"
LEGACY_REPORT_TITLES = ("分环节逾限投递",)
TABLE_NAME_TEMPLATE = "%s（%s）_%s_按%s%s"
TABLE_SUFFIXES = ("省份", "地市", "机构")
RAW_EXT = ".xls"
PROCESSED_EXT = ".xlsx"
NOTICE_FILE_NAME = "通报文字.txt"

# ---------------- 新一代寄递平台接口（HAR：10.4.188.1） ----------------
REPORT_PAGE = "/timelimit-web/a/timelimit/tlmpartoverlimitratetd/tolist"
REPORT_LIST = "/timelimit-web/a/timelimit/tlmpartoverlimitratetd/findList"
REPORT_EXPORT = "/timelimit-web/a/timelimit/tlmpartoverlimitratetd/exportList"

# 展示层级 → 平台 orgLevel（HAR 实测 1/2/4）
STATISTICS_LEVELS: tuple[tuple[str, str], ...] = (
    ("省份", "1"),
    ("地市", "2"),
    ("机构", "4"),
)

# 查询条件（需求 3.1.2 筛选条件表 + HAR 2026-12-13 录制值）
QUERY_IS_PROJECT = "0"          # 查询方式：按责任
QUERY_PROJECT_ID = ""
QUERY_BASE_PRODUCT_CODE = "11210,11610,11510,11111"
QUERY_SPECIAL_PRODUCT_CODE = ""
QUERY_MAIL_CLASS = "0,1,2"
QUERY_FREQ_CODE = "1,2,3,4"
QUERY_DLV_SERVICE_SCOPE = "A,B,C,D,Z"
QUERY_STATS_CYCLE = "d"
QUERY_IS_PDD = "0"
QUERY_ISSUE_FLAG = "1"
QUERY_DLV_TYPE = "SWTT"         # 投递类型：客户原因妥投
QUERY_OVER_TIME_TYPE = ""
QUERY_HOUR_QTY = ""

# 单表下载异常重试三次（需求 4.1 异常处理 1）
EXPORT_RETRY_TIMES = 3
# 机构表数据量大，超时单独放宽
EXPORT_FETCH_TIMEOUT = {"省份": 180, "地市": 300, "机构": 900}

# ---------------- 报表加工 / 通报口径 ----------------
OVER24_COLUMN = "超24小时特快逾限率"
RATE_COLUMN = "逾限率"
TOTAL_ROW_NAMES = ("合计", "总计", "全国合计")
NAME_COLUMN_CANDIDATES: dict[str, tuple[str, ...]] = {
    "省份": ("省份", "省"),
    "地市": ("地市", "市"),
    "机构": ("机构",),
}
PROVINCE_COLUMN_CANDIDATES = ("省", "省份", "省公司名称")
CITY_COLUMN_CANDIDATES = ("地市", "市")
SUBHEADER_KEYS = (
    "合计",
    "0-24小时逾限",
    "24-48小时逾限",
    "48-72小时逾限",
    "72小时以上",
    OVER24_COLUMN,
)
OVER24_48_CANDIDATES = ("24-48小时逾限",)
OVER24_72_CANDIDATES = ("48-72小时逾限",)
OVER24_72PLUS_CANDIDATES = ("72小时以上",)
RANK_LIMIT = 10
# 客户确认：通报「后十名地市」时剔除含「邮区」的平台处理中心行。
CITY_RANK_EXCLUDE_KEYWORDS = ("邮区",)

# 邮件标题（需求未固定主题，取业务名 + 数据日）。
MAIL_SUBJECT = "运营管理部—特快投递逾限率通报（{date_cn}）"

# ---------------- 通报文字模板（对齐需求书示例） ----------------
NOTICE_TITLE_NORMAL = "【特快投递率情况通报】"
NOTICE_TITLE_OVER24 = "【超24小时特快投递率情况通报】"
NOTICE_LEAD_TEMPLATE = "⚠⚠⚠{date_cn}，全国{label}{rate:.2f}%{change}。"
NOTICE_NORMAL_LABEL = "特快投递逾限率"
NOTICE_OVER24_LABEL = "特快超24小时特快投递逾限率"
NOTICE_CHANGE_UP = "，环比昨日上升{diff:.2f}个百分点"
NOTICE_CHANGE_DOWN = "，环比昨日下降{diff:.2f}个百分点"
NOTICE_CHANGE_FLAT = "，环比昨日持平"
NOTICE_CHANGE_MISSING = "，环比昨日暂无可比数据"
NOTICE_RANK_HEADING = "❗❗❗后十名{label}："
NOTICE_RANK_EMPTY = "无。"
NOTICE_RANK_ITEM = "{name}{rate:.2f}%"
