# -*- coding: utf-8 -*-
"""GN-93 CRM 商企电商行业数据统计（登记册 93-GN）。

一步内网：登录 CRM（FineReport 报表）→ 按报告月查询条件导出表1~表14
「行业客户量收分析（月）」原始 xlsx → 生成十张结果 sheet 的
《行业客户量收 - yyyy年M月.xlsx》→ 内网直发邮件。

URL 里的员工身份参数（staffName/operatorCode/orgLevel/serviceCode/
crmStaffCode/orgId）在登录后从 CRM sessionStorage.USER_INFO 读取。

需求来源：集团公司寄递事业部国内业务部
《商企电商行业数据统计》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

from dataclasses import dataclass

DEMAND = "GN-93"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-93": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "商企电商行业数据统计"
REPORT_TITLE = "行业客户量收分析（月）"

# 月报：仅本期报告月（默认上一个月）
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# FineReport 报表路径
REPORT_PATH = "/WebReport_SD/decision/view/report"
MAIN_REPORTLET = (
    "ps/jd_fbis/202212_yx/008_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt"
)
EXPORT_FLAG = "0"

# 默认查询条件（HAR 实测，需求文档「默认查询条件」：
# 一级机构=全选/集团公司/寄递事业部；专业=特快；其余默认）。
LEVEL_FIXED = "1"
TOP1 = "''"
TOP_1 = "10000"
TOP_2 = "340000"
IS_STATIS_TYPE_1 = "2"
TOTAL_TYPE_1 = "0"
STATISTICAL_UNIT_1 = "1"
STATISTICAL_UNIT_2 = "0"
WITH_THEN_LOWER_1 = "1"
STOCK_INCREASE_1 = "2"
SPEC_TYPE_ID_1 = "01"
PROV_ID_1 = "00003500','00000100"
TEXTEDITOR0 = (
    'PROV_ID+"||"+CITY_ID+"||"+COUNTY_ID+"||"+DOT_ORG_ID+"||"+orgId+'
    '"||"+operatorCode'
)

TOTAL_LEVEL_HEADQUARTER = "1"  # 总部
TOTAL_LEVEL_PROVINCE = "2"  # 省

INDUSTRY_LEVEL1_SQ = "SQ"  # 商企类
INDUSTRY_LEVEL1_DS = "DS"  # 电商类
INDUSTRY_LEVEL1_BOTH = "SQ','DS"

# 行业二级「全选」（FineReport 多选值以单引号+逗号拼接）。
INDUSTRY_LEVEL2_SQ_ALL = "','".join(
    (
        "SQ01",
        "SQ02",
        "SQ03",
        "SQ04",
        "SQ05",
        "SQ07",
        "SQ08",
        "SQ09",
        "SQ10",
        "SQ11",
        "SQ12",
        "SQ13",
        "SQ14",
        "SQ15",
        "SQ16",
        "SQ17",
        "SQ18",
    )
)
INDUSTRY_LEVEL2_DS_ALL = "','".join(
    "DS%02d" % index for index in range(1, 19)
)


@dataclass(frozen=True)
class TableSpec:
    """一张原始表的查询口径（需求文档 3.1.2 表1~表14）。"""

    key: str
    index: int
    cumulative: bool  # False=当月（M月）；True=年累计（1-M月）
    level: str  # DEMAND 表里的「总部」/「省」
    industry: str  # INDUSTRY_LEVEL1_*
    industry2_all: bool  # 行业二级是否「全选」


TABLE_SPECS: tuple[TableSpec, ...] = (
    TableSpec("table1", 1, False, "总部", INDUSTRY_LEVEL1_BOTH, False),
    TableSpec("table2", 2, True, "总部", INDUSTRY_LEVEL1_BOTH, False),
    TableSpec("table3", 3, False, "总部", INDUSTRY_LEVEL1_SQ, True),
    TableSpec("table4", 4, False, "总部", INDUSTRY_LEVEL1_DS, True),
    TableSpec("table5", 5, True, "总部", INDUSTRY_LEVEL1_SQ, True),
    TableSpec("table6", 6, True, "总部", INDUSTRY_LEVEL1_DS, True),
    TableSpec("table7", 7, False, "省", INDUSTRY_LEVEL1_SQ, False),
    TableSpec("table8", 8, False, "省", INDUSTRY_LEVEL1_DS, False),
    TableSpec("table9", 9, True, "省", INDUSTRY_LEVEL1_SQ, False),
    TableSpec("table10", 10, True, "省", INDUSTRY_LEVEL1_DS, False),
    TableSpec("table11", 11, False, "省", INDUSTRY_LEVEL1_SQ, True),
    TableSpec("table12", 12, True, "省", INDUSTRY_LEVEL1_SQ, True),
    TableSpec("table13", 13, False, "省", INDUSTRY_LEVEL1_DS, True),
    TableSpec("table14", 14, True, "省", INDUSTRY_LEVEL1_DS, True),
)
TABLE_KEYS: tuple[str, ...] = tuple(spec.key for spec in TABLE_SPECS)
TABLE_BY_KEY: dict[str, TableSpec] = {
    spec.key: spec for spec in TABLE_SPECS
}
TABLE_COUNT = len(TABLE_SPECS)

# 原始导出文件名（与录制下载文件命名一致；平台原始文件名不改）。
RAW_FILE_TEMPLATE = "行业客户量收分析（月） (表{index}).xlsx"

# 结果文件：行业客户量收 - 2026年11月.xlsx
RESULT_FILE_TEMPLATE = "行业客户量收 - {year}年{month}月.xlsx"

# 结果 sheet 名称（需求文档「结果文件」表）
SHEET_HEADQUARTER_MONTH = "总部{month}月"
SHEET_HEADQUARTER_CUMULATIVE = "总部1-{month}月"
SHEET_SQ_LEVEL1_MONTH = "商企一级行业{month}月"
SHEET_DS_LEVEL1_MONTH = "电商一级行业{month}月"
SHEET_SQ_LEVEL1_CUMULATIVE = "商企一级行业1-{month}月"
SHEET_DS_LEVEL1_CUMULATIVE = "电商一级行业1-{month}月"
SHEET_SQ_LEVEL2_MONTH = "商企二级行业{month}月"
SHEET_SQ_LEVEL2_CUMULATIVE = "商企二级行业1-{month}月"
SHEET_DS_LEVEL2_MONTH = "电商二级行业{month}月"
SHEET_DS_LEVEL2_CUMULATIVE = "电商二级行业1-{month}月"

# 结果 worksheet 组成：
#   直属单表（直接复制原始表）：table7~table14 -> 8 张 sheet；
#   总部汇总（表1+表3+表4 / 表2+表5+表6）：2 张 sheet。
COPY_SHEET_TEMPLATES: dict[str, str] = {
    "table7": SHEET_SQ_LEVEL1_MONTH,
    "table8": SHEET_DS_LEVEL1_MONTH,
    "table9": SHEET_SQ_LEVEL1_CUMULATIVE,
    "table10": SHEET_DS_LEVEL1_CUMULATIVE,
    "table11": SHEET_SQ_LEVEL2_MONTH,
    "table12": SHEET_SQ_LEVEL2_CUMULATIVE,
    "table13": SHEET_DS_LEVEL2_MONTH,
    "table14": SHEET_DS_LEVEL2_CUMULATIVE,
}

# 总部汇总 sheet 的原始表来源
HEADQUARTER_SHEET_SOURCES: dict[str, tuple[str, str, str, str]] = {
    "month": ("table1", "table3", "table4", SHEET_HEADQUARTER_MONTH),
    "cumulative": (
        "table2",
        "table5",
        "table6",
        SHEET_HEADQUARTER_CUMULATIVE,
    ),
}

# 单个表下载异常后重试次数（需求 4.1：尝试三次）
EXPORT_RETRY_TIMES = 3
PAGE_LOAD_TIMEOUT_SEC = 180
EXPORT_TIMEOUT_SEC = 300
POLL_INTERVAL_SEC = 0.5
RETRY_PAUSE_SEC = 2.0

# 结果 workbook 中需要隐藏的列（需求：只保留总计部分，占比部分隐藏，
# 重量(kg)列隐藏）。构建时按表头自动识别，这里保留兜底列定义。
RATIO_HEADER_TEXT = "占比"
WEIGHT_HEADER_TEXT = "重量(kg)"

MAIL_SUBJECT = "【商企电商行业数据统计 {period}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据周期 {period} 的商企电商行业数据统计已自动完成，请查收附件。\n"
    "结果文件：{file_name}\n\n"
    "附件为 CRM 报表「{report_title}」原始数据整理生成的结果文件，"
    "共 10 张 sheet。"
)

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
