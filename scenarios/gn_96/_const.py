# -*- coding: utf-8 -*-
"""GN-96（登记册 478-GN）国内业务客户变动情况监控 —— GN96-1（CRM 客户明细表下载）。

GN96-1 =「CRM 客户明细表下载」：

* 登录 CRM（FineReport 报表），按报告月导出
  《寄递业务协议客户交寄情况表（月）》6 类 ×（当月 + 去年同期）= 12 张原始 xlsx；
* 按报告月导出
  《客户收入趋势分析（月）》6 类 ×（当月 + 去年同期）= 12 张原始 xlsx；
* 文件落盘到需求指定目录，完成后只发提醒邮件，**不附带下载文件**。

URL 里的人员身份参数（staffName / operatorCode / orgLevel / serviceCode /
crmStaffCode / orgId 及其大写形式）在登录后从 CRM sessionStorage.USER_INFO 读取。

按业务要求：
* 「异常邮件预警」（需求 4.1）忽略，不实现预警邮件；
* GN96-2「边际贡献客户明细报表」的常量在 ``_margin_const.py``。
"""
from __future__ import annotations

from dataclasses import dataclass

DEMAND = "GN-96"
ENTRY_NAMES = ("intranet", "margin")

STEP_CODES: dict[str, str] = {
    "GN-96": "intranet",
    # GN96 拆成 -1（CRM 客户明细表下载）与 -2（边际贡献客户明细报表）；
    # 两个部分各自显式登记，便于壳侧直接传对应步骤码。
    "GN-96-1": "intranet",
    "GN-96-2": "margin",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet", "margin"})
SCENE_NAME = "CRM客户明细表下载"

# 月报：仅本期报告月（默认上一个月）
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# FineReport 报表路径（与录制一致）
REPORT_PATH = "/WebReport_SD/decision/view/report"

# 寄递业务协议客户交寄情况表（月）：主表（省汇总，用于进入明细）
AGREE_MAIN_REPORTLET = (
    "ps/jd/202309_yx/15_ST_CNPS_AGREE_CUST_CONSIGN_INFO_YYYYMM_1.cpt"
)
# 明细表（网点，汇总级别 4）：录制中 tab 跳转后的 viewlet（双重 URL 编码）
AGREE_DETAIL_VIEWLET_ENCODED = (
    "%252Fps%252Fjd%252F202309_yx%252F"
    "15_ST_CNPS_AGREE_CUST_CONSIGN_INFO_YYYYMM_2.cpt"
)

# 客户收入趋势分析（月）
TREND_REPORTLET = (
    "ps/jd/202309_yx/10_ST_CNPS_CUST_INCOME_TREND_DTL_ANALY_YYYYMM_1.cpt"
)

REPORT_TITLE_AGREE = "寄递业务协议客户交寄情况表"
REPORT_TITLE_TREND = "客户收入趋势分析（月）"

# 需求指定落盘目录（相对「基础文件夹路径」）
OUTPUT_ROOT_PARTS = ("RPA", "CRM客户明细表")
AGREE_DIR_NAME = "寄递业务协议客户交寄情况表"
TREND_DIR_NAME = "客户收入趋势分析表下载"

# 需求文件名（样例：寄递业务协议客户交寄情况表_快包_202611）
AGREE_FILE_TEMPLATE = "寄递业务协议客户交寄情况表_{label}_{yyyymm}.xlsx"
TREND_FILE_TEMPLATE = "客户收入趋势分析表_{label}_{yyyymm}.xlsx"

EXPORT_FLAG = "0"
TOP_1 = "1000000"

# ---- 寄递业务协议客户交寄情况表 查询口径 ----
# 汇总类型 0=按区划；汇总级别 1=省（主表） / 4=网点（明细）；量收统计单位 0=个
TOTAL_TYPE_ZONE = "0"
AGREE_MAIN_TOTAL_LEVEL = "1"  # 省
AGREE_DETAIL_TOTAL_LEVEL = "4"  # 网点
AGREE_STAT_UNIT = "0"  # 个
AGREE_MAIN_TOP_1 = "1000000"

# ---- 客户收入趋势分析（月） 查询口径 ----
# 汇总级别 1=省；量收统计单位 1=万；客户数统计单位 0=个
TREND_TOTAL_LEVEL = "1"  # 省
TREND_STAT_UNIT_AMOUNT = "1"  # 万
TREND_STAT_UNIT_CUSTOMER = "0"  # 个
CUST_LEVEL_LEGAL = "1"  # 法定客户
STOCK_INCREASE_ALL = "2"  # 全部
TREND_TOP_1 = "1000000"
# 趋势报表「统计日期2」的默认起始月（录制默认 2023-01）
TREND_RANGE_START = "2023-01"

# 一级机构：全选（集团公司 + 寄递事业部），多选值以单引号+逗号拼接
PROV_ID_1 = "00000100','00003500"

# 专业编码：02=快包；01=特快
SPEC_TYPE_KUAIBAO = "02"
SPEC_TYPE_TEKUAI = "01"
SPEC_TYPE_LABELS: dict[str, str] = {
    SPEC_TYPE_KUAIBAO: "快包",
    SPEC_TYPE_TEKUAI: "特快",
}

# 特快产品四级（一~三级全选时的固定上级）
PRODUCT_1ST = "CP"
PRODUCT_2ND = "CP07-P"
PRODUCT_3RD = "CP0701-P"


@dataclass(frozen=True)
class CategorySpec:
    """一张业务表（专业 / 产品层级）口径。"""

    code: str
    label: str
    spec_type_id: str
    product_label: str = ""
    product_4th: str = ""


# 需求表1~表6（当月）：快包、特快、特快专递汇总、标准快递、电商标快、即日专递
CATEGORY_SPECS: tuple[CategorySpec, ...] = (
    CategorySpec("kuaibao", "快包", SPEC_TYPE_KUAIBAO),
    CategorySpec("tekuai", "特快", SPEC_TYPE_TEKUAI),
    CategorySpec(
        "tekuai_zongji",
        "特快专递汇总",
        SPEC_TYPE_TEKUAI,
        "特快专递汇总",
        "CP070101-P",
    ),
    CategorySpec(
        "biaozhun",
        "标准快递",
        SPEC_TYPE_TEKUAI,
        "标准快递",
        "CP070103",
    ),
    CategorySpec(
        "dianshang",
        "电商标快",
        SPEC_TYPE_TEKUAI,
        "电商标快",
        "CP070104",
    ),
    CategorySpec(
        "jiri",
        "即日专递",
        SPEC_TYPE_TEKUAI,
        "即日专递",
        "CP070105",
    ),
)
CATEGORY_BY_CODE: dict[str, CategorySpec] = {
    item.code: item for item in CATEGORY_SPECS
}


@dataclass(frozen=True)
class TableSpec:
    """一张待导出的原始表（含当月/去年同期、所属报表）。"""

    family: str  # "agree"（协议客户交寄） / "trend"（收入趋势）
    index: int  # 该报表内表序号 1..12
    key: str
    category: CategorySpec
    year_offset: int  # 0=报告月；-1=去年同期

    @property
    def is_yoy(self) -> bool:
        return self.year_offset < 0


def _build_specs(family: str, prefix: str) -> tuple[TableSpec, ...]:
    specs: list[TableSpec] = []
    for offset, suffix in ((0, ""), (-1, "_yoy")):
        for position, category in enumerate(CATEGORY_SPECS, start=1):
            index = position + (0 if offset == 0 else len(CATEGORY_SPECS))
            specs.append(
                TableSpec(
                    family=family,
                    index=index,
                    key="%s%02d%s" % (prefix, index, suffix),
                    category=category,
                    year_offset=offset,
                )
            )
    return tuple(specs)


AGREE_SPECS: tuple[TableSpec, ...] = _build_specs("agree", "agree")
TREND_SPECS: tuple[TableSpec, ...] = _build_specs("trend", "trend")
TABLE_SPECS: tuple[TableSpec, ...] = AGREE_SPECS + TREND_SPECS
AGREE_TABLE_COUNT = len(AGREE_SPECS)
TREND_TABLE_COUNT = len(TREND_SPECS)
TABLE_COUNT = len(TABLE_SPECS)
TABLE_BY_KEY: dict[str, TableSpec] = {
    spec.key: spec for spec in TABLE_SPECS
}

# 单个表下载异常后重试次数（需求 4.1：尝试三次）
EXPORT_RETRY_TIMES = 3
# 查询等待超时：点击「查询」等待按钮就绪、等待报表查询结果就绪均为 5 分钟
PAGE_LOAD_TIMEOUT_SEC = 300
EXPORT_TIMEOUT_SEC = 600
POLL_INTERVAL_SEC = 0.5
RETRY_PAUSE_SEC = 2.0

MAIL_SUBJECT = "【CRM客户明细表下载 {period}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据周期 {period} 的 CRM 客户明细表已下载完成，共 {total} 个文件。\n"
    "因文件较大，本邮件仅发送提醒，不附带文件；请到以下本地路径查看：\n\n"
    "【寄递业务协议客户交寄情况表】{agree_count} 个文件\n"
    "路径：{agree_dir}\n"
    "{agree_lines}\n\n"
    "【客户收入趋势分析表】{trend_count} 个文件\n"
    "路径：{trend_dir}\n"
    "{trend_lines}\n\n"
    "以上文件均为 CRM 报表原样导出，未做二次加工。"
)

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
    2: "margin",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)
