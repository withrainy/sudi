# -*- coding: utf-8 -*-
"""GN-38 快递包裹质效通报处理（登记册 -GN38）。

每月 6 号登录寄递资费管理平台，进入「边际贡献查询」下载新量收机构分析数据：

* 优先下载「国内事后分析(新)-实际结算 → 机构分析表 → 新量收-普通查询」
  表1~表4；若事后分析查询不到数据，则自动切换到
  「国内事中分析(新)-预结算 → 机构分析报表 → 新量收-普通查询」下载；
* 四张原始表按需求文件名落盘，并合并为一张多 sheet 工作簿（表5）；
* 原始数据通过邮件发送至指定外网邮箱。

按业务要求忽略需求 4.1 的异常邮件预警；单表下载异常重试三次。
"""
from __future__ import annotations

from dataclasses import dataclass

DEMAND = "GN-38"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-38": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "快递包裹质效通报处理"

# 月报：本期报告月（默认上一个月）
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# ---------------- 平台菜单 / 报表 ----------------
MODE_POST = "post"
MODE_MID = "mid"
MODE_ORDER = (MODE_POST, MODE_MID)
MODE_LABELS = {
    MODE_POST: "事后分析",
    MODE_MID: "事中分析",
}

# portal 菜单 ID：事后 584、事中 45
MODE_MENU_IDS = {
    MODE_POST: 584,
    MODE_MID: 45,
}

# RPT 报表 ID（页面隐藏域 rptId）
MODE_RPT_IDS = {
    MODE_POST: "3419",
    MODE_MID: "3435",
}

# 报表接口路径
RPT_HEADER_PATH = "/rptweb/rptTools/showRpt/resetRptHeader"
RPT_QUERY_PATH = "/rptweb/rptTools/showRpt/queryRptInfo"
RPT_EXPORT_PATH = "/rptweb/rptTools/showRpt/downLoadExcel"
RPT_SEARCH_PATH = (
    "/rptweb/rptTools/treeData/searchTree/"
    "{rpt_id}/productCode/undefined/undefined/{term}"
)

# ---------------- 查询条件 ----------------
# 机构：业务区划全选后勾掉「集邮总公司」
PROVINCE_LIST: tuple[tuple[str, str], ...] = (
    ("110000", "北京市"),
    ("120000", "天津市"),
    ("130000", "河北省"),
    ("140000", "山西省"),
    ("150000", "内蒙古自治区"),
    ("210000", "辽宁省"),
    ("220000", "吉林省"),
    ("230000", "黑龙江省"),
    ("310000", "上海市"),
    ("320000", "江苏省"),
    ("330000", "浙江省"),
    ("340000", "安徽省"),
    ("350000", "福建省"),
    ("360000", "江西省"),
    ("370000", "山东省"),
    ("410000", "河南省"),
    ("420000", "湖北省"),
    ("430000", "湖南省"),
    ("440000", "广东省"),
    ("450000", "广西壮族自治区"),
    ("460000", "海南省"),
    ("500000", "重庆市"),
    ("510000", "四川省"),
    ("520000", "贵州省"),
    ("530000", "云南省"),
    ("540000", "西藏自治区"),
    ("610000", "陕西省"),
    ("620000", "甘肃省"),
    ("630000", "青海省"),
    ("640000", "宁夏回族自治区"),
    ("650000", "新疆维吾尔自治区"),
)
PROVINCE_CODES = tuple(code for code, _name in PROVINCE_LIST)
PROVINCE_NAMES = tuple(name for _code, name in PROVINCE_LIST)

FORMAT_TYPE_GE = "##"  # 个计

# ---------------- 产品种类（表1~表4） ----------------
PRODUCT_KUAIBAO = ("CP070102",)
PRODUCT_DIANSHANG = ("CP070104",)
# 特快专递汇总、即日专递、标准快递
PRODUCT_TEKUAI = ("CP070101-P", "CP070105", "CP070103")
# 剔除数据：在搜索框分别输入以下关键字，分别选择搜索到的所有匹配
PRODUCT_SEARCH_TERMS = (
    "EMS集运专线",
    "拼多多退换货物品",
    "菜鸟裹裹上门取件物品",
    "抖音退换货上门取件物品",
)


@dataclass(frozen=True)
class TableSpec:
    """一张待导出的原始表。"""

    key: str
    index: int
    label: str
    display_name: str
    product_codes: tuple[str, ...] = ()
    search_terms: tuple[str, ...] = ()


TABLE_SPECS: tuple[TableSpec, ...] = (
    TableSpec(
        key="kuaibao",
        index=1,
        label="快递包裹",
        display_name="快递包裹",
        product_codes=PRODUCT_KUAIBAO,
    ),
    TableSpec(
        key="dianshang",
        index=2,
        label="电商标快",
        display_name="电商标快",
        product_codes=PRODUCT_DIANSHANG,
    ),
    TableSpec(
        key="tekuai",
        index=3,
        label="特快",
        display_name="特快专递汇总,即日专递,标准快递",
        product_codes=PRODUCT_TEKUAI,
    ),
    TableSpec(
        key="tichu",
        index=4,
        label="剔除数据",
        display_name="剔除数据",
        search_terms=PRODUCT_SEARCH_TERMS,
    ),
)
TABLE_BY_KEY: dict[str, TableSpec] = {
    spec.key: spec for spec in TABLE_SPECS
}
TABLE_COUNT = len(TABLE_SPECS)

# 需求文件名：新量收_机构分析报表_快递包裹_yyyyMM.xlsx
RAW_FILE_TEMPLATE = {
    MODE_POST: "新量收_机构分析报表_{label}_{yyyymm}.xlsx",
    MODE_MID: "新量收_事中_机构分析报表_{label}_{yyyymm}.xlsx",
}
# 表5：四表合并
MERGED_FILE_NAME = {
    MODE_POST: "新量收_机构量收分析表.xlsx",
    MODE_MID: "新量收_事中_机构量收分析表.xlsx",
}

# 源标识（记录本次走事后还是事中）与幂等标记
MODE_MARKER_NAME = "source_mode.txt"
READY_FLAG_NAME = "ready.flag"
DOWNLOADED_FLAG_NAME = "downloaded.flag"
PROCESSED_FLAG_NAME = "processed.flag"

# 单表异常重试次数与超时
EXPORT_RETRY_TIMES = 3
RETRY_PAUSE_SEC = 2.0
POLL_INTERVAL_SEC = 0.5
PAGE_READY_TIMEOUT_SEC = 180
QUERY_TIMEOUT_SEC = 300
EXPORT_TIMEOUT_SEC = 600

# ---------------- 邮件 ----------------
MAIL_SUBJECT = "【快递包裹质效通报处理 {period}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据周期 {period} 的快递包裹质效通报数据已自动下载完成（数据来源：{mode_label}），请查收附件：\n"
    "{attachment_lines}\n\n"
    "附件包含 {mode_label} 原始数据表（表1~表4）及四表合并文件《{merged_name}》，"
    "均为资费管理平台原样导出数据，未经二次加工。"
)

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}

BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


def quote_codes(codes) -> str:
    """把编码列表拼成平台隐藏域需要的单引号逗号串。"""
    items = []
    for code in codes or ():
        text = str(code or "").strip()
        if text:
            items.append("'%s'" % text)
    return ",".join(items)


ORG_HIDDEN_VALUE = quote_codes(PROVINCE_CODES)
ORG_DISPLAY_VALUE = ",".join(PROVINCE_NAMES)


def product_hidden_value(spec: TableSpec, codes=None) -> str:
    """产品隐藏域值：固定口径直接取 product_codes；剔除数据取搜索结果。"""
    selected = tuple(codes or ()) or spec.product_codes
    return quote_codes(selected)
