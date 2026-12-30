# -*- coding: utf-8 -*-
"""GN-96-2 边际贡献客户明细报表（寄递资费管理平台 / 客户损益服务）。

每月登录寄递资费管理平台 → 边际贡献查询 → 事后分析（实际结算）→
「经营分析-客户明细报表-普通查询」(rptId=643) → 离线下载：

* 单项业务 5 类 ×（当月 + 去年同期）= 10 张；
* 合并汇总 ×（当月 + 去年同期）= 2 张；
* 共 12 张，落盘到 ``RPA/CRM客户明细表/边际贡献客户明细报表``，
  完成后仅发送提醒邮件，不实际发送文件。

离线下载：平台用 ``aliasRptName`` 指定任务名，列表中实际文件名形如
``{aliasRptName}_{userId}_{时间戳}.xlsx``。定期执行时先查列表中是否存在
同名任务：状态「已下载」→ 点击下载；不存在可用任务 → 重新触发离线下载。

按业务要求：需求 4.1 的异常邮件预警忽略；单表异常重试三次。
"""
from __future__ import annotations

from dataclasses import dataclass

DEMAND = "GN-96"
ENTRY_MARGIN = "margin"
STEP_CODE_MARGIN = "GN-96-2"

SCENE_NAME = "边际贡献客户明细报表"

# 需求指定落盘目录：相对「基础文件夹路径」/RPA/CRM客户明细表
MARGIN_DIR_NAME = "边际贡献客户明细报表"

# ---------------- 寄递资费管理平台（客户损益服务） ----------------
PORTAL_MENU_ID = 3
# 「事后分析（实际结算）— 客户明细报表」
MARGIN_MENU_ID = 119
POSTAGE_RECORD_PATH = "/ems-postage-app/menu/addPostageRecord/{menu_id}"

# RPT 报表页（录制隐藏域）
DEFAULT_RPT_ID = "643"
DEFAULT_ITEM_CODE = "zfgl"
RPT_READY_ORG_CODE = "00000100,00003500"

# 报表接口：离线下载触发（在 10.3.51.209:8002 报表页同源调用）
OFFLINE_TRIGGER_PATH = "/rptweb/rptTools/showRpt/offLineDownLoad"

# 离线下载列表 / 下载（10.3.51.208:8002，pcsChild）
OFFLINE_BASE = "http://10.3.51.208:8002"
OFFLINE_HOST = "10.3.51.208:8002"
OFFLINE_TASK_LIST_PATH = "/pcsChild/task/list"
OFFLINE_TASK_DOWNLOAD_PATH = "/pcsChild/task/download"

OFFLINE_STATUS_READY = "已下载"
OFFLINE_STATUS_RUNNING = "下载中"
OFFLINE_STATUS_FAILED = "下载失败"
OFFLINE_PENDING_STATUSES = (
    "下载中",
    "未下载",
    "等待下载",
    "排队中",
    "处理中",
    "生成中",
)

# ---------------- 产品种类（需求表1~表12） ----------------
@dataclass(frozen=True)
class ProductDef:
    name: str
    code: str


PRODUCT_TEKUAI = ProductDef("国内特快专递", "51")
PRODUCT_KUAIBAO = ProductDef("快递包裹", "58")
PRODUCT_JIRI = ProductDef("国内即日专递", "62")
PRODUCT_BIAOZHUN = ProductDef("国内标准快递", "63")
PRODUCT_DIANSHANG = ProductDef("国内电商标快", "64")

# 表1~表5 / 表6~表10 的顺序
SINGLE_PRODUCTS: tuple[ProductDef, ...] = (
    PRODUCT_TEKUAI,
    PRODUCT_KUAIBAO,
    PRODUCT_JIRI,
    PRODUCT_BIAOZHUN,
    PRODUCT_DIANSHANG,
)

# 合并汇总（表11/表12）：国内特快专递、国内即日专递、国内标准快递、国内电商标快
# 注意：录制口径不含「快递包裹」（58）。
COMBINED_CODES: tuple[str, ...] = ("51", "62", "63", "64")
COMBINED_DISPLAY = "国内特快专递,国内即日专递,国内标准快递,国内电商标快"


@dataclass(frozen=True)
class MarginTableSpec:
    """一张 GN96-2 原始表的口径。"""

    key: str
    index: int  # 需求表序号 1..12
    file_label: str  # 文件名中「单项业务_xxx」/「合并汇总」
    product_name: str  # 页面「产品种类」显示值（合并为逗号拼接）
    product_codes: tuple[str, ...]
    year_offset: int  # 0=报告月；-1=去年同期

    @property
    def is_yoy(self) -> bool:
        return self.year_offset < 0

    @property
    def is_combined(self) -> bool:
        return self.file_label == "合并汇总"


def _build_margin_specs() -> tuple[MarginTableSpec, ...]:
    specs: list[MarginTableSpec] = []
    keys = (
        "express",
        "parcel",
        "jiri",
        "standard",
        "ecommerce",
    )
    for position, product in enumerate(SINGLE_PRODUCTS):
        specs.append(
            MarginTableSpec(
                key="single_%s" % keys[position],
                index=position + 1,
                file_label="单项业务_%s" % product.name,
                product_name=product.name,
                product_codes=(product.code,),
                year_offset=0,
            )
        )
    for position, product in enumerate(SINGLE_PRODUCTS):
        specs.append(
            MarginTableSpec(
                key="single_%s_yoy" % keys[position],
                index=position + 6,
                file_label="单项业务_%s" % product.name,
                product_name=product.name,
                product_codes=(product.code,),
                year_offset=-1,
            )
        )
    specs.append(
        MarginTableSpec(
            key="combined",
            index=11,
            file_label="合并汇总",
            product_name=COMBINED_DISPLAY,
            product_codes=COMBINED_CODES,
            year_offset=0,
        )
    )
    specs.append(
        MarginTableSpec(
            key="combined_yoy",
            index=12,
            file_label="合并汇总",
            product_name=COMBINED_DISPLAY,
            product_codes=COMBINED_CODES,
            year_offset=-1,
        )
    )
    return tuple(specs)


MARGIN_TABLE_SPECS: tuple[MarginTableSpec, ...] = _build_margin_specs()
MARGIN_TABLE_BY_KEY: dict[str, MarginTableSpec] = {
    spec.key: spec for spec in MARGIN_TABLE_SPECS
}
MARGIN_TABLE_BY_INDEX: dict[int, MarginTableSpec] = {
    spec.index: spec for spec in MARGIN_TABLE_SPECS
}
MARGIN_TABLE_COUNT = len(MARGIN_TABLE_SPECS)

MARGIN_FILE_TEMPLATE = "边际贡献客户明细报表_{file_label}_{yyyymm}.xlsx"

# ---------------- 离线下载触发请求（录制 44 个表单字段） ----------------
ORG_HIDDEN = "'100000'"
ORG_DISPLAY = "中国"
FORMAT_TYPE = "0.0001"
NULL_FIELD = "NULL"
INDUSTRY_CODE = "HYFL"
INDUSTRY_LABEL = "行业分类"
MARKET_CODE = "ZDSC"
MARKET_LABEL = "重点市场"
PROJECT_CODE = "ZDXM"
PROJECT_LABEL = "重点项目"

RPT_IDX_FIELDS: tuple[str, ...] = (
    "mail_cnt",
    "fee_cnt",
    "weight_cnt",
    "avg_fee",
    "weight_avg_fee",
    "avg_weight",
    "per_zhekou",
    "should_pay_total_fee",
    "fee_youhui",
    "ls_avg",
    "trans_avg",
    "deal_avg",
    "dlv_avg",
    "qt_avg",
    "hj_avg",
    "deal_cb",
    "dlv_cb",
    "payFeeM",
    "pay_fee_three1",
    "xqdFee",
    "cjcl_fee",
    "tcFee",
    "car_fee",
    "hc_fee",
    "gs_fee",
    "gs_fee_lh",
    "pay_fee_one_yh1",
    "pay_fee_one_mh1",
    "pay_fee_one_ly1",
    "pay_fee_two_yh1",
    "pay_fee_two_mh1",
    "pay_fee_two_ly1",
    "dlvCntT1",
    "dlvCntT2",
    "dlvCntT3",
    "dlvCntT4",
    "dlvCntT5",
    "dlvCntT6",
    "perSun",
    "profit_loss",
    "Settl_Val",
    "Settl_Val1",
    "Settl_Val2",
    "Settl_Val4",
    "Settl_Val3",
    "mail_cnt_y",
    "feeCntY",
    "weight_cnt_y",
    "mail_ks_cnt",
    "mail_ks_cnt_zb",
    "mail_dsks_cnt_new_zb",
    "ks_actual_fee",
    "ks_actual_fee_zb",
    "dsks_actual_fee_new_zb",
    "per_sun_ds",
    "per_sun_ds1",
    "per_sun_ds4",
    "per_sun_ds2",
    "profit_loss_n35",
    "profit_loss2",
    "profit_loss4",
    "profit_loss5",
)
RPT_DIM_FIELDS: tuple[str, ...] = (
    "org_name",
    "product_name",
    "cust_name",
    "cust_code",
    "erp_cust_code",
    "legal_cust_name",
    "main_cust_code",
    "cust_grade",
    "cust_manager_name",
    "cust_manager_code",
    "prov_name_out",
    "cty_name_out",
    "cnty_name_out",
    "org_name_out",
    "org_code_out",
    "exa_op_name",
    "exa_op_id",
    "exa_date",
    "exa_op_org_name",
)

# 离线下载表单中固定为空 / 固定的条件字段
MARGIN_EMPTY_FIELDS: tuple[str, ...] = (
    "cust_grade",
    "mailCntKJ_start",
    "mailCntKJ_end",
    "feeCntKJ_start",
    "feeCntKJ_end",
    "perZheKou_start",
    "perZheKou_end",
    "profitLossKJ_start",
    "profitLossKJ_end",
    "profitLossN35KJ_start",
    "profitLossN35KJ_end",
    "perSun_start",
    "perSun_end",
    "perSunDS_start",
    "perSunDS_end",
    "checkLevel",
    "custCode",
    "avgFee_start",
    "avgFee_end",
    "weightAvgFee_start",
    "weightAvgFee_end",
    "avgWeight_start",
    "avgWeight_end",
    "is_agriculture_prd",
)

# ---------------- 超时 / 重试 ----------------
EXPORT_RETRY_TIMES = 3
RETRY_PAUSE_SEC = 2.0
HTTP_POLL_INTERVAL_SEC = 0.5
PORTAL_READY_TIMEOUT_SEC = 90
REPORT_READY_TIMEOUT_SEC = 180
OFFLINE_PAGE_TIMEOUT_SEC = 90
OFFLINE_POLL_INTERVAL_SEC = 5.0
OFFLINE_TASK_TIMEOUT_SEC = 3600
OFFLINE_REQUEST_TIMEOUT_SEC = 120
OFFLINE_DOWNLOAD_TIMEOUT_SEC = 900
OFFLINE_MAX_LIST_PAGES = 50

# ---------------- 邮件（只提醒，不带附件） ----------------
MARGIN_MAIL_SUBJECT = "【边际贡献客户明细报表 {period}】"
MARGIN_MAIL_BODY = (
    "您好，\n\n"
    "数据周期 {period} 的边际贡献客户明细报表已下载完成，共 {total} 个文件。\n"
    "因文件较大，本邮件仅发送提醒，不附带文件；请到以下本地路径查看：\n\n"
    "路径：{folder}\n"
    "{file_lines}\n\n"
    "以上文件均为寄递资费管理平台离线下载的原样导出数据，未做二次加工。"
)


def quote_codes(codes) -> str:
    """平台隐藏域：单引号包裹、逗号拼接，如 ``'51','62'``。"""
    items = []
    for code in codes or ():
        text = str(code or "").strip()
        if text:
            items.append("'%s'" % text)
    return ",".join(items)
