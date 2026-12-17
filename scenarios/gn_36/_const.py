# -*- coding: utf-8 -*-
"""GN-36 客户资费监控自助取数（登记册 36-GN）。

一步内网：登录新一代寄递平台（机构固定 00003500）→ 搜索并进入
「客户量收分析报表(归属国内部)」→ 按报告月导出三张原始表：
  表1 国内快递包裹（基础产品 11312）
  表2 国内电商标快（基础产品 11510）
  表3 时效件（基础产品 11610 / 11210 / 11111）
→ 内网直发邮件（三张原始表）。

需求来源：集团公司寄递事业部国内业务部
《客户资费监控自助取数需求处理》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

DEMAND = "GN-36"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-36": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
SCENE_NAME = "客户资费监控自助取数"
REPORT_TITLE = "客户量收分析报表(归属国内部)"

# 月报不扫近窗补缺；常量保留以对齐统一约定。
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_OFFSET_DAYS = 0

# 新一代寄递平台查询机构（需求 3.1.2 功能描述）。
ORG_CODE = "00003500"
REPORT_PAGE = "/report-web2/a/report/ltgl/customerReceiveeProduct/list"
REPORT_RESULT = "/report-web2/a/report/ltgl/customerReceiveeProduct/result"
REPORT_EXPORT = "/report-web2/a/report/ltgl/customerReceiveeProduct/export"
REPORT_EXPORT_OSS = "/report-web2/a/report/ltgl/customerReceiveeProduct/exportOss"

# 固定查询口径（对齐 HAR 10.4.188.1.har，报告月为上月）：
# 统计类型=行政区划(2)、统计层级=按省(03)、报表类型=月报(2)、
# 是否显示产品=否、作业模式=全部、fxzb=3、isjccp=2、showUser=2。
STATISTICS_LEVEL = "03"
STATISTICS_TYPE = "2"
REPORT_TYPE = "2"
IS_SHOW_DELIVERY = "0"
IS_SHOW_PROJECT = "0"
FXZB = "3"
IS_JCCP = "2"
SHOW_USER = "2"

# ---------------- 三张原始表 ----------------
TABLE_KK = "kuaibao"       # 表1：国内快递包裹
TABLE_DB = "dianshang"     # 表2：国内电商标快
TABLE_SX = "shixian"       # 表3：时效件
TABLE_KEYS = (TABLE_KK, TABLE_DB, TABLE_SX)

TABLE_LABELS: dict[str, str] = {
    TABLE_KK: "国内快递包裹",
    TABLE_DB: "国内电商标快",
    TABLE_SX: "时效件",
}

# 基础产品编码（HAR 实测顺序）。
TABLE_BASE_PRODUCT_CODES: dict[str, tuple[str, ...]] = {
    TABLE_KK: ("11312",),
    TABLE_DB: ("11510",),
    TABLE_SX: ("11610", "11210", "11111"),
}

BASE_PRODUCT_NAMES: dict[str, str] = {
    "11312": "国内快递包裹",
    "11510": "国内电商标快",
    "11610": "国内标准快递",
    "11210": "国内特快专递",
    "11111": "国内即日",
}

# 源样例命名：客户量收分析报表_<类别>_<YYYYMM>.<csv|xls>。
RAW_FILE_PREFIX = "客户量收分析报表_"
RAW_FILE_TEMPLATE = RAW_FILE_PREFIX + "{label}_{month}{ext}"

# 平台导出格式随查询结果条数分支变化：>60000 走 exportOss（CSV），
# 否则走 export（xls）。默认扩展名对齐样例文件。
TABLE_DEFAULT_EXTENSIONS: dict[str, str] = {
    TABLE_KK: ".csv",
    TABLE_DB: ".xls",
    TABLE_SX: ".csv",
}
TABLE_CANDIDATE_EXTENSIONS: dict[str, tuple[str, ...]] = {
    TABLE_KK: (".csv", ".xls"),
    TABLE_DB: (".xls", ".csv"),
    TABLE_SX: (".csv", ".xls"),
}

# 平台页面脚本：count > 60000 时调用 exportOss，否则提交 export。
EXPORT_OSS_THRESHOLD = 60000

# 单表下载异常重试三次（需求 4.1 异常处理 1）。
EXPORT_RETRY_TIMES = 3
EXPORT_FETCH_TIMEOUT = {
    TABLE_KK: 600,
    TABLE_DB: 600,
    TABLE_SX: 900,
}
OSS_TIMEOUT_SEC = 900

# 原始表表头必需列（CSV 半角括号 / XLS 全角括号，校验时归一化）。
RAW_REQUIRED_HEADERS = (
    "省份编码",
    "省份名称",
    "客户名称",
    "客户代码",
    "收寄日期",
    "业务量(件)",
    "业务收入(元)",
)

# ---------------- 邮件 ----------------
ARCHIVE_FILE_TEMPLATE = "客户量收分析报表_{month}.zip"
MAIL_SUBJECT = "【客户资费监控自助取数 {data_date}】"
MAIL_BODY = (
    "您好，\n\n"
    "数据日期 {data_date} 的客户资费监控自助取数已自动完成，请查收附件：\n"
    "{attachment_lines}\n\n"
    "原始数据共 3 张表，已统一打包为 ZIP 附件发送；附件内容为新一代寄递平台"
    "「客户量收分析报表(归属国内部)」导出的原始数据，未经二次加工。"
)
