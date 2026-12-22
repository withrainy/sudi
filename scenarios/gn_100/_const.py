# -*- coding: utf-8 -*-
"""GN-100 量收日报常量（登记册 100-GN）。

一步内网：登录新一代寄递平台（机构固定 00003500）→ 打开量收分析应用
「业务分析-基本分析报表-按产品-日报」→ 分别按产品分类提取当期数据：
  原始数据1：特快专递汇总、标准快递、电商标快、即日专递（特快业务）
  原始数据2：快递包裹（快包业务）
→ 写入两张月度累计结果表对应日期行 → 内网直发邮件。

需求来源：集团公司寄递事业部国内业务部《量收日报》（2026-12）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

DEMAND = "GN-100"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-100": "intranet",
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
SCENE_NAME = "量收日报"
REPORT_TITLE = "业务分析-基本分析报表-按产品-日报"

# 数据日 = 运行日 − 1（昨日，录制于 2026-12-21 查询 2026-12-20）。
# 结果文件名的 mm月DD日 为「当天日期」（运行日，对齐 GN-35 口径）。
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

# 新一代寄递平台查询机构（需求 3.1.2 功能描述）。
ORG_CODE = "00003500"

# ---------------- 量收分析应用（FineReport，HAR：10.2.99.234:8800） ----------------
# 两跳入口：新一代门户（10.4.188.1）→ 量收分析门户（10.5.136.19）→ 报表页。
PORTAL_URL = "https://10.4.188.1/portal/a"
# url.txt 原始链接：最终报表页仍携带 viewlet / user_code 参数。
REPORT_URL = "http://10.2.99.234:8800/webroot/decision/view/report"
REPORT_VIEWLET = "ycyt_ls/ls_ywfx_base_analysis_day.cpt"

# 查询条件默认值（需求 3.1.2 筛选条件表 + HAR 实测值）。
QUERY_DISPLAY = "区划"
QUERY_DISPLAY_NAME = "区划"
QUERY_UNIT = "1"
QUERY_UNIT_NAME = "万元/万件/万千克"
QUERY_DISTRICT = ("100000",)          # 全国
QUERY_DISTRICT_NAME = "全国"
QUERY_DISTRICT_LVL = "prov"           # 业务区划范围：省
QUERY_DISTRICT_LVL_NAME = "省"
QUERY_DYNAMIC_INDEX = ("1", "2")      # 业务量、业务收入
QUERY_DYNAMIC_INDEX_NAME = "业务量,业务收入"
QUERY_TARGET_PERIOD = ("day",)        # 当期
QUERY_TARGET_PERIOD_NAME = "当期"
QUERY_DATE_TYPE = "1"
QUERY_DOC_TYPE = ("1", "2", "3", "4", "5", "6")
QUERY_DOC_TYPE_NAME = "运单,运单费用,服务订单,销售订单,赔偿订单,收入调整单"

# 两个数据集（文件顺序 1/2 与需求一致）。
DATA1 = "data1"   # 原始数据1：特快专递汇总 / 标准快递 / 电商标快 / 即日专递
DATA2 = "data2"   # 原始数据2：快递包裹
DATA_KEYS = (DATA1, DATA2)

DATASET_PRODUCT_CODES: dict[str, tuple[str, ...]] = {
    DATA1: ("CP070101-P", "CP070103", "CP070104", "CP070105"),
    DATA2: ("CP070102",),
}
DATASET_PRODUCT_NAMES: dict[str, tuple[str, ...]] = {
    DATA1: ("特快专递汇总", "标准快递", "电商标快", "即日专递"),
    DATA2: ("快递包裹",),
}

RAW_FILENAMES: dict[str, str] = {
    DATA1: "原始数据1.xlsx",
    DATA2: "原始数据2.xlsx",
}

TEMPLATE_FILENAMES: dict[str, str] = {
    DATA1: "template_1_top8.xlsx",
    DATA2: "template_2_top6.xlsx",
}

RESULT_FILE_TEMPLATES: dict[str, str] = {
    DATA1: "1.特快业务TOP8省量收日通报（{date_cn}）.xlsx",
    DATA2: "2.快包TOP6省份量价表（{date_cn}）.xlsx",
}

SHEET_TITLE_TEMPLATES: dict[str, str] = {
    DATA1: "特快业务逐日[量·价]情况表（{date_cn}）",
    DATA2: "快包业务逐日[量·价]情况表（{date_cn}）",
}

# 结果表标题单元格（两张模板一致：C4 为标题，第 6 行为表头）。
TITLE_CELL = "C4"
HEADER_ROW = 6
SUBHEADER_ROW = 7
FIRST_DAY_ROW = 8
LAST_DAY_ROW = 38
DATE_COL = "B"
DAY_LABEL_COL = "C"
WEEKDAY_COL = "D"

# 模板中的行/列口径。
NATIONAL_NAME = "全国"
TOTAL_ROW_NAMES = ("合计", "总计", "全国合计", "全国")
PROVINCE_SUFFIXES = (
    "维吾尔自治区",
    "壮族自治区",
    "回族自治区",
    "自治区",
    "特别行政区",
    "省",
    "市",
)
WEEKDAY_CN = "一二三四五六日"
WEEKEND_FILL_COLOR = "FFD9D9D9"   # 星期六/星期日行淡灰色填充

# 原始数据校验：每行必须有数量/收入；页面必需表头/标记。
RAW_REQUIRED_KEYS = ("data_date", "period_start", "period_end", "rows")
MISSING_VALUE_TOKENS = ("", "-", "--", "—", "——")

# 页面查询/读取重试与超时。
QUERY_RETRY_TIMES = 3
EXPORT_TIMEOUT = 180.0
HOP_TIMEOUT = 30.0
PAGE_READY_TIMEOUT = 60.0
QUERY_RESULT_TIMEOUT = 90.0
POLL_INTERVAL = 0.5

# ---------------- 邮件 / 摆渡飞书 ----------------
# 内网发信主题需符合外网摆渡管线：[demand][module][period][FEISHU]
SUBJECT_PREFIX = "[GN-100]"
MAIL_MODULE = "量收日报"
MAIL_BODY = (
    "您好，\n\n"
    "数据日期 {data_date} 的量收日报已自动完成，请查收附件：\n"
    "1. {file1}\n"
    "2. {file2}\n\n"
    "附件基于新一代寄递平台「{report_title}」提取的当期数据生成。"
)
