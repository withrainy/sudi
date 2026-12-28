# -*- coding: utf-8 -*-
"""FZ-101 常量与名录（外网获取整理 → 内网平台匹配 → 外网发飞书）。

编码统一为「部门-号」：DEMAND = ``FZ-101``。
外网入口 ``extranet`` 由外网应用直接调用（飞书 API + 整理 + 发邮件到内网）；
内网入口 ``intranet`` 由内网壳按步骤码 ``FZ-101-1`` 调用（收邮件 → 平台匹配 → 回邮件）。
"""
from __future__ import annotations

import re

DEMAND = "FZ-101"
ENTRY_NAMES = ("extranet", "intranet")

# 内网任务级步骤码：FZ-101-1（服质平台，需要浏览器）；外网应用不走步骤码
SIDE_BY_NUM = {1: "intranet"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}
STEP_CODES = {"FZ-101-1": "intranet"}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    """任务级 + 可选业务级 → entry 名。"""
    if biz is None:
        return SIDE_BY_NUM.get(side)
    return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)

# 本机 feishu_config.json 顶层键（app_id / app_secret / chat_id / 群聊名）
FEISHU_CONFIG_KEY = "FZ101抖音正向工单未解决明细RPA"
# 配置中未写 chat_id 时的兜底；实际优先取配置里的 chat_id
FEISHU_CHAT_ID = "oc_ea392066480ac6c02babd2ba5c5a7d58"
FEISHU_GROUP_NAME = "抖音正向物流-邮政客服质量沟通群"

# 最终下发飞书群（全国业务对接群）配置键；未在本机配置时需要补 chat_id
FERRY_KEY = "FZ101抖音正向工单未解决明细下发RPA"
FERRY_SUBJECT_PREFIX = "[FZ-101]"
FERRY_MODULE = "未解决明细"
FERRY_MAIL_EARLIEST = "2026-12-28"
FEISHU_MESSAGE = (
    "请各省按照总部公布的抖音正向工单未解决明细，逐单进行分析，找到问题根因，"
    "重点关注举证不规范机构及工单处理超时机构，尽快提升工单处理及时率及工单处理质量。"
)

# 飞书共享文档《邮政未解决明细》（wiki 链接不变，数据会更新）
TABLE2_WIKI_TOKEN = "BIK2wjx3uimlw6kxV8Ocd9KZnBb"
TABLE2_FILENAME = "邮政未解决明细.xlsx"

# 看板卡片里的文件：邮政正向 yyyyMMdd 工单履约解决率明细.xlsx
TABLE1_FILENAME_RE = re.compile(
    r"^邮政正向(?P<date>\d{8})工单履约解决率明细\.xlsx$"
)
TABLE1_NAME_TEMPLATE = "邮政正向{ymd}工单履约解决率明细.xlsx"

RESULT1_NAME_TEMPLATE = (
    "抖音正向业务{month}月{day}日未解决工单明细（签收未收到&虚假签收）.xlsx"
)
RESULT2_NAME_TEMPLATE = (
    "抖音正向业务{month}月{day}日未解决工单明细（派送地址错误&催派送）.xlsx"
)

READY_FILENAME = "ready.flag"
META_FILENAME = ".run_meta.json"
PROCESSED_DAYS_FILENAME = ".processed_days.json"
INTRANET_MAIL_DONE_FILENAME = ".intranet_mail_done.json"
FERRY_DONE_FILENAME = ".ferry_done.json"
INTRANET_META_FILENAME = ".intranet_meta.json"
INTAKE_META_FILENAME = "intake.json"
INPUT_DIR_NAME = "input"
UPLOAD_DIR_NAME = "upload"
QUERY_DIR_NAME = "query"

DOWNLOAD_RETRY_TIMES = 3
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_BASE_DIR = r"D:\RPA"
DEFAULT_TIMEZONE_HOURS = 8

# 外网 → 内网结果邮件
EXTRANET_MAIL_SUBJECT_TEMPLATE = "[FZ-101][RESULT][{data_date}]"
INTRANET_MAIL_SUBJECT_RE = re.compile(
    r"^\[FZ-101\]\[RESULT\]\[(?P<date>\d{4}-\d{2}-\d{2})\]$"
)
INTRANET_MAIL_SCAN_SUBJECT = "[FZ-101][RESULT]"
EXTRANET_MAIL_BODY_TEMPLATE = (
    "FZ-101 抖音正向工单未解决明细数据日期 {data_date}，"
    "附件为两张未解决工单明细表，请查收。"
)

# 内网服质平台（上传模板 → 工单下载 → 合并收寄信息）
QUALITY_BASE_URL = "http://10.5.166.250:8012"
QUALITY_HOME_PAGE = (
    "http://10.5.166.250:8012/frameWork/#/login"
    "?redirect=%2Fdepartment%2Fbase%2FdepartmentReport%2F201010"
)
QUALITY_LOGIN_KIND = "quality_platform"
# 内网直发邮件服务器（与前代/新一代内网摆渡一致）
INNER_SMTP_HOST = "10.3.15.204"
INNER_SMTP_PORT = 25
PLATFORM_API_PREFIX = "/jdfz/so-novel-biz"
DOUYIN_MAX_CNT_PATH = PLATFORM_API_PREFIX + "/douyinMailQuery/getMaxQueryCnt"
DOUYIN_UPLOAD_PATH = PLATFORM_API_PREFIX + "/douyinMailQuery/uploadFile"
TASK_LIST_PATH = PLATFORM_API_PREFIX + "/customQuery/getTaskUrlList"
TASK_DOWNLOAD_PATH = PLATFORM_API_PREFIX + "/customQuery/download/"
FUNCTION_ID_DOUYIN = "new.so.tools.douyinMailQuery"
FUNCTION_ID_QUERY = "new.novel.so.lightworkflow.gdxz"
TASK_PAGE_SIZE = 20
TASK_POLL_INTERVAL = 3.0
TASK_TIMEOUT = 300.0

UPLOAD_TEMPLATE_HEADERS = ["邮件号", "抖音工单号"]
QUERY_MAIL_HEADER = "邮件号"
QUERY_ORDER_HEADER = "抖音工单号"
QUERY_OUTPUT_COLUMNS = [
    "收寄省",
    "收寄市",
    "收寄区",
    "收寄网点机构",
    "收寄网点机构机构编码",
]

# ---------------------------------------------------------------------------
# 表1 / 表2 输出列（严格按需求书顺序）
# ---------------------------------------------------------------------------
TABLE1_OUTPUT_HEADERS = [
    "邮件号",
    "工单号",
    "处理方快递商",
    "工单完结时间",
    "工单创建时间",
    "工单完结时间",
    "三级工单名称",
    "解决结果-来源质检",
    "未解决原因描述",
    "是否重复进线标识",
    "AI校验思考过程",
]

TABLE1_FILTER_COLUMN = "解决结果-来源质检"
TABLE1_FILTER_VALUE = "未解决"

TABLE2_OUTPUT_HEADERS = [
    "邮件号",
    "工单号",
    "工单完结时间",
    "工单创建时间",
    "三级工单名称",
    "处理方快递商",
    "工单客观规则信号",
    "是否72小时内再次进线",
]

TABLE2_REQUIRED_COLUMNS = [
    "工单完结时间",
    "工单创建时间",
    "工单ID",
    "运单ID",
    "三级工单名称",
    "处理方快递商",
    "工单客观规则信号",
    "是否72小时内再次进线",
]
TABLE2_SHEET_PREFIX = "派送地址错误"
