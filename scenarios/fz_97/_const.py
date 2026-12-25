# -*- coding: utf-8 -*-
"""FZ-97 每周 RPA 取数（服务质量部）常量与步骤码。

需求来源：``source_documents/8483-FZ97/需求及模板文件/服务质量部-每周RPA取数需求书.docx``。

- 每周一 7:00 登录服务质量平台（智能判责），取两组共 12 张原始表；
- 第一组 6 张（投诉量率 / 投诉分类 / 投诉环节 / 三个机构前十）发邮件一；
- 第二组 6 张（基础产品-特快专递 + 时限类）发邮件二；
- 需求 4.1 的异常邮件预警按业务要求忽略：失败只记日志并返回失败 outcome。

编码统一「部门-号」：``DEMAND = FZ-97``。
"""
from __future__ import annotations

DEMAND = "FZ-97"
SUBJECT_PREFIX = "[FZ-97]"

# 入口：完整内网（取数+发信）、仅取数、仅发信（ferry 为兼容旧名别名）
ENTRY_NAMES = ("intranet", "report", "mail", "ferry")

# 步骤码：{部门}-{号}-{任务级}[-{业务级}]
# 任务级 1=内网（质量平台）；业务级省略=取数+发信；1=仅取数；2=仅发信
SIDE_BY_NUM: dict[int, str] = {1: "intranet"}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {
    1: {
        1: "report",
        2: "mail",
    },
}
STEP_CODES: dict[str, str] = {
    "FZ-97": "intranet",
    "FZ-97-1": "intranet",
    "FZ-97-1-1": "report",
    "FZ-97-1-2": "mail",
}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    """任务级 + 可选业务级 → entry 名。"""
    if biz is None:
        return SIDE_BY_NUM.get(side)
    return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)


BACKFILL_LOOKBACK_DAYS = 10
# 需求 4.1：每个表格下载异常后尝试三次
DOWNLOAD_RETRY_TIMES = 3

DEFAULT_BASE_URL = "http://10.5.166.250:8012"

# 每周一执行：默认窗口固定为上一自然周（上周一 ~ 上周日）；
# 下面两个 offset 是相对「本周一」锚点，不是相对执行日（周中运行也取上周整周）
WINDOW_START_OFFSET_DAYS = -7
WINDOW_END_OFFSET_DAYS = -1
# 自动补数只在周一这个调度锚点上滚「上周一整周」窗口
SCHEDULE_WEEKDAY = 0  # datetime.date.weekday(): 周一=0

# 需求书里的文件名后缀是 .xls（平台实际导出 OOXML；内容校验通过后按需求名落盘）。
REPORT_EXT = ".xls"
# 兼容历史/手工放入的 .xlsx 同名文件
REPORT_EXT_ACCEPT = (".xls", ".xlsx")

# 区间目录内：两封邮件都成功的标记（按组记录，支持只补发未成功的那封）
MAIL_DONE_FILENAME = ".mail_done.json"
# 兼容 FZ-84 的叫法（同一文件；本场景按组记录两封邮件）
FERRY_DONE_FILENAME = MAIL_DONE_FILENAME
