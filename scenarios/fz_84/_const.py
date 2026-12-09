# -*- coding: utf-8 -*-
"""FZ-84 常量与步骤码（内网）。外网走邮箱主题自动匹配，无步骤码。

编码统一为「部门-号」：DEMAND=``FZ-84``，步骤 ``FZ-84-1``…
"""
from __future__ import annotations

import re

DEMAND = "FZ-84"
ENTRY_NAMES = ("intranet", "report", "ferry")

# 步骤码：{部门}-{号}-{任务级}[-{业务级}]
# 任务级 1=内网；业务级省略=取数+制表+摆渡；1=仅制表；2=仅摆渡
# 外网不再用独立步骤码，由壳「服质外网邮箱摆渡飞书」按主题 [FZ-84]...[FEISHU] 匹配
SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {
    1: {
        1: "report",
        2: "ferry",
    },
}

STEP_CODES: dict[str, str] = {
    "FZ-84-1": "intranet",
    "FZ-84-1-1": "report",
    "FZ-84-1-2": "ferry",
}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    """任务级 + 可选业务级 → entry 名。"""
    if biz is None:
        return SIDE_BY_NUM.get(side)
    return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)

SUBJECT_PREFIX = "[FZ-84]"
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_BASE_URL = "http://10.5.166.250:8012"
# 区间目录内：摆渡成功标记（同日多次调度幂等；有标记则不再发）
FERRY_DONE_FILENAME = ".ferry_done.json"

# 业务区间目录：{work_dir}/{start}_{end}/
PERIOD_DIR_RE = re.compile(
    r"^(?P<start>\d{4}-\d{2}-\d{2})_(?P<end>\d{4}-\d{2}-\d{2})$"
)
# 区间目录内通报文件（可不带日期；兼容旧文件名带 start-end）
REPORT_KIND_RE = re.compile(
    r"(?:^|.*?)抖音(?P<kind>退换货|正向)业务工单处理情况表\.xlsx$"
)
REPORT_XLSX_RE = re.compile(
    r"^(?P<start>\d{4}-\d{2}-\d{2})-(?P<end>\d{4}-\d{2}-\d{2})抖音"
    r"(?P<kind>退换货|正向)业务工单处理情况表\.xlsx$"
)
