# -*- coding: utf-8 -*-
"""GN-32 国内部平台处业务通报自助取数（原 task_id=201 / 登记册 32-GN）。"""
from __future__ import annotations

DEMAND = "GN-32"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-32": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 月报：数据日=运行日；报告月=上一自然月（handler 内推）
DEFAULT_OFFSET_DAYS = 0
# 月报不扫近窗补缺；常量保留以对齐统一约定
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "国内部平台处业务通报"
