# -*- coding: utf-8 -*-
"""GJ-77 境外时限与断更监控（原 task 124 / 登记册 77-GJ）。"""
from __future__ import annotations

DEMAND = "GJ-77"
LEGACY_TASK_ID = "124"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-77": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 旧 handler：数据日 = 运行日 − 1
DEFAULT_OFFSET_DAYS = 1
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "境外时限与断更监控"
