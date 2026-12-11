# -*- coding: utf-8 -*-
"""GJ-83 互换局处理时限每周通报（原 task_id=125 / 登记册 83-GJ）。"""
from __future__ import annotations

DEMAND = "GJ-83"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-83": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 周报：落盘键=目标周周二（周起始）；查询窗=周二～周一
DEFAULT_OFFSET_DAYS = 0
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "互换局处理时限每周通报"
WEEKDAY_TUESDAY = 1  # datetime.weekday(): Mon=0 … Tue=1
