# -*- coding: utf-8 -*-
"""GN-41 滞留邮件通报（原 task_id=209 / 登记册 41-GN）。"""
from __future__ import annotations

DEMAND = "GN-41"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GN-41": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


DEFAULT_OFFSET_DAYS = 0
BACKFILL_LOOKBACK_DAYS = 10
DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "滞留邮件通报"
WEEKDAY_FRIDAY = 4  # datetime.weekday(): Mon=0 … Fri=4
