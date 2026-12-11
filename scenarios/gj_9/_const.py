# -*- coding: utf-8 -*-
"""GJ-9 出口 leg2 延误总包预警（原 task_id=108 / 登记册 9-GJ）。"""
from __future__ import annotations

DEMAND = "GJ-9"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-9": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 滚存预警：数据日=运行日；周调度（周五）由定时器约束
DEFAULT_OFFSET_DAYS = 0
# 有历史时近窗补缺（自然日，规划时只取周五）；上限对齐统一近窗
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "出口leg2延误总包预警通报"
WEEKDAY_FRIDAY = 4  # datetime.weekday(): Mon=0 … Fri=4
