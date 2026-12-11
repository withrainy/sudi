# -*- coding: utf-8 -*-
"""GJ-75 美向 e 邮宝每日通报（原 task_id=122 / 登记册 75-GJ）。

平台下载「出口全程时限」美向口径源表，制表名为美向 e 邮宝在途及时限达成情况。
"""
from __future__ import annotations

DEMAND = "GJ-75"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-75": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 数据截止日 = 运行日 − 7；有历史后近窗补缺
DEFAULT_OFFSET_DAYS = 7
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "美向e邮宝每日通报"
