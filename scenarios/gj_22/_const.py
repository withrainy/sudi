# -*- coding: utf-8 -*-
"""GJ-22 国际口岸运行质量通报（原场景19+20 / task 119+120 / 登记册 22-GJ）。

一步完成：下载 21 张原始表 + 套模板制表 + 直发邮件。
"""
from __future__ import annotations

DEMAND = "GJ-22"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-22": "intranet",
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
SCENE_NAME = "国际口岸运行质量通报"
