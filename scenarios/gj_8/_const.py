# -*- coding: utf-8 -*-
"""GJ-8 国内段时限质量通报（原 task_id=107 / 登记册 8-GJ）。"""
from __future__ import annotations

DEMAND = "GJ-8"
ENTRY_NAMES = ("intranet",)

# 一步：下载 + 制表 + 直发邮件（无外网）
STEP_CODES: dict[str, str] = {
    "GJ-8": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


# 数据日 = 运行日 − 2；有历史后近窗补缺的回看天数（无历史时不扫满窗，只跑当前 T−2）
DEFAULT_OFFSET_DAYS = 2
BACKFILL_LOOKBACK_DAYS = 10

DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "国内段时限质量通报"
