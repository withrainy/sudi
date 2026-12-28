# -*- coding: utf-8 -*-
"""GJ-12 重点路向国际邮件时限考核指标通报（登记册 12-GJ / 原场景十）。"""
from __future__ import annotations

DEMAND = "GJ-12"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-12": "intranet",
}

SIDE_BY_NUM: dict[int, str] = {
    1: "intranet",
}
BIZ_BY_SIDE_NUM: dict[int, dict[int, str]] = {}


def resolve_entry_nums(side: int, biz: int | None = None) -> str | None:
    if biz is not None:
        return (BIZ_BY_SIDE_NUM.get(side) or {}).get(biz)
    return SIDE_BY_NUM.get(side)


DEFAULT_ORG_CODE = "00003500"
SCENE_NAME = "重点路向国际邮件时限考核指标通报"
TEMPLATE_NAME = "template_GJ-12.xlsx"
REPORT_PREFIX = "重点线路国际邮件重点环节指标周报"

COUNTRIES = (
    "澳大利亚", "巴西", "加拿大", "德国", "西班牙", "法国",
    "英国", "意大利", "日本", "韩国", "俄罗斯", "美国",
)

# 查询条件（页面显示文本）。「统计信息基点」2026-12-28 业务确认为「按境外投递信息」。
QUERY = {
    "业务种类": ("国际（地区）EMS",),
    "寄达大洲": ("重点12国",),
    "寄达国家/地区": COUNTRIES,
    "运输方式": "航空(A)",
    "达成率": ("50", "90"),
    "N日准时率": ("6天", "9天"),
    "统计信息基点": "按境外投递信息",
    "监控方式": "按日期段监控",
}

# 上述条件对应的页面提交值（多选按字母序），提交前核对
QUERY_CODES = {
    "workSect": "EMS",
    "timeLimit": "6,9",
    "transType": "A",
    "destCountryCode": "AU,BR,CA,DE,ES,FR,GB,IT,JP,KR,RU,US",
    "TJ": "1",
    "jiankongtype": "0",
}
