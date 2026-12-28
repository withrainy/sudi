# -*- coding: utf-8 -*-
"""GJ-13 重点路向国际邮件时限质量通报（登记册 13-GJ / 原场景十一）。"""
from __future__ import annotations

DEMAND = "GJ-13"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "GJ-13": "intranet",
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
SCENE_NAME = "重点路向国际邮件时限质量通报"
WEEKDAY_SATURDAY = 5  # datetime.weekday(): Mon=0 … Sat=5

# 随包底稿 = 2026-12-14 周报，数据截至 12-05～12-11。周报逐期累积，
# 盘上没有更新的周报时从它的下一周接着做。
SEED_WEEK_START = "2026-12-05"
TEMPLATE_NAME = "template_GJ-13.xlsx"

# 「部门考核指标」实际值 = 场景十周报的 N21：先找 GJ-12 结果，没有再找旧应用目录
N21_DEMAND = "GJ-12"
N21_ROOT_PARAM = "场景十结果路径"
N21_DEFAULT_ROOT = "D:/FGRPA"
N21_SCENE_DIR = "重点路向国际邮件时限考核指标通报处理"
N21_FILE_KEYWORD = "重点线路国际邮件重点环节指标周报"

COUNTRIES_12 = (
    "美国", "加拿大", "巴西", "澳大利亚", "英国", "法国",
    "德国", "意大利", "西班牙", "俄罗斯", "日本", "韩国",
)
COUNTRIES = COUNTRIES_12 + (
    "白俄罗斯", "哈萨克斯坦", "乌兹别克斯坦", "亚美尼亚", "阿塞拜疆", "吉尔吉斯斯坦",
)

# 查询条件（页面显示文本），沿用旧应用 1.0.9 的 filter_list
QUERY = {
    "业务种类": ("国际（地区）EMS", "国际（地区）e邮宝"),
    "寄达大洲": "全选",
    "寄达国家/地区": COUNTRIES,
    "运输方式": "航空(A)",
    "达成率": ("50", "90"),
    "N日准时率": ("3天", "4天"),
    "统计信息基点": "按境外投递信息",
    "监控方式": "按日期段监控",
}

# 上述条件对应的页面提交值（多选按字母序），提交前核对
QUERY_CODES = {
    "workSect": "EMS,EYB",
    "timeLimit": "3,4",
    "transType": "A",
    "destCountryCode": "AM,AU,AZ,BR,BY,CA,DE,ES,FR,GB,IT,JP,KG,KR,KZ,RU,US,UZ",
    "TJ": "1",
    "jiankongtype": "0",
}
