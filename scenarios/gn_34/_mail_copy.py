# -*- coding: utf-8 -*-
"""GN-34 发信文案与附件展示名（需求书表名不改，仅加统计区间后缀）。"""
from __future__ import annotations

import os

from sudi_rpa.scenarios.gn_34._const import (
    CSV_NAME_DAILY,
    CSV_NAME_MONTHLY,
    REPORT_TITLE,
    SCENE_NAME,
)


def kind_label(entry: str) -> str:
    return "月报" if (entry or "").strip().lower() == "monthly" else "日报"


def period_phrase(start: str, end: str) -> str:
    s, e = (start or "")[:10], (end or "")[:10]
    if not s or not e:
        return ""
    if s == e:
        return "统计日 %s" % s
    return "统计区间 %s 至 %s" % (s, e)


def attachment_display_name(entry: str, start: str, end: str) -> str:
    """落盘仍用固定表名；邮件附件名带区间，避免多日转发重名。"""
    base = CSV_NAME_MONTHLY if kind_label(entry) == "月报" else CSV_NAME_DAILY
    stem, ext = os.path.splitext(base)
    s, e = (start or "")[:10], (end or "")[:10]
    if s == e:
        return "%s_%s%s" % (stem, s, ext)
    return "%s_%s_%s%s" % (stem, s, e, ext)


def mail_subject(entry: str, start: str, end: str) -> str:
    k = kind_label(entry)
    s, e = (start or "")[:10], (end or "")[:10]
    if k == "日报" and s == e:
        return "【重量稽核日报 %s】" % s
    if s == e:
        return "【重量稽核%s %s】" % (k, s)
    return "【重量稽核%s %s至%s】" % (k, s, e)


def mail_body(
    entry: str,
    start: str,
    end: str,
    *,
    attachment_name: str,
) -> str:
    k = kind_label(entry)
    lines = [
        "您好，",
        "",
        "%s已自动完成取数，请查收附件中的平台导出明细。" % SCENE_NAME,
        "",
        "报表名称：%s" % REPORT_TITLE,
        "通报类型：%s（导出明细）" % k,
        "%s" % period_phrase(start, end),
        "查询条件：统计周期=日报；收寄来源=寄递收寄"
        + ("；起止日期见上（月报区间）" if k == "月报" else ""),
        "",
        "附件文件名：%s" % attachment_name,
        "",
        "说明：附件内容为新一代寄递平台「查询→导出明细」原始数据，未经二次加工。",
    ]
    return "\n".join(lines)