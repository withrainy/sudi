# -*- coding: utf-8 -*-
"""TY-01 简易 HTML 结果报告（同时作为邮件正文）。"""
from __future__ import annotations

from datetime import datetime
from html import escape
from typing import Any, Iterable

from sudi_rpa.scenarios.ty_01._const import DEMAND, SCENE_NAME, STATUS_LABELS


def abnormal_reason(status: str, message: str = "", raw_message: str = "") -> str:
    """把检测状态 + 平台原文拼成可读的异常原因。"""
    key = (status or "").strip()
    label = STATUS_LABELS.get(key, key or "异常")
    detail = str(raw_message or message or "").strip()
    if not detail or detail in label:
        return label
    return "%s（%s）" % (label, detail)


def build_report_html(
    rows: Iterable[dict[str, Any]],
    *,
    generated_at: str = "",
) -> str:
    """生成仅含汇总与异常明细的 HTML；任何字段都经过 HTML 转义。"""
    all_rows = [dict(row) for row in (rows or ())]
    abnormal = [
        row
        for row in all_rows
        if str(row.get("status") or "") != "success"
    ]
    total = len(all_rows)
    ok_count = total - len(abnormal)
    abnormal_count = len(abnormal)
    show_remark = any(
        str(row.get("remark") or "").strip() for row in all_rows
    )
    stamp = generated_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    title = "%s（%s）" % (SCENE_NAME, DEMAND)

    rows_html = []
    for index, row in enumerate(abnormal, 1):
        reason = abnormal_reason(
            str(row.get("status") or ""),
            str(row.get("message") or ""),
            str(row.get("raw_message") or ""),
        )
        user_id = str(row.get("user_id") or "") or "-"
        org_code = str(row.get("org_code") or "") or "-"
        remark = str(row.get("remark") or "") or "-"
        checked_at = str(row.get("checked_at") or "") or "-"
        remark_cell = "<td>{}</td>".format(escape(remark)) if show_remark else ""
        rows_html.append(
            "<tr>"
            "<td style=\"text-align:center;\">{index}</td>"
            "<td>{user_id}</td>"
            "<td>{org_code}</td>"
            "{remark_cell}"
            "<td>{reason}</td>"
            "<td>{checked_at}</td>"
            "</tr>".format(
                index=index,
                user_id=escape(user_id),
                org_code=escape(org_code),
                remark_cell=remark_cell,
                reason=escape(reason),
                checked_at=escape(checked_at),
            )
        )

    if rows_html:
        remark_header = "<th>备注</th>" if show_remark else ""
        detail = (
            "<table>"
            "<thead><tr>"
            "<th style=\"width:56px;\">序号</th>"
            "<th style=\"width:180px;\">用户编号</th>"
            "<th style=\"width:110px;\">机构代码</th>"
            "%s"
            "<th>异常原因</th>"
            "<th style=\"width:170px;\">检测时间</th>"
            "</tr></thead>"
            "<tbody>%s</tbody>"
            "</table>"
        ) % (remark_header, "".join(rows_html))
    else:
        detail = "<p style=\"color:#2e7d32;\">本次未发现异常账号。</p>"

    return (
        "<!DOCTYPE html>"
        "<html lang=\"zh-CN\">"
        "<head>"
        "<meta charset=\"utf-8\">"
        "<title>{title}</title>"
        "<style>"
        "body{{font-family:\"Microsoft YaHei\",Arial,sans-serif;font-size:14px;"
        "color:#333;line-height:1.6;}}"
        "h1{{font-size:18px;margin:0 0 12px 0;}}"
        ".summary{{padding:10px 12px;margin:12px 0;background:#f5f7fa;"
        "border:1px solid #e4e7ed;}}"
        "table{{border-collapse:collapse;width:100%;}}"
        "th,td{{border:1px solid #dcdfe6;padding:6px 8px;text-align:left;"
        "vertical-align:top;word-break:break-all;}}"
        "th{{background:#eef1f6;font-weight:bold;}}"
        ".abnormal{{color:#c0392b;font-weight:bold;}}"
        "</style>"
        "</head>"
        "<body>"
        "<h1>{title}</h1>"
        "<p>生成时间：{generated_at}</p>"
        "<div class=\"summary\">"
        "共检测 <b>{total}</b> 个账号：正常 <b>{ok_count}</b> 个，"
        "异常 <b class=\"abnormal\">{abnormal_count}</b> 个。"
        "</div>"
        "{detail}"
        "</body>"
        "</html>"
    ).format(
        title=escape(title),
        generated_at=escape(stamp),
        total=total,
        ok_count=ok_count,
        abnormal_count=abnormal_count,
        detail=detail,
    )
