# -*- coding: utf-8 -*-
"""摆渡邮件主题与正文 META 约定（跨场景）。"""
from __future__ import annotations

import re
from dataclasses import dataclass

_BRACKET_PARTS = re.compile(r"\[([^\]]+)\]")

# 登记册曾用「号-部门」；代码统一「部门-号」后读旧主题时对照
_DEMAND_ALIASES = {
    "84-FZ": "FZ-84",
    "8-GJ": "GJ-8",
}

FEISHU_FERRY_CHANNEL = "FEISHU"


def normalize_demand(code: str) -> str:
    """统一成「部门-号」；未知编码原样返回。"""
    text = (code or "").strip()
    return _DEMAND_ALIASES.get(text, text)
FERRY_META_BEGIN = "[FERRY_META]"
FERRY_META_END = "[/FERRY_META]"
_META_KV = re.compile(r"^([A-Z][A-Z0-9_]*)=(.*)$")


def ferry_subject_parts(subject: str) -> list[str]:
    return _BRACKET_PARTS.findall((subject or "").strip())


def is_feishu_ferry_subject(subject: str) -> bool:
    return bool(parse_ferry_subject(subject))


def parse_ferry_subject(subject: str) -> dict[str, str]:
    """解析摆渡主题：以 ``[FEISHU]`` 结尾的四段。

    标准：``[demand][module][period][FEISHU]``  
    允许前置序号等多余段，如 ``[001][FZ-84][A][2026-12-01~2026-12-07][FEISHU]``  
    → 取紧挨 ``FEISHU`` 前的三段为 demand / module / period。
    不合规返回空 dict。demand 会经 ``normalize_demand``（兼容旧 ``84-FZ``）。
    """
    parts = ferry_subject_parts(subject)
    feishu_at = None
    for i in range(len(parts) - 1, -1, -1):
        if (parts[i] or "").strip().upper() == FEISHU_FERRY_CHANNEL:
            feishu_at = i
            break
    if feishu_at is None or feishu_at < 3:
        return {}
    demand = normalize_demand((parts[feishu_at - 3] or "").strip())
    module = (parts[feishu_at - 2] or "").strip()
    period = (parts[feishu_at - 1] or "").strip()
    if not demand:
        return {}
    # 紧挨 demand 之前的所有段视为前置序号/前缀（多段用 / 拼接）
    seq = "/".join(
        (p or "").strip() for p in parts[: feishu_at - 3] if (p or "").strip()
    )
    return {
        "demand": demand,
        "module": module,
        "period": period,
        "channel": FEISHU_FERRY_CHANNEL,
        "seq": seq,
    }


def parse_ferry_body_meta(body_text: str) -> dict[str, str]:
    body = body_text or ""
    start = body.find(FERRY_META_BEGIN)
    if start < 0:
        return {}
    end = body.find(FERRY_META_END, start)
    if end < 0:
        return {}
    block = body[start + len(FERRY_META_BEGIN) : end]
    fields: dict[str, str] = {}
    for line in block.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        match = _META_KV.match(line)
        if match:
            fields[match.group(1)] = match.group(2).strip()
    return fields


def strip_ferry_meta(body_text: str) -> str:
    body = body_text or ""
    start = body.find(FERRY_META_BEGIN)
    if start < 0:
        return body.strip()
    end = body.find(FERRY_META_END, start)
    if end < 0:
        return body.strip()
    return body[end + len(FERRY_META_END) :].strip()


def build_ferry_body(
    content: str,
    *,
    feishu_chat: str = "",
    demand_code: str = "",
    module: str = "",
    period: str = "",
) -> str:
    lines = [FERRY_META_BEGIN]
    if demand_code:
        lines.append(f"DEMAND_CODE={demand_code}")
    if module:
        lines.append(f"MODULE={module}")
    if period:
        lines.append(f"PERIOD={period}")
    chat = (feishu_chat or "").strip()
    if chat:
        lines.append(f"FEISHU_CHAT={chat}")
    lines.append(FERRY_META_END)
    lines.append("")
    text = (content or "").strip()
    if text:
        lines.append(text)
    return "\n".join(lines)


def ferry_subject(demand_prefix: str, module: str, start: str, end: str) -> str:
    prefix = (demand_prefix or "[FZ-84]").strip()
    return f"{prefix}[{module}][{start}~{end}][{FEISHU_FERRY_CHANNEL}]"


def chat_id_from_ferry_mail(subject: str, body_text: str = "", *, fixed_chat: str = "") -> str:
    fixed = (fixed_chat or "").strip()
    if fixed:
        return fixed
    if not is_feishu_ferry_subject(subject):
        return ""
    meta = parse_ferry_body_meta(body_text)
    chat = (meta.get("FEISHU_CHAT") or "").strip()
    if chat:
        return chat
    parts = _BRACKET_PARTS.findall((subject or "").strip())
    if len(parts) > 4:
        legacy = (parts[4] or "").strip()
        if legacy:
            return legacy
    return ""