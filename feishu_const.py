# -*- coding: utf-8 -*-
"""飞书群与外网场景开关（不走流程参数）。

新场景只改 ``FEISHU_BY_DEMAND`` 一条：群聊名 + 最早邮件日；
群凭据写在 ``FEISHU_GROUPS``。键为 DEMAND（「部门-号」，如 ``FZ-84``）。
"""
from __future__ import annotations

import datetime as dt
from typing import Any

FEISHU_GROUPS: dict[str, dict[str, str]] = {
    "FZ84服质平台工单通报RPA": {
        "app_id": "cli_aa84707adb789be9",
        "app_secret": "",  # 本地填写，勿提交真实密钥
        "chat_id": "oc_900227bdb74e593e7f542f51923b493c",
    },
}

FEISHU_BY_DEMAND: dict[str, dict[str, str]] = {
    "FZ-84": {
        "group": "FZ84服质平台工单通报RPA",
        "mail_earliest": "2026-12-08",
    },
}


def _scene(demand: str) -> dict[str, str]:
    raw = FEISHU_BY_DEMAND.get((demand or "").strip())
    return dict(raw) if isinstance(raw, dict) else {}


def group_name_for_demand(demand: str) -> str:
    return str(_scene(demand).get("group") or "").strip()


def mail_earliest_for_demand(demand: str) -> dt.date | None:
    raw = str(_scene(demand).get("mail_earliest") or "").strip()
    if not raw:
        return None
    try:
        return dt.date.fromisoformat(raw[:10])
    except ValueError:
        return None


def enabled_demands() -> set[str]:
    """飞书映射+凭据齐全，且写了合法最早邮件日的场景。"""
    out: set[str] = set()
    for demand in FEISHU_BY_DEMAND:
        d = (demand or "").strip()
        if not d:
            continue
        g = group_name_for_demand(d)
        if not g:
            continue
        cfg = FEISHU_GROUPS.get(g) or {}
        if not str(cfg.get("app_id") or "").strip():
            continue
        if not str(cfg.get("app_secret") or "").strip():
            continue
        if not str(cfg.get("chat_id") or "").strip():
            continue
        if mail_earliest_for_demand(d) is None:
            continue
        out.add(d)
    return out


def feishu_mapping(demand: str = "") -> dict[str, Any]:
    """按场景编码解析飞书配置。"""
    name = group_name_for_demand(demand) if (demand or "").strip() else ""
    cfg = FEISHU_GROUPS.get(name) if name else None
    if not isinstance(cfg, dict):
        cfg = {}
    return {
        "group_name": name,
        "app_id": str(cfg.get("app_id") or "").strip(),
        "app_secret": str(cfg.get("app_secret") or "").strip(),
        "chat_id": str(cfg.get("chat_id") or "").strip(),
    }
