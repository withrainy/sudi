# -*- coding: utf-8 -*-
"""设计器流程参数 → 通用解析（与具体需求无关）。"""
from __future__ import annotations

import os
from typing import Any, Mapping

# runner 多步骤共用登录会话挂在 params 上的键
LOGIN_SESSION_KEY = "_sudi_login_session"


def login_kind_active(params: Mapping[str, Any], login_kind: str) -> bool:
    """本次调度是否已成功建立指定 login_kind 的登录（用于壳侧是否注销等）。"""
    session = params.get(LOGIN_SESSION_KEY)
    if not isinstance(session, dict):
        return False
    by_kind = session.get("by_login_kind")
    if not isinstance(by_kind, dict):
        return False
    return bool(by_kind.get((login_kind or "").strip()))


def first_mapping(value: Any) -> dict[str, Any]:
    if isinstance(value, list):
        for item in value:
            if isinstance(item, dict):
                return dict(item)
        return {}
    if isinstance(value, dict):
        return dict(value)
    return {}


def split_multi(value: Any) -> list[str]:
    """数组或逗号/中文逗号/分号分隔字符串 → 非空 token 列表（保序去重）。"""
    raw: list[str] = []

    def _walk(node: Any) -> None:
        if node is None:
            return
        if isinstance(node, (list, tuple)):
            for item in node:
                _walk(item)
            return
        text = str(node).strip()
        if not text:
            return
        for sep in ("，", ";", "；", "\n", "\r"):
            text = text.replace(sep, ",")
        for chunk in text.split(","):
            c = chunk.strip()
            if c:
                raw.append(c)

    _walk(value)
    seen: set[str] = set()
    out: list[str] = []
    for item in raw:
        if item in seen:
            continue
        seen.add(item)
        out.append(item)
    return out


def parse_step_codes(value: Any) -> list[str]:
    """步骤代码：单值 / 数组 / 逗号分隔 → 列表。"""
    return split_multi(value)


# runner 按步注入的当前步骤目标邮箱（tuple/list）
TARGET_EMAILS_PARAM = "_target_emails"


def _emails_one_group(value: Any) -> tuple[str, ...]:
    """单组收件人：字符串或一维数组 → 保序去重的邮箱元组。"""
    if value is None or value == "":
        return ()
    if isinstance(value, (list, tuple)):
        raw: list[str] = []
        for item in value:
            # 组内只允许标量/逗号串，不再下钻嵌套组
            if isinstance(item, (list, tuple)):
                raw.extend(split_multi(item))
            else:
                raw.extend(split_multi(item))
        seen: set[str] = set()
        out: list[str] = []
        for addr in raw:
            if addr in seen:
                continue
            seen.add(addr)
            out.append(addr)
        return tuple(out)
    return tuple(split_multi(value))


def is_nested_target_emails(value: Any) -> bool:
    """双层数组：外层按步骤对齐，内层为该步骤的收件人列表。"""
    if not isinstance(value, (list, tuple)) or not value:
        return False
    return any(isinstance(item, (list, tuple)) for item in value)


def parse_target_email_groups(value: Any) -> list[tuple[str, ...]]:
    """目标邮箱 → 组列表。

    - 单层（字符串 / 一维数组）：一组，供全部步骤共用
    - 双层数组：多组，须与步骤代码一一对应
    """
    if value is None or value == "" or value == []:
        return []
    if is_nested_target_emails(value):
        return [_emails_one_group(item) for item in value]
    group = _emails_one_group(value)
    return [group] if group else []


def resolve_target_emails(
    groups: list[tuple[str, ...]],
    step_codes: list[str],
    step_code: str,
) -> tuple[str, ...]:
    """1 组 → 全步骤共用；多组 → 与步骤代码一一对应。"""
    if not groups:
        return ()
    if len(groups) == 1:
        return groups[0]
    codes = [(c or "").strip() for c in (step_codes or []) if (c or "").strip()]
    if len(groups) != len(codes):
        raise ValueError(
            "目标邮箱为双层数组时须与步骤代码一一对应（邮箱组 %d 个，步骤 %d 个）"
            % (len(groups), len(codes))
        )
    key = (step_code or "").strip()
    try:
        idx = codes.index(key)
    except ValueError as exc:
        raise ValueError(
            "步骤代码 %r 不在本次步骤列表中，无法对齐目标邮箱" % step_code
        ) from exc
    return groups[idx]


def target_emails(value: Any) -> tuple[str, ...]:
    """兼容旧调用：单层解析为共用一组；双层多组时仅返回第一组（调度应走 resolve）。"""
    groups = parse_target_email_groups(value)
    if not groups:
        return ()
    return groups[0]


def login_info(
    params: Mapping[str, Any],
    *,
    default_base_url: str = "",
) -> tuple[str, str, str]:
    """流程参数 ``登录信息`` list[dict] 首条：平台地址、用户编号、用户密码。"""
    row = first_mapping(params.get("登录信息"))
    if row:
        base = str(row.get("平台地址") or row.get("base_url") or "").strip()
        user = str(row.get("用户编号") or row.get("user_id") or "").strip()
        pwd = str(row.get("用户密码") or row.get("password") or "").strip()
        return base or default_base_url, user, pwd
    base = str(params.get("平台地址") or "").strip()
    user = str(params.get("用户编号") or "").strip()
    pwd = str(params.get("用户密码") or "").strip()
    return base or default_base_url, user, pwd


def passthrough_date(params: Mapping[str, Any], key: str) -> str:
    """从流程参数字典读取日期字符串，不做校验（由场景负责）。"""
    return str(params.get(key) or "").strip()


def work_dir(base: str, demand_code: str) -> str:
    root = (base or "").strip()
    demand = (demand_code or "").strip()
    if not demand:
        return root or "."
    if not root:
        return demand
    return os.path.join(root, demand)