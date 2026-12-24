# -*- coding: utf-8 -*-
"""TY-01 Config：批量登录信息（[{"用户编号": ..., "用户密码": ..., "机构代码": ...}]）。"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any, Mapping

from sudi_rpa.flow_params import (
    TARGET_EMAILS_PARAM,
    first_mapping,
    parse_target_email_groups,
    target_emails,
    work_dir,
)
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.ty_01._const import (
    ACCOUNT_INTERVAL_SECONDS,
    DEMAND,
)


@dataclass(frozen=True)
class AccountCredential:
    """一条待检测账密；密码不进入 repr/日志。"""

    user_id: str
    password: str = field(repr=False)
    org_code: str = ""
    remark: str = ""


@dataclass
class IntranetConfig:
    """work_dir = 基础路径/TY-01；root_dir = 基础路径。"""

    work_dir: str
    root_dir: str
    accounts: tuple[AccountCredential, ...] = ()
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    send_mail: bool = True
    home_page: str = HOME_PAGE
    interval_seconds: float = ACCOUNT_INTERVAL_SECONDS


def _parse_login_rows(value: Any) -> list[dict[str, Any]]:
    """流程参数「登录信息」→ 行字典列表；支持对象数组或单对象（兼容 JSON 字符串）。"""
    if value is None or value == "" or value == [] or value == {}:
        return []
    if isinstance(value, str):
        try:
            value = json.loads(value)
        except Exception as exc:
            raise ValueError(
                "登录信息须为对象数组，如 [{\"用户编号\": \"...\", \"用户密码\": \"...\"}]"
            ) from exc
    if isinstance(value, Mapping):
        return [dict(value)]
    if isinstance(value, (list, tuple)):
        rows: list[dict[str, Any]] = []
        for index, item in enumerate(value, 1):
            if not isinstance(item, Mapping):
                raise ValueError("登录信息第 %d 条不是对象" % index)
            rows.append(dict(item))
        return rows
    raise ValueError(
        "登录信息须为对象数组，如 [{\"用户编号\": \"...\", \"用户密码\": \"...\"}]"
    )


def _pick(row: Mapping[str, Any], *keys: str) -> str:
    for key in keys:
        value = row.get(key)
        if value is None:
            continue
        text = str(value).strip()
        if text:
            return text
    return ""


def _parse_accounts(params: Mapping[str, Any]) -> tuple[AccountCredential, ...]:
    rows = _parse_login_rows(params.get("登录信息"))
    if not rows:
        # 兼容流程参数未传数组、只在顶层传单条账密的写法。
        single = {
            key: params.get(key)
            for key in (
                "用户编号",
                "user_id",
                "用户密码",
                "password",
                "机构代码",
                "org_code",
                "备注",
                "remark",
                "note",
            )
            if params.get(key) not in (None, "")
        }
        if single:
            rows = [single]
    accounts: list[AccountCredential] = []
    for index, row in enumerate(rows, 1):
        user_id = _pick(row, "用户编号", "user_id")
        password = _pick(row, "用户密码", "password")
        org_code = _pick(row, "机构代码", "org_code")
        remark = _pick(row, "备注", "remark", "note")
        if not user_id:
            raise ValueError("登录信息第 %d 条缺少用户编号" % index)
        if not password:
            raise ValueError("登录信息第 %d 条（%s）缺少用户密码" % (index, user_id))
        accounts.append(
            AccountCredential(
                user_id=user_id,
                password=password,
                org_code=org_code,
                remark=remark,
            )
        )
    if not accounts:
        raise ValueError("登录信息为空，至少需要一条用户编号/用户密码")
    return tuple(accounts)


def _parse_target_emails(params: Mapping[str, Any]) -> tuple[str, ...]:
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        return tuple(str(x).strip() for x in injected if str(x).strip())
    groups = parse_target_email_groups(params.get("目标邮箱"))
    if groups:
        return groups[0]
    return target_emails(params.get("目标邮箱"))


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        raise ValueError("TY-01 仅支持入口 intranet，收到 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    root = (base or "").strip() or wd
    targets = _parse_target_emails(params)
    return IntranetConfig(
        work_dir=wd,
        root_dir=root,
        accounts=_parse_accounts(params),
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        send_mail=bool(targets),
    )
