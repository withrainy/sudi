# -*- coding: utf-8 -*-
"""84-FZ Config 与 glv → Config（仅内网入口）。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    first_mapping,
    login_info,
    passthrough_date,
    parse_target_email_groups,
    target_emails,
    work_dir,
)
from sudi_rpa.scenarios.fz_84._const import DEFAULT_BASE_URL, DEMAND
from sudi_rpa.scenarios._fz_84_workorder import calc_window


@dataclass
class IntranetConfig:
    work_dir: str
    base_url: str = DEFAULT_BASE_URL
    user_id: str = ""
    password: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    start_date: str = ""
    end_date: str = ""
    send_ferry: bool = True
    # 多步骤共用：{"by_login_kind": {...}}，由 runner 注入
    login_session: MutableMapping[str, Any] | None = None


def manual_date_range(config: IntranetConfig) -> bool:
    start = (config.start_date or "").strip()
    end = (config.end_date or "").strip()
    if start and end:
        return True
    if start or end:
        raise ValueError("start_date 与 end_date 须同时填写或同时留空")
    return False


def resolve_date_range(config: IntranetConfig) -> tuple[str, str]:
    if manual_date_range(config):
        return (config.start_date or "").strip()[:10], (config.end_date or "").strip()[:10]
    return calc_window()


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    """将设计器流程参数字典转为内网 Config。"""
    entry = (entry or "").strip().lower()
    if entry not in ("intranet", "report", "ferry"):
        raise ValueError("84-FZ 无入口 %r（外网请用邮箱壳，不按步骤码）" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    send_ferry = entry in ("intranet", "ferry") and bool(targets)
    base_url, user_id, password = login_info(params, default_base_url=DEFAULT_BASE_URL)
    session = params.get(LOGIN_SESSION_KEY)
    login_session = session if isinstance(session, dict) else None
    return IntranetConfig(
        work_dir=wd,
        base_url=base_url,
        user_id=user_id,
        password=password,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        start_date=passthrough_date(params, "start_date"),
        end_date=passthrough_date(params, "end_date"),
        send_ferry=send_ferry,
        login_session=login_session,
    )
