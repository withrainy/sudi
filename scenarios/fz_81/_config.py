# -*- coding: utf-8 -*-
"""FZ-81 Config。登录、发件邮箱、目标邮箱都从壳的流程参数读。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    first_mapping,
    login_info,
    parse_target_email_groups,
    passthrough_date,
    target_emails,
    work_dir,
)
from sudi_rpa.scenarios.fz_81._const import (
    DEFAULT_BASE_URL,
    DEMAND,
    ENTRY_NAMES,
    wants_ferry,
)


@dataclass
class IntranetConfig:
    entry: str
    work_dir: str
    root_dir: str
    base_url: str = DEFAULT_BASE_URL
    user_id: str = ""
    password: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    start_date: str = ""
    end_date: str = ""
    send_ferry: bool = True
    login_session: MutableMapping[str, Any] | None = None


def manual_date_range(config: IntranetConfig) -> bool:
    start = (config.start_date or "").strip()
    end = (config.end_date or "").strip()
    if start and end:
        return True
    if start or end:
        raise ValueError("start_date 与 end_date 须同时填写或同时留空")
    return False


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    entry = (entry or "").strip().lower()
    if entry not in ENTRY_NAMES:
        raise ValueError("FZ-81 无入口 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    send_ferry = wants_ferry(entry) and bool(targets)
    base_url, user_id, password = login_info(params, default_base_url=DEFAULT_BASE_URL)
    session = params.get(LOGIN_SESSION_KEY)
    login_session = session if isinstance(session, dict) else None
    return IntranetConfig(
        entry=entry,
        work_dir=wd,
        root_dir=base,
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
