# -*- coding: utf-8 -*-
"""SC-21 Config 与流程参数 → Config。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    first_mapping,
    login_info,
    parse_target_email_groups,
    split_multi,
    target_emails,
    work_dir,
)
from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.sc_21._const import WORK_DIR_NAME_BY_ENTRY


@dataclass
class IntranetConfig:
    """work_dir = 基础路径/<步骤码>（SC-21-月报 / SC-21-周报 / SC-21-周报-月度）；root_dir = 基础路径。"""

    work_dir: str
    root_dir: str
    user_id: str = ""
    password: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()

    data_dates: tuple[str, ...] = ()
    send_mail: bool = True
    login_session: MutableMapping[str, Any] | None = None
    home_page: str = HOME_PAGE


def _parse_data_dates(params: Mapping[str, Any]) -> tuple[str, ...]:
    raw = params.get("数据日期")
    if isinstance(raw, (list, tuple)):
        items = [str(x).strip()[:10] for x in raw if str(x).strip()]
    else:
        items = [p[:10] for p in split_multi(raw)]
    seen: set[str] = set()
    out: list[str] = []
    for day in items:
        if len(day) < 10 or day in seen:
            continue
        seen.add(day)
        out.append(day)
    return tuple(out)


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    entry = (entry or "").strip().lower()
    if entry not in ("intranet", "weekly", "weekly_monthly"):
        raise ValueError(
            "SC-21 仅支持入口 intranet / weekly / weekly_monthly，收到 %r" % entry
        )
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, WORK_DIR_NAME_BY_ENTRY[entry])
    root = (base or "").strip() or wd
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(
            str(x).strip() for x in injected if str(x).strip()
        )
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    _base_url, user_id, password = login_info(params, default_base_url=HOME_PAGE)
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        work_dir=wd,
        root_dir=root,
        user_id=user_id,
        password=password,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        data_dates=_parse_data_dates(params),
        send_mail=bool(targets),
        login_session=session if isinstance(session, dict) else None,
    )
