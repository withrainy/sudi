# -*- coding: utf-8 -*-
"""GN-96-2 Config 与流程参数 → MarginConfig。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    first_mapping,
    login_info,
    parse_target_email_groups,
    target_emails,
)
from sudi_rpa.platforms.ems_postage.const import LOGIN_PAGE
from sudi_rpa.scenarios.gn_96._config import _parse_data_dates
from sudi_rpa.scenarios.gn_96._margin_disk import margin_root_for_base


@dataclass
class MarginConfig:
    """work_dir = ``{基础文件夹路径}/RPA/CRM客户明细表/边际贡献客户明细报表``。"""

    work_dir: str
    root_dir: str
    user_id: str = ""
    password: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()

    data_dates: tuple[str, ...] = ()
    send_mail: bool = True
    login_session: MutableMapping[str, Any] | None = None
    home_page: str = LOGIN_PAGE


def margin_config_for_entry(
    entry: str, params: Mapping[str, Any]
) -> MarginConfig:
    entry = (entry or "").strip().lower()
    if entry != "margin":
        raise ValueError("GN-96-2 仅支持入口 margin，收到 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = margin_root_for_base(base)
    root = base or wd
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = (
            groups[0] if groups else target_emails(params.get("目标邮箱"))
        )
    base_url, user_id, password = login_info(
        params, default_base_url=LOGIN_PAGE
    )
    session = params.get(LOGIN_SESSION_KEY)
    return MarginConfig(
        work_dir=wd,
        root_dir=root,
        user_id=user_id,
        password=password,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        data_dates=_parse_data_dates(params),
        send_mail=bool(targets),
        login_session=session if isinstance(session, dict) else None,
        home_page=(base_url or LOGIN_PAGE).strip() or LOGIN_PAGE,
    )
