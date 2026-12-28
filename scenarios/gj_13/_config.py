# -*- coding: utf-8 -*-
"""GJ-13 Config 与流程参数 → Config。"""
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
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gj_13._const import (
    DEFAULT_ORG_CODE,
    DEMAND,
    N21_DEFAULT_ROOT,
    N21_ROOT_PARAM,
)


@dataclass
class IntranetConfig:
    work_dir: str
    root_dir: str
    user_id: str = ""
    password: str = ""
    org_code: str = DEFAULT_ORG_CODE
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    data_dates: tuple[str, ...] = ()
    send_mail: bool = True
    login_session: MutableMapping[str, Any] | None = None
    home_page: str = HOME_PAGE
    n21_root: str = N21_DEFAULT_ROOT


def _parse_data_dates(params: Mapping[str, Any]) -> tuple[str, ...]:
    raw = params.get("数据日期")
    items = raw if isinstance(raw, (list, tuple)) else split_multi(raw)
    out: list[str] = []
    for item in items:
        day = str(item).strip()[:10]
        if day and day not in out:
            out.append(day)
    return tuple(out)


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        raise ValueError("GJ-13 仅支持入口 intranet，收到 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    _base_url, user_id, password = login_info(params, default_base_url=HOME_PAGE)
    login_row = first_mapping(params.get("登录信息"))
    org = ""
    for value in (params.get("org_code"), params.get("机构代码"),
                  login_row.get("机构代码"), login_row.get("org_code")):
        org = str(value or "").strip()
        if org:
            break
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        work_dir=wd,
        root_dir=base or wd,
        user_id=user_id,
        password=password,
        org_code=org or DEFAULT_ORG_CODE,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=tuple(targets),
        data_dates=_parse_data_dates(params),
        send_mail=bool(targets),
        login_session=session if isinstance(session, dict) else None,
        n21_root=str(params.get(N21_ROOT_PARAM) or "").strip() or N21_DEFAULT_ROOT,
    )
