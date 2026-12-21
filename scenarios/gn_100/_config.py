# -*- coding: utf-8 -*-
"""GN-100 Config 与流程参数 → Config。机构代码默认 00003500。"""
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
from sudi_rpa.scenarios.gn_100._const import DEMAND, ORG_CODE


@dataclass
class IntranetConfig:
    """work_dir = 基础路径/GN-100；root_dir = 基础路径（数据根目录）。"""

    work_dir: str
    root_dir: str
    user_id: str = ""
    password: str = ""
    org_code: str = ORG_CODE
    # 量收分析应用链接上的 user_code，默认取登录用户编号
    report_user_code: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    # 手工指定数据日（yyyy-MM-dd）；空则自动取昨日并按近窗补数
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
    if entry != "intranet":
        raise ValueError("GN-100 仅支持入口 intranet，收到 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    root = (base or "").strip() or wd
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    # 登录信息：平台地址可忽略（新一代写死）；用户编号/密码必填
    _base_url, user_id, password = login_info(params, default_base_url=HOME_PAGE)
    # 机构代码：需求固定选择 00003500，流程参数可覆盖
    org = str(params.get("org_code") or params.get("机构代码") or "").strip()
    login_row = first_mapping(params.get("登录信息"))
    if not org:
        org = str(
            login_row.get("机构代码") or login_row.get("org_code") or ""
        ).strip() or ORG_CODE
    report_user_code = str(params.get("user_code") or "").strip() or user_id
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        work_dir=wd,
        root_dir=root,
        user_id=user_id,
        password=password,
        org_code=org,
        report_user_code=report_user_code,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        data_dates=_parse_data_dates(params),
        send_mail=bool(targets),
        login_session=session if isinstance(session, dict) else None,
    )
