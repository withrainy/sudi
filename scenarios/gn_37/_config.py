# -*- coding: utf-8 -*-
"""GN-37 Config 与流程参数 → Config。机构代码固定，不读壳里的机构代码。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    first_mapping,
    login_info,
    split_multi,
    work_dir,
)
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.gn_37._const import DEMAND, ORG_CODE


@dataclass
class IntranetConfig:
    """work_dir = 基础路径/GN-37；root_dir = 基础路径。"""

    work_dir: str
    root_dir: str
    user_id: str = ""
    password: str = ""
    org_code: str = ORG_CODE
    data_dates: tuple[str, ...] = ()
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
        raise ValueError("GN-37 仅支持入口 intranet，收到 %r" % entry)
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    root = (base or "").strip() or wd
    _base_url, user_id, password = login_info(params, default_base_url=HOME_PAGE)
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        work_dir=wd,
        root_dir=root,
        user_id=user_id,
        password=password,
        org_code=ORG_CODE,
        data_dates=_parse_data_dates(params),
        login_session=session if isinstance(session, dict) else None,
    )
