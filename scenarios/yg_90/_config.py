# -*- coding: utf-8 -*-
"""YG-90 Config 与 glv → Config。"""
from __future__ import annotations

import datetime as dt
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
from sudi_rpa.platforms.xinyidai.const import DEFAULT_ORG_CODE, HOME_PAGE
from sudi_rpa.scenarios.yg_90._const import (
    DEMAND,
    ENTRY_OFFSET_DAYS,
    normalize_entry,
)


@dataclass
class IntranetConfig:
    """work_dir = 基础路径/YG-90；root_dir = 基础路径（数据根目录）。"""

    entry: str
    work_dir: str
    root_dir: str
    offset_days: int = 1
    user_id: str = ""
    password: str = ""
    org_code: str = DEFAULT_ORG_CODE
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    # 手工指定数据日（yyyy-MM-dd，= 文件名里的 yyyyMMdd）；空则自动补数
    data_dates: tuple[str, ...] = ()
    send_mail: bool = True
    login_session: MutableMapping[str, Any] | None = None
    home_page: str = HOME_PAGE


def _parse_data_dates(params: Mapping[str, Any]) -> tuple[str, ...]:
    """读流程参数「数据日期」：已是列表 / 逗号串均可。"""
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


def resolve_auto_entry(
    params: Mapping[str, Any],
    *,
    now: dt.datetime | None = None,
) -> str:
    """需求号 YG-90 自动入口 → 实际 t1 / t2。

    - 手工填了「数据日期」：按目标星期判断（t1 周一 / t2 周日），错填直接报错；
    - 未填：按运行时间选择（11:00 前 = T-2，11:00 起 = T-1），
      对应需求每周二 8:30 取 T-2、11:00 取 T-1 的两段流程。
    """
    from sudi_rpa.scenarios.yg_90._disk import is_target_data_date

    dates = _parse_data_dates(params)
    if dates:
        for day in dates:
            for candidate in ("t1", "t2"):
                try:
                    if is_target_data_date(day, candidate):
                        return candidate
                except ValueError:
                    continue
        raise ValueError(
            "YG-90 自动入口「数据日期」须为 T-1 目标周一或 T-2 目标周日，收到 %r"
            % (list(dates),)
        )
    current = now or dt.datetime.now()
    return "t2" if current.hour < 11 else "t1"


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    raw_entry = (entry or "").strip().lower()
    if raw_entry in ("auto", "intranet"):
        canonical = resolve_auto_entry(params)
    else:
        canonical = normalize_entry(entry)
    if not canonical:
        raise ValueError("YG-90 仅支持入口 t1 / t2（T-1 / T-2），收到 %r" % entry)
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
        ).strip() or DEFAULT_ORG_CODE
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        entry=canonical,
        work_dir=wd,
        root_dir=root,
        offset_days=ENTRY_OFFSET_DAYS[canonical],
        user_id=user_id,
        password=password,
        org_code=org,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        data_dates=_parse_data_dates(params),
        send_mail=bool(targets),
        login_session=session if isinstance(session, dict) else None,
    )
