# -*- coding: utf-8 -*-
"""FZ-97 Config 与 glv → Config（仅内网入口）。"""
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
from sudi_rpa.scenarios.fz_97._const import (
    DEFAULT_BASE_URL,
    DEMAND,
    ENTRY_NAMES,
)
from sudi_rpa.scenarios.fz_97._dates import calc_window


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
    send_mail: bool = True
    entry: str = "intranet"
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
    """手工起止（目标查询窗口）优先；否则固定取上周一~上周日（上周自然周）。"""
    if manual_date_range(config):
        start = (config.start_date or "").strip()[:10]
        end = (config.end_date or "").strip()[:10]
        # 仅做格式校验，不自动对齐/改写业务日期（错填就报错）
        import datetime as _dt

        s = _dt.date.fromisoformat(start)
        e = _dt.date.fromisoformat(end)
        if e < s:
            raise ValueError("end_date 早于 start_date: %s ~ %s" % (start, end))
        return start, end
    return calc_window()


def config_for_entry(entry: str, params: Mapping[str, Any]) -> IntranetConfig:
    """将设计器流程参数字典转为内网 Config。"""
    name = (entry or "").strip().lower()
    if name not in ENTRY_NAMES:
        raise ValueError(
            "FZ-97 无入口 %r（可用：%s）" % (entry, ", ".join(ENTRY_NAMES))
        )
    base = str(params.get("基础文件夹路径") or "").strip()
    wd = work_dir(base, DEMAND)
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        if isinstance(injected, str):
            targets = tuple(x.strip() for x in injected.split(",") if x.strip())
        else:
            targets = tuple(str(x).strip() for x in injected if str(x).strip())
    else:
        groups = parse_target_email_groups(params.get("目标邮箱"))
        targets = groups[0] if groups else target_emails(params.get("目标邮箱"))
    send_mail = name in ("intranet", "mail", "ferry") and bool(targets)
    base_url, user_id, password = login_info(params, default_base_url=DEFAULT_BASE_URL)
    session = params.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        work_dir=wd,
        base_url=base_url,
        user_id=user_id,
        password=password,
        mail=first_mapping(params.get("发件邮箱") or params.get("邮箱")),
        target_emails=targets,
        start_date=passthrough_date(params, "start_date"),
        end_date=passthrough_date(params, "end_date"),
        send_mail=send_mail,
        entry=name,
        login_session=session if isinstance(session, dict) else None,
    )
