# -*- coding: utf-8 -*-
"""FZ-101 配置与流程参数 → ExtranetConfig / IntranetConfig。"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Any, Mapping, MutableMapping

try:
    from sudi_rpa.extranet_const import build_mail
except ImportError:  # pragma: no cover - 旧版 sudi_rpa 无 extranet_const
    def build_mail(address: str, password: str):  # type: ignore
        return {
            "address": (address or "").strip(),
            "password": password if password is not None else "",
            "smtp_host": "mail.ems.com.cn",
            "smtp_port": 465,
            "smtp_security": "ssl",
            "imap_host": "mail.ems.com.cn",
            "imap_port": 993,
            "imap_security": "ssl",
        }

# 外网邮箱固定配置（旧内核/旧配置曾把 SMTP 端口误写为 IMAP 993）
OUTER_MAIL_HOST = "mail.ems.com.cn"
OUTER_SMTP_PORT = 465
OUTER_IMAP_PORT = 993


def _outer_mail_defaults(address: str, password: str) -> dict[str, Any]:
    return {
        "address": address,
        "password": password,
        "smtp_host": OUTER_MAIL_HOST,
        "smtp_port": OUTER_SMTP_PORT,
        "smtp_security": "ssl",
        "imap_host": OUTER_MAIL_HOST,
        "imap_port": OUTER_IMAP_PORT,
        "imap_security": "ssl",
    }


def _normalize_outer_mail(
    mail_cfg: Mapping[str, Any], address: str, password: str
) -> dict[str, Any]:
    """外网邮箱固定 mail.ems.com.cn；强制 SMTP 465 SSL / IMAP 993 SSL。

    旧内核的 ``extranet_const.build_mail``（或旧流程参数「发件邮箱」）可能
    把 SMTP 端口配成 IMAP 的 993，导致发结果邮件连 993 超时。
    """
    merged = dict(mail_cfg or {})
    if address:
        merged["address"] = address
    if password:
        merged["password"] = password
    host = str(merged.get("smtp_host") or merged.get("SMTP主机") or "").strip()
    if not host or host.lower() == OUTER_MAIL_HOST:
        defaults = _outer_mail_defaults(address, password)
        merged.update(
            {
                "smtp_host": defaults["smtp_host"],
                "smtp_port": defaults["smtp_port"],
                "smtp_security": defaults["smtp_security"],
                "imap_host": defaults["imap_host"],
                "imap_port": defaults["imap_port"],
                "imap_security": defaults["imap_security"],
            }
        )
    return merged


from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    first_mapping,
    login_info,
    parse_target_email_groups,
    target_emails,
    work_dir,
)
from sudi_rpa.scenarios.fz_101._compat import resolve_config_path
from sudi_rpa.scenarios.fz_101._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_BASE_DIR,
    DEMAND,
    DOWNLOAD_RETRY_TIMES,
    ENTRY_NAMES,
    FEISHU_CONFIG_KEY,
    INNER_SMTP_HOST,
    INNER_SMTP_PORT,
    QUALITY_BASE_URL,
)
from sudi_rpa.scenarios.fz_101._dates import parse_iso_date


@dataclass
class ExtranetConfig:
    base_dir: str
    work_dir: str
    # 本机 feishu_config.json 完整路径
    feishu_config_path: str = ""
    # 手工指定的数据日期（yyyy-MM-dd；即表1第一个工单完结时间所在日）；空=自动取前一日消息
    data_date: str = ""
    # 测试/补跑可指定“运行日”（yyyy-MM-dd）；空=东八区今天
    run_date: str = ""
    feishu_key: str = FEISHU_CONFIG_KEY
    chat_id: str = ""
    mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    send_mail: bool = True
    retries: int = DOWNLOAD_RETRY_TIMES
    retry_delay: float = 1.0
    export_poll_interval: float = 2.0
    export_poll_times: int = 30
    message_pages: int = 0
    backfill_lookback_days: int = BACKFILL_LOOKBACK_DAYS


@dataclass
class IntranetConfig:
    entry: str
    base_dir: str
    work_dir: str
    base_url: str = QUALITY_BASE_URL
    user_id: str = ""
    password: str = ""
    # 内网直发（最终结果摆渡邮件）
    mail: dict[str, Any] = field(default_factory=dict)
    # 内网收件邮箱（IMAP，接收外网发来的结果表）
    fetch_mail: dict[str, Any] = field(default_factory=dict)
    target_emails: tuple[str, ...] = ()
    data_date: str = ""
    run_date: str = ""
    send_ferry: bool = True
    retries: int = DOWNLOAD_RETRY_TIMES
    retry_delay: float = 1.0
    scan_days: int = BACKFILL_LOOKBACK_DAYS
    login_session: MutableMapping[str, Any] | None = None


def _parse_manual_date(raw: Any) -> str:
    text = str(raw or "").strip()
    if not text:
        return ""
    day = parse_iso_date(text)
    if day is None:
        raise ValueError("数据日期格式应为 yyyy-MM-dd，收到 %r" % (raw,))
    return day.isoformat()


def _parse_run_date(raw: Any) -> str:
    text = str(raw or "").strip()
    if not text:
        return ""
    day = parse_iso_date(text)
    if day is None:
        raise ValueError("运行日期格式应为 yyyy-MM-dd，收到 %r" % (raw,))
    return day.isoformat()


def _mapping_value(value: Any) -> dict[str, Any]:
    if isinstance(value, (list, tuple)):
        for item in value:
            if isinstance(item, Mapping) and item:
                return dict(item)
        return {}
    if isinstance(value, Mapping):
        return dict(value)
    return {}


def _targets_from_params(params: Mapping[str, Any]) -> tuple[str, ...]:
    injected = params.get(TARGET_EMAILS_PARAM)
    if injected is not None:
        if isinstance(injected, str):
            return tuple(x.strip() for x in injected.split(",") if x.strip())
        return tuple(str(x).strip() for x in injected if str(x).strip())
    value = params.get("目标邮箱")
    groups = parse_target_email_groups(value)
    if groups:
        return groups[0]
    return tuple(target_emails(value))


def _outer_mail_config(params: Mapping[str, Any]) -> dict[str, Any]:
    """外网发件配置：流程参数「邮箱账号/邮箱密码」或「发件邮箱」字典。"""
    raw = _mapping_value(params.get("发件邮箱") or params.get("邮箱"))
    address = str(
        params.get("邮箱账号")
        or raw.get("address")
        or raw.get("smtp_sender")
        or ""
    ).strip()
    password = params.get("邮箱密码")
    if password in (None, ""):
        password = raw.get("password", raw.get("smtp_password", ""))
    pwd = "" if password is None else str(password)
    if not raw:
        if not address:
            return {}
        return _normalize_outer_mail(
            build_mail(address, pwd), address, pwd
        )
    merged = dict(raw)
    if address:
        merged["address"] = address
    if pwd:
        merged["password"] = pwd
    if not str(merged.get("smtp_host") or merged.get("SMTP主机") or "").strip():
        defaults = build_mail(address, pwd) if address else {}
        for key, value in defaults.items():
            merged.setdefault(key, value)
    return _normalize_outer_mail(merged, address, pwd)


def _inner_fetch_mail_config(params: Mapping[str, Any]) -> dict[str, Any]:
    raw = _mapping_value(
        params.get("收件邮箱") or params.get("接收邮箱") or params.get("收件信箱")
    )
    if not raw:
        raw = _mapping_value(params.get("发件邮箱") or params.get("邮箱"))
    if not raw:
        address = str(params.get("邮箱账号") or "").strip()
        password = params.get("邮箱密码")
        if address:
            raw = build_mail(address, "" if password is None else str(password))
    if raw and not str(
        raw.get("imap_host") or raw.get("smtp_host") or raw.get("SMTP主机") or ""
    ).strip():
        address = str(raw.get("address") or raw.get("smtp_sender") or "").strip()
        password = raw.get("password", raw.get("smtp_password", ""))
        if address:
            defaults = build_mail(address, "" if password is None else str(password))
            for key, value in defaults.items():
                raw.setdefault(key, value)
    return raw


def _inner_send_mail_config(
    params: Mapping[str, Any], fetch_mail: Mapping[str, Any]
) -> dict[str, Any]:
    raw = _mapping_value(params.get("发件邮箱") or params.get("邮箱"))
    if not raw:
        raw = {}
        address = str(
            fetch_mail.get("address") or fetch_mail.get("smtp_sender") or ""
        ).strip()
        password = fetch_mail.get("password", fetch_mail.get("smtp_password", ""))
        if address:
            raw["address"] = address
        if password not in (None, ""):
            raw["password"] = str(password)
    if not str(raw.get("address") or raw.get("smtp_sender") or "").strip():
        address = str(params.get("邮箱账号") or "").strip()
        if address:
            raw["address"] = address
    if raw.get("password") in (None, ""):
        password = params.get("邮箱密码")
        if password not in (None, ""):
            raw["password"] = str(password)
    if raw and not str(raw.get("smtp_host") or raw.get("SMTP主机") or "").strip():
        raw["smtp_host"] = INNER_SMTP_HOST
        raw.setdefault("smtp_port", INNER_SMTP_PORT)
        raw.setdefault("smtp_security", "none")
    return raw


def config_for_entry(
    entry: str, params: Mapping[str, Any]
) -> ExtranetConfig | IntranetConfig:
    """将设计器流程参数字典转为对应入口 Config。"""
    name = (entry or "").strip().lower()
    if name not in ENTRY_NAMES:
        raise ValueError(
            "FZ-101 无入口 %r（可用：%s）" % (entry, ", ".join(ENTRY_NAMES))
        )
    source = params if isinstance(params, Mapping) else {}
    base = str(source.get("基础文件夹路径") or "").strip() or DEFAULT_BASE_DIR
    wd = work_dir(base, DEMAND)

    raw_date = source.get("数据日期")
    if raw_date in (None, ""):
        raw_date = source.get("data_date")
    if raw_date in (None, ""):
        raw_date = source.get("start_date")
    data_date = _parse_manual_date(raw_date)

    run_date = source.get("运行日期")
    if run_date in (None, ""):
        run_date = source.get("run_date")
    run_date_text = _parse_run_date(run_date)

    if name == "extranet":
        direct_cfg = str(source.get("feishu_config_path") or "").strip()
        cfg_path = direct_cfg or resolve_config_path(source)
        key = str(
            source.get("飞书配置键")
            or source.get("feishu_key")
            or FEISHU_CONFIG_KEY
        ).strip() or FEISHU_CONFIG_KEY
        chat_id = str(source.get("群聊ID") or source.get("chat_id") or "").strip()
        pages = source.get("message_pages")
        try:
            message_pages = int(pages) if pages not in (None, "") else 0
        except (TypeError, ValueError):
            message_pages = 0
        mail_cfg = _outer_mail_config(source)
        targets = _targets_from_params(source)
        if not targets:
            address = str(
                mail_cfg.get("address")
                or mail_cfg.get("smtp_sender")
                or ""
            ).strip()
            if address:
                # 目标邮箱留空默认发给本账号自己，方便内网从同一收件箱取件
                targets = (address,)
        return ExtranetConfig(
            base_dir=base,
            work_dir=wd,
            feishu_config_path=cfg_path,
            data_date=data_date,
            run_date=run_date_text,
            feishu_key=key,
            chat_id=chat_id,
            mail=mail_cfg,
            target_emails=targets,
            send_mail=bool(targets),
            message_pages=message_pages,
        )

    base_url, user_id, password = login_info(
        source, default_base_url=QUALITY_BASE_URL
    )
    fetch_mail = _inner_fetch_mail_config(source)
    send_mail = _inner_send_mail_config(source, fetch_mail)
    targets = _targets_from_params(source)
    session = source.get(LOGIN_SESSION_KEY)
    return IntranetConfig(
        entry=name,
        base_dir=base,
        work_dir=wd,
        base_url=base_url or QUALITY_BASE_URL,
        user_id=user_id,
        password=password,
        mail=send_mail,
        fetch_mail=fetch_mail,
        target_emails=targets,
        data_date=data_date,
        run_date=run_date_text,
        send_ferry=bool(targets),
        login_session=session if isinstance(session, dict) else None,
    )


def ensure_work_dirs(config: Any) -> str:
    os.makedirs(config.work_dir, exist_ok=True)
    return config.work_dir
