# -*- coding: utf-8 -*-
"""新一代场景邮件通知：内网 SMTP + 调用方传入发件配置。"""
from __future__ import annotations

from typing import Any, Mapping, Sequence

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SMTP_HOST, SMTP_PORT
from sudi_rpa.toolkit import make_mail_client


def notify(
    msg_data: Mapping[str, Any] | None = None,
    *,
    mail: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """发邮件。mail 含 address/password；服务器默认内网 10.3.15.204:25。"""
    msg_data = dict(msg_data or {})
    title = str(msg_data.get("title") or "")
    body = str(msg_data.get("msg") or "")
    body_html = str(msg_data.get("html") or msg_data.get("body_html") or "")
    files = list(msg_data.get("file_list") or [])
    receiver = msg_data.get("receiver_email")
    sent: list[str] = []
    failed: list[dict[str, str]] = []
    if not receiver:
        return {"success": True, "sent": sent, "failed": failed}
    recipients: Sequence[str]
    if isinstance(receiver, str):
        recipients = [receiver]
    else:
        recipients = [str(x) for x in receiver if str(x).strip()]
    cfg = dict(mail or {})
    address = str(cfg.get("address") or cfg.get("smtp_sender") or "").strip()
    password = cfg.get("password")
    if password is None:
        password = cfg.get("smtp_password") or ""
    client_cfg = {
        "address": address,
        "password": password if password is not None else "",
        "smtp_host": str(cfg.get("smtp_host") or SMTP_HOST),
        "smtp_port": int(cfg.get("smtp_port") or SMTP_PORT),
        "smtp_security": str(cfg.get("smtp_security") or "none"),
    }
    try:
        client = make_mail_client(client_cfg)
    except Exception as exc:
        slog.error("构造邮件客户端失败: %s", exc)
        for r in recipients:
            failed.append({"channel": "email", "receiver": r, "error": str(exc)})
        return {"success": False, "sent": sent, "failed": failed}
    for r in recipients:
        try:
            client.send(
                to=r,
                subject=title,
                body_text=body,
                body_html=body_html or None,
                attachments=files,
            )
            sent.append(r)
        except Exception as exc:
            slog.error("邮件发送失败 to=%s: %s", r, exc)
            failed.append({"channel": "email", "receiver": r, "error": str(exc)})
    return {"success": not failed, "sent": sent, "failed": failed}
