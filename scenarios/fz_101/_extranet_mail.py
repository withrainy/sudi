# -*- coding: utf-8 -*-
"""FZ-101 外网 → 内网：结果表通过外网邮箱发送。"""
from __future__ import annotations

import datetime as dt
import os
import time
from typing import Any, Mapping

from sudi_rpa import logger as slog
from sudi_rpa.toolkit import make_mail_client
from sudi_rpa.scenarios.fz_101._const import (
    EXTRANET_MAIL_BODY_TEMPLATE,
    EXTRANET_MAIL_SUBJECT_TEMPLATE,
)
from sudi_rpa.scenarios.fz_101._disk import (
    is_intranet_mail_sent,
    mark_intranet_mail_sent,
    result1_name,
    result2_name,
)


def mail_subject(data_date: str) -> str:
    return EXTRANET_MAIL_SUBJECT_TEMPLATE.format(data_date=data_date)


def mail_body(data_date: str) -> str:
    return EXTRANET_MAIL_BODY_TEMPLATE.format(data_date=data_date)


def result_attachments(date_dir_path: str, data_date: str) -> list[str]:
    return [
        os.path.join(date_dir_path, result1_name(data_date)),
        os.path.join(date_dir_path, result2_name(data_date)),
    ]


def mail_address(config: Any) -> str:
    mail_cfg = dict(getattr(config, "mail", {}) or {})
    return str(
        mail_cfg.get("address") or mail_cfg.get("smtp_sender") or ""
    ).strip()


def resolve_targets(config: Any) -> tuple[str, ...]:
    """目标邮箱留空时默认发给邮箱账号自己。"""
    targets = tuple(getattr(config, "target_emails", ()) or ())
    if targets:
        return targets
    address = mail_address(config)
    return (address,) if address else ()


def send_results_mail(
    config: Any,
    date_dir_path: str,
    data_date: str,
    *,
    force: bool = False,
    mail_client: Any = None,
) -> dict[str, Any]:
    """发送两张结果表到内网邮箱；成功后写 ``.intranet_mail_done.json``。"""
    subject = mail_subject(data_date)
    attachments = result_attachments(date_dir_path, data_date)
    targets = resolve_targets(config)
    if not getattr(config, "send_mail", False) or not targets:
        return {
            "ok": True,
            "status": "skipped",
            "code": "skipped",
            "subject": "",
            "attachments": [],
            "message": "未配置目标邮箱，跳过结果邮件",
        }
    if not force and is_intranet_mail_sent(date_dir_path):
        return {
            "ok": True,
            "status": "skipped",
            "code": "skipped",
            "subject": subject,
            "attachments": attachments,
            "message": "结果邮件已发送过，跳过",
        }
    missing = [path for path in attachments if not os.path.isfile(path)]
    if missing:
        return {
            "ok": False,
            "status": "failed",
            "code": "mail_error",
            "subject": subject,
            "attachments": attachments,
            "message": "结果文件缺失，无法发送邮件：%s" % "、".join(missing),
        }
    mail_cfg = dict(getattr(config, "mail", {}) or {})
    address = mail_address(config)
    if not address:
        return {
            "ok": False,
            "status": "failed",
            "code": "config_error",
            "subject": subject,
            "attachments": attachments,
            "message": "未配置发件邮箱（邮箱账号/发件邮箱）",
        }

    body = mail_body(data_date)
    attempts = max(1, int(getattr(config, "retries", 1) or 1))
    delay = max(0.0, float(getattr(config, "retry_delay", 0) or 0))
    errors: list[str] = []
    for attempt in range(1, attempts + 1):
        try:
            client = mail_client or make_mail_client(mail_cfg)
            client.send(
                subject,
                body_text=body,
                attachments=attachments,
                to=list(targets),
            )
            mark_intranet_mail_sent(
                date_dir_path,
                {
                    "subject": subject,
                    "attachments": [os.path.basename(p) for p in attachments],
                    "targets": list(targets),
                    "finished_at": dt.datetime.now()
                    .astimezone()
                    .isoformat(timespec="seconds"),
                },
            )
            slog.info(
                "FZ-101 结果邮件已发送 subject=%s attachments=%s to=%s",
                subject,
                [os.path.basename(p) for p in attachments],
                list(targets),
            )
            return {
                "ok": True,
                "status": "sent",
                "code": "success",
                "subject": subject,
                "attachments": attachments,
                "message": "结果邮件已发送到 %s" % "、".join(targets),
            }
        except Exception as exc:
            errors.append(
                "第%d次：%s: %s" % (attempt, type(exc).__name__, exc)
            )
            slog.warning(
                "FZ-101 结果邮件发送失败（第%s/%s次）：%s",
                attempt,
                attempts,
                exc,
            )
            if attempt < attempts:
                time.sleep(delay)
    return {
        "ok": False,
        "status": "failed",
        "code": "mail_error",
        "subject": subject,
        "attachments": attachments,
        "message": "结果邮件发送失败（已重试 %s 次）：%s"
        % (attempts, errors[-1] if errors else ""),
    }


def send_pending_mails(
    config: Any, outcomes: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    """对已就绪但尚未发邮件的数据日补发结果邮件，并合并进 outcome。"""
    from sudi_rpa.result import json_column
    from sudi_rpa.scenarios.fz_101._disk import (
        date_dir,
        ready_data_dates,
    )

    if not getattr(config, "send_mail", False) or not resolve_targets(config):
        return outcomes
    manual_date = str(getattr(config, "data_date", "") or "").strip()
    ready = ready_data_dates(config.work_dir)
    if manual_date:
        pending = [manual_date] if manual_date in ready else []
    else:
        pending = [
            day
            for day in sorted(ready)
            if not is_intranet_mail_sent(date_dir(config.work_dir, day))
        ]
    if not pending:
        return outcomes

    for day in pending:
        folder = date_dir(config.work_dir, day)
        mail_result = send_results_mail(
            config, folder, day, force=bool(manual_date)
        )
        existing = None
        for item in outcomes:
            if (
                str(item.get("start_date") or "") == day
                or str(item.get("work_dir") or "") == folder
            ):
                existing = item
                break
        status = mail_result.get("status") or "failed"
        if existing is None:
            item = {
                "ok": bool(mail_result.get("ok")),
                "code": str(mail_result.get("code") or "success"),
                "message": mail_result.get("message") or "",
                "work_dir": folder,
                "start_date": day,
                "end_date": day,
                "ferry_status": status,
                "ferry_count": 1 if status == "sent" else 0,
            }
            if mail_result.get("subject"):
                item["ferry_subjects_json"] = json_column(
                    [mail_result["subject"]]
                )
            if not mail_result.get("ok") and mail_result.get("message"):
                item["errors_json"] = json_column([mail_result["message"]])
            outcomes.append(item)
            continue
        existing["ferry_status"] = status
        existing["ferry_count"] = 1 if status == "sent" else 0
        if mail_result.get("subject"):
            existing["ferry_subjects_json"] = json_column(
                [mail_result["subject"]]
            )
        base_message = str(existing.get("message") or "")
        extra = str(mail_result.get("message") or "")
        if status == "sent":
            existing["message"] = (base_message + "；" + extra).strip("；")
        elif status == "skipped":
            # 已发过或无目标邮箱：保持成功，仅补记说明
            if extra:
                existing["message"] = (base_message + "；" + extra).strip("；")
        else:
            existing["ok"] = False
            existing["code"] = str(mail_result.get("code") or "mail_error")
            existing["message"] = (
                base_message + "；" + (extra or "结果邮件发送失败")
            ).strip("；")
            existing["errors_json"] = json_column([extra or "结果邮件发送失败"])
    return outcomes
