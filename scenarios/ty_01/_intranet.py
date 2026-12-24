# -*- coding: utf-8 -*-
"""TY-01 内网：批量探测新一代账号能否登录；异常账号生成 HTML 并作为邮件正文发送。"""
from __future__ import annotations

import os
import time
from datetime import datetime
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.result import run_guard
from sudi_rpa.scenarios.ty_01._config import (
    AccountCredential,
    IntranetConfig,
    config_for_entry,
)
from sudi_rpa.scenarios.ty_01._const import (
    ACCOUNT_INTERVAL_SECONDS,
    DEMAND,
    MAIL_SUBJECT_TEMPLATE,
    REPORT_FILE_NAME,
)
from sudi_rpa.scenarios.ty_01._report import build_report_html


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：有账号清单时返回一个检测批次。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    if not config.accounts:
        return []
    today = datetime.now().strftime("%Y-%m-%d")
    return [
        {
            "start_date": today,
            "end_date": today,
            "batch": "account_check",
            "account_count": len(config.accounts),
        }
    ]


def plan_need_browser(entry: str, params) -> bool:
    """兼容旧 ``browser_open_plan``；新壳以 ``plan_work_items`` 为准。"""
    items = plan_work_items(entry, params)
    if items:
        slog.info("TY-01 预判需浏览器：待检测 %d 个账号", items[0].get("account_count", 0))
        return True
    slog.info("TY-01 预判无需浏览器：无待检测账号")
    return False


def _open_login_page(home: str) -> None:
    """在每次检测前打开/刷新 CAS 登录页；壳已打开时可忽略失败。"""
    try:
        from packages.webdriver import webClient

        open_url = getattr(webClient, "open_url", None) or getattr(webClient, "open", None)
        if open_url:
            open_url(home)
    except Exception as exc:
        slog.warning("打开新一代登录页失败（若壳已打开可忽略）: %s", exc)


def _probe_account(account: AccountCredential, home: str) -> dict[str, Any]:
    from sudi_rpa.platforms.xinyidai.login import probe_login

    _open_login_page(home)
    return probe_login(
        username=account.user_id,
        password=account.password,
        org_code=account.org_code or None,
    )


def _make_row(
    index: int,
    account: AccountCredential,
    probe: dict[str, Any],
    *,
    checked_at: str = "",
) -> dict[str, Any]:
    return {
        "index": index,
        "user_id": account.user_id,
        "org_code": account.org_code,
        "remark": account.remark,
        "status": str(probe.get("status") or "probe_error"),
        "message": str(probe.get("message") or ""),
        "raw_message": str(probe.get("raw_message") or ""),
        "authenticated": probe.get("authenticated"),
        "checked_at": checked_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def check_accounts(config: IntranetConfig) -> tuple[list[dict[str, Any]], str]:
    """逐账号检测并注销；返回 (结果行, 致命错误说明)。密码不进入结果行。"""
    rows: list[dict[str, Any]] = []
    fatal = ""
    accounts = list(config.accounts)
    home = (config.home_page or HOME_PAGE).strip() or HOME_PAGE
    from sudi_rpa.platforms.xinyidai.login import logout

    for index, account in enumerate(accounts, 1):
        try:
            probe = _probe_account(account, home)
        except Exception as exc:
            slog.error("TY-01 账号 %s 检测异常: %s", account.user_id, exc)
            probe = {
                "status": "probe_error",
                "message": "检测执行异常：%s" % exc,
                "raw_message": "",
                "authenticated": False,
            }
        rows.append(_make_row(index, account, probe))

        # 无论成功还是异常，都尝试注销/清掉可能残留的登录态，避免下一个账号
        # 在已登录会话下被检测。logout() 在仍在登录页时会自行跳过。
        try:
            logout()
        except Exception as exc:
            slog.error("TY-01 账号检测后注销失败，中止后续检测: %s", exc)
            fatal = "检测后注销失败，中止后续账号检测：%s" % exc
            break

        if index < len(accounts):
            interval = float(config.interval_seconds or ACCOUNT_INTERVAL_SECONDS)
            if interval > 0:
                time.sleep(interval)

    if fatal:
        for index in range(len(rows) + 1, len(accounts) + 1):
            account = accounts[index - 1]
            rows.append(
                _make_row(
                    index,
                    account,
                    {
                        "status": "not_checked",
                        "message": fatal,
                        "raw_message": "",
                        "authenticated": False,
                    },
                )
            )
    return rows, fatal


def _send_mail(
    config: IntranetConfig,
    report_html: str,
    *,
    total: int,
    abnormal_count: int,
) -> dict[str, Any]:
    from sudi_rpa.platforms.xinyidai.mail_notify import notify

    subject = MAIL_SUBJECT_TEMPLATE.format(count=abnormal_count)
    body_text = (
        "本次共检测 %d 个新一代账号，发现 %d 个异常账号。"
        "异常账号明细见邮件 HTML 正文。" % (total, abnormal_count)
    )
    return notify(
        {
            "receiver_email": list(config.target_emails),
            "title": subject,
            "msg": body_text,
            "html": report_html,
            "file_list": [],
        },
        mail=config.mail,
    )


def _run_batch(config: IntranetConfig) -> dict[str, Any]:
    rows, fatal = check_accounts(config)
    now = datetime.now()
    generated_at = now.strftime("%Y-%m-%d %H:%M:%S")
    today = now.strftime("%Y-%m-%d")
    report_html = build_report_html(rows, generated_at=generated_at)

    folder = os.path.join(config.work_dir, now.strftime("%Y%m%d-%H%M%S"))
    os.makedirs(folder, exist_ok=True)
    report_path = os.path.join(folder, REPORT_FILE_NAME)
    with open(report_path, "w", encoding="utf-8") as handle:
        handle.write(report_html)

    total = len(rows)
    abnormal_count = sum(1 for row in rows if row.get("status") != "success")
    ok_count = total - abnormal_count
    mail_status = "skipped_no_abnormal"
    mail_error = ""
    if abnormal_count > 0:
        if not config.send_mail or not config.target_emails:
            mail_status = "skipped_no_receiver"
            slog.warning("TY-01 存在 %d 个异常账号，但未配置目标邮箱，跳过邮件", abnormal_count)
        else:
            try:
                mail_result = _send_mail(
                    config,
                    report_html,
                    total=total,
                    abnormal_count=abnormal_count,
                )
            except Exception as exc:
                mail_status = "failed"
                mail_error = str(exc)
                slog.error("TY-01 异常账号邮件发送失败: %s", exc)
            else:
                if mail_result.get("success"):
                    mail_status = "sent"
                    slog.info(
                        "TY-01 异常账号邮件已发送：abnormal=%d sent=%s",
                        abnormal_count,
                        mail_result.get("sent"),
                    )
                else:
                    mail_status = "failed"
                    mail_error = str(mail_result.get("failed") or "")
                    slog.error("TY-01 异常账号邮件部分/全部失败: %s", mail_result)

    ok = True
    code = "success"
    if fatal:
        ok = False
        code = "platform_error"
    elif mail_status == "skipped_no_receiver":
        ok = False
        code = "config_error"
    elif mail_status == "failed":
        ok = False
        code = "mail_error"

    message = (
        "TY-01 账密检测完成：共 %d 个，正常 %d 个，异常 %d 个，"
        "邮件=%s，报告=%s" % (total, ok_count, abnormal_count, mail_status, report_path)
    )
    if fatal:
        message += "；" + fatal
    if mail_error:
        message += "；邮件错误：" + mail_error
    errors = []
    if fatal:
        errors.append(fatal)
    if mail_error:
        errors.append("邮件发送失败：" + mail_error)
    outcome: dict[str, Any] = {
        "ok": ok,
        "code": code,
        "message": message,
        "start_date": today,
        "end_date": today,
        "work_dir": folder,
        "ferry_status": mail_status,
    }
    if errors:
        outcome["errors"] = errors
    return outcome


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        if not config.accounts:
            slog.info("TY-01 无待检测登录信息，无需执行")
            return []
        return [_run_batch(config)]

    return run_guard(DEMAND, "intranet", _body)
