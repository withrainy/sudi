# -*- coding: utf-8 -*-
"""GN-34 内网：登录新一代 → 导出明细 CSV → 直发邮件。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_34._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_34._const import DEMAND
from sudi_rpa.scenarios.gn_34._disk import (
    is_ready,
    period_dir,
    period_export_done,
    plan_periods,
)
from sudi_rpa.scenarios.gn_34._handler import Gn34Handler


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑区间列表（空=已齐）。"""
    entry = (entry or "").strip().lower()
    if entry not in ("daily", "monthly"):
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    return [
        {"start_date": start, "end_date": end}
        for start, end in plan_periods(config)
    ]


def plan_need_browser(entry: str, params) -> bool:
    """有待跑区间且仍缺平台导出时才开浏览器（仅补发邮件时不打开）。"""
    entry = (entry or "").strip().lower()
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    periods = plan_periods(config)
    if not periods:
        slog.info("GN-34 预判无需浏览器：entry=%s 已齐", entry)
        return False
    for start, end in periods:
        if not period_export_done(config.work_dir, start, end, entry):
            slog.info("GN-34 预判需浏览器：entry=%s 待导出 %s", entry, periods)
            return True
    slog.info("GN-34 预判无需浏览器：entry=%s 仅补发邮件 %s", entry, periods)
    return False


def ensure_logged_in(config: IntranetConfig) -> None:
    from sudi_rpa.platforms.xinyidai import login as xinyidai_login
    from sudi_rpa.platforms.xinyidai.login import raise_login_failed

    session = config.login_session
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(LOGIN_KIND):
        slog.info("登录已共用（login_kind=%s），本场景跳过登录", LOGIN_KIND)
        return
    if not (config.user_id or "").strip():
        raise RuntimeError("登录信息缺少用户编号")
    if config.password is None:
        raise RuntimeError("登录信息缺少用户密码")

    home = (config.home_page or HOME_PAGE).strip() or HOME_PAGE
    try:
        from packages.webdriver import webClient

        open_url = getattr(webClient, "open_url", None) or getattr(
            webClient, "open", None
        )
        if open_url:
            open_url(home)
    except Exception as exc:
        slog.warning("打开新一代登录页失败（若壳已打开可忽略）: %s", exc)

    status = xinyidai_login(
        username=config.user_id,
        password=config.password,
        org_code=config.org_code,
    )
    if status == "success":
        if isinstance(session, dict):
            bucket = session.setdefault("by_login_kind", {})
            if isinstance(bucket, dict):
                bucket[LOGIN_KIND] = True
        slog.info("新一代登录成功 login_kind=%s org=%s", LOGIN_KIND, config.org_code)
        return
    raise_login_failed(status)


def _run_one_period(
    config: IntranetConfig,
    start: str,
    end: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    folder = period_dir(config.work_dir, start, end)
    if is_ready(config.work_dir, start, end):
        return {
            "ok": True,
            "code": "success",
            "message": "区间 %s~%s 已就绪，跳过" % (start, end),
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
        }
    set_root_dir(config.root_dir)
    handler = Gn34Handler(
        entry=config.entry,
        period_start=start,
        period_end=end,
        recipients=list(config.target_emails),
        org_code=config.org_code,
    )
    handler.mail_config = dict(config.mail or {})

    try:
        export_done = period_export_done(
            config.work_dir, start, end, config.entry
        )
        if not export_done:
            if not logged_in[0]:
                ensure_logged_in(config)
                logged_in[0] = True
            if not handler.is_download_complete(handler._period_key):
                status = handler.download(handler._period_key)
                slog.info(
                    "GN-34 下载 entry=%s %s~%s status=%s",
                    config.entry,
                    start,
                    end,
                    status,
                )
                handler.mark_download_complete(handler._period_key)
        else:
            slog.info(
                "GN-34 导出已齐，补发邮件 entry=%s %s~%s",
                config.entry,
                start,
                end,
            )
        handler.process(handler._period_key)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(handler._period_key)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": "GN-34 发信失败 entry=%s %s~%s（导出已保留，下次将补发）"
                    % (config.entry, start, end),
                    "start_date": start,
                    "end_date": end,
                    "work_dir": folder,
                    "ferry_status": mail_status,
                }
        handler.mark_ready(handler._period_key)
        return {
            "ok": True,
            "code": "success",
            "message": "GN-34 完成 entry=%s %s~%s mail=%s"
            % (config.entry, start, end, mail_status),
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
            "ferry_status": mail_status,
        }
    except LoginError:
        raise
    except Exception as exc:
        slog.error(
            "GN-34 失败 entry=%s %s~%s: %s", config.entry, start, end, exc
        )
        return {
            "ok": False,
            "code": "platform_error",
            "message": "GN-34 失败 %s~%s: %s" % (start, end, exc),
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        periods = plan_periods(config)
        if not periods:
            slog.info("GN-34 无需执行 entry=%s（区间已齐）", config.entry)
            return []
        slog.info(
            "GN-34 将执行 entry=%s 共 %d 个区间: %s",
            config.entry,
            len(periods),
            periods,
        )
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for start, end in periods:
            try:
                outcomes.append(
                    _run_one_period(config, start, end, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("GN-34 登录失败，中止后续区间: %s", exc)
                outcomes.append(
                    {
                        "ok": False,
                        "code": exc.code,
                        "message": str(exc),
                        "error_type": "LoginError",
                        "login_status": exc.status,
                        "start_date": start,
                        "end_date": end,
                        "work_dir": period_dir(config.work_dir, start, end),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, config.entry, _body)
