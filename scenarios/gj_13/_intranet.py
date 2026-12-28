# -*- coding: utf-8 -*-
"""GJ-13 内网：登录新一代 → 下载明细 → 累积周报 → 直发邮件。"""
from __future__ import annotations

import os
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gj_13._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gj_13._const import DEMAND
from sudi_rpa.scenarios.gj_13._disk import (
    clear_week_outputs,
    plan_weeks,
    report_path,
    resolve_base_report,
    resolve_n21_report,
    week_bounds,
    week_dir,
)


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    if (entry or "").strip().lower() != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    items = []
    for week in plan_weeks(config):
        start, end = week_bounds(week)
        items.append({"start_date": start.isoformat(), "end_date": end.isoformat(),
                      "data_date": week})
    return items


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
    try:
        from packages.webdriver import webClient

        open_url = getattr(webClient, "open_url", None) or getattr(webClient, "open", None)
        if open_url:
            open_url((config.home_page or HOME_PAGE).strip() or HOME_PAGE)
    except Exception as exc:
        slog.warning("打开新一代登录页失败（若壳已打开可忽略）: %s", exc)

    status = xinyidai_login(
        username=config.user_id, password=config.password, org_code=config.org_code)
    if status != "success":
        raise_login_failed(status)
    if isinstance(session, dict):
        bucket = session.setdefault("by_login_kind", {})
        if isinstance(bucket, dict):
            bucket[LOGIN_KIND] = True
    slog.info("新一代登录成功 login_kind=%s org=%s", LOGIN_KIND, config.org_code)


def _handler(config: IntranetConfig):
    from sudi_rpa.scenarios.gj_13._handler import Gj13Handler

    set_root_dir(config.root_dir)
    handler = Gj13Handler(
        task_id=DEMAND, frequency="每周一", sequence_no=13,
        recipients=list(config.target_emails), org_code=config.org_code)
    handler.mail_config = dict(config.mail or {})
    handler.n21_root = config.n21_root
    return handler


def _run_one_week(config: IntranetConfig, week: str, logged_in: list[bool]) -> dict[str, Any]:
    start, end = week_bounds(week)
    folder = week_dir(config.work_dir, week)
    # 底稿和场景十结果缺一不可，先查再登录，避免白下一次大文件
    resolve_base_report(config.work_dir, week)
    resolve_n21_report(config.work_dir, config.n21_root, week)
    if config.data_dates:
        clear_week_outputs(config.work_dir, week)
    handler = _handler(config)
    if not handler.is_download_complete(week):
        if not logged_in[0]:
            ensure_logged_in(config)
            logged_in[0] = True
        handler.download(week)
        handler.mark_download_complete(week)
    output = report_path(folder, week)
    processed = os.path.join(folder, "processed.flag")
    if os.path.isfile(processed) and not os.path.isfile(output):
        os.remove(processed)
    handler.process(week)
    mail_status = handler.send_mail(week) if config.send_mail else "skipped"
    ok = mail_status != "failed"
    if ok:
        # 发信成功才算完成，失败时下次只补发，不重新下载制表
        handler.mark_ready(week)
    return {
        "ok": ok,
        "code": "success" if ok else "mail_error",
        "message": "GJ-13 %s～%s mail=%s output=%s" % (start, end, mail_status, output),
        "start_date": start.isoformat(),
        "end_date": end.isoformat(),
        "work_dir": config.work_dir,
        "ferry_status": mail_status,
    }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        weeks = plan_weeks(config)
        if not weeks:
            slog.info("GJ-13 当期周报已齐，无需执行")
            return []
        slog.info("GJ-13 将依次执行 %d 周: %s", len(weeks), weeks)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for week in weeks:
            start, end = week_bounds(week)
            failed = {"ok": False, "start_date": start.isoformat(), "end_date": end.isoformat(),
                      "work_dir": config.work_dir}
            try:
                outcomes.append(_run_one_week(config, week, logged_in))
            except LoginError as exc:
                outcomes.append({**failed, "code": exc.code, "message": str(exc),
                                 "error_type": "LoginError", "login_status": exc.status})
            except Exception as exc:
                outcomes.append({**failed, "code": "platform_error",
                                 "message": "GJ-13 失败 %s～%s: %s" % (start, end, exc),
                                 "error_type": type(exc).__name__,
                                 "errors_json": json_column([str(exc)])})
            if not outcomes[-1]["ok"]:
                # 下一周要以这一周为底稿，不能跳过
                slog.error("GJ-13 中止后续周：%s", outcomes[-1]["message"])
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
