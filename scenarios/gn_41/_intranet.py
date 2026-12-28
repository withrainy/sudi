# -*- coding: utf-8 -*-
"""GN-41 内网：登录新一代 → 下载/制表/直发邮件（每周五）。"""
from __future__ import annotations

import os
import shutil
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_41._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_41._const import DEMAND, SCENE_NAME
from sudi_rpa.scenarios.gn_41._disk import is_ready, plan_data_dates, scene_day_dir
from sudi_rpa.scenarios.gn_41._workorder import resolve_stat_range


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    dates = plan_data_dates(config)
    items = []
    for d in dates:
        start, end = resolve_stat_range(d)
        items.append({
            "start_date": start.strftime("%Y-%m-%d"),
            "end_date": end.strftime("%Y-%m-%d"),
            "data_date": d,
        })
    return items


def plan_need_browser(entry: str, params) -> bool:
    items = plan_work_items(entry, params)
    if items:
        slog.info("GN-41 预判需浏览器：待跑 %d 周", len(items))
        return True
    slog.info("GN-41 预判无需浏览器：近窗已齐")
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

        open_url = getattr(webClient, "open_url", None) or getattr(webClient, "open", None)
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


def _handler(config: IntranetConfig):
    from sudi_rpa.scenarios.gn_41._workorder import Gn41Handler

    set_root_dir(config.root_dir)
    h = Gn41Handler(
        task_id=DEMAND,
        frequency="每周五",
        sequence_no=41,
        username="",
        recipients=list(config.target_emails),
        org_code=config.org_code,
    )
    h.mail_config = dict(config.mail or {})
    h.scene_name = SCENE_NAME
    return h


def _clear_force_outputs(folder: str) -> None:
    """手工指定日期=重下重做重发：标记、原始表、结果表、查询结果页一起清掉。"""
    if not folder or not os.path.isdir(folder):
        return
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if os.path.isfile(path) and (
                name in ("ready.flag", "processed.flag", "downloaded.flag")
                or name.lower().endswith((".xls", ".xlsx"))
                or name.startswith("GN-41-查询结果-")):
            os.remove(path)
    mail_dir = os.path.join(folder, ".mail_sent")
    if os.path.isdir(mail_dir):
        shutil.rmtree(mail_dir, ignore_errors=True)


def _run_one_day(config: IntranetConfig, data_date: str, *, logged_in: list[bool]) -> dict[str, Any]:
    start, end = resolve_stat_range(data_date)
    start_s, end_s = start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")
    force = bool(config.data_dates)
    if force:
        _clear_force_outputs(scene_day_dir(config.work_dir, data_date))
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "周五 %s（统计 %s～%s）已就绪，跳过" % (data_date, start_s, end_s),
            "start_date": start_s,
            "end_date": end_s,
            "work_dir": config.work_dir,
        }
    if not logged_in[0]:
        ensure_logged_in(config)
        logged_in[0] = True
    handler = _handler(config)
    # 未就绪的重跑要重新制表：process() 见到 processed.flag 会跳过并清空正文信息
    processed = os.path.join(scene_day_dir(config.work_dir, data_date), "processed.flag")
    if os.path.isfile(processed):
        os.remove(processed)
    try:
        if not handler.is_download_complete(data_date):
            status = handler.download(data_date)
            slog.info("GN-41 下载 friday=%s stat=%s～%s status=%s", data_date, start_s, end_s, status)
            handler.mark_download_complete(data_date)
        proc = handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
        ok = mail_status != "failed"
        if ok:
            # 发信成功才算完成；失败时下次留空运行会补发，不重新下载
            handler.mark_ready(data_date)
        return {
            "ok": ok,
            "code": "success" if ok else "mail_error",
            "message": "GN-41 完成 friday=%s stat=%s～%s mail=%s output=%s"
            % (data_date, start_s, end_s, mail_status, (proc or {}).get("output_path")),
            "start_date": start_s,
            "end_date": end_s,
            "work_dir": config.work_dir,
            "ferry_status": mail_status,
        }
    except LoginError:
        raise
    except Exception as exc:
        slog.error("GN-41 失败 friday=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "GN-41 失败 friday=%s: %s" % (data_date, exc),
            "start_date": start_s,
            "end_date": end_s,
            "work_dir": config.work_dir,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("GN-41 近窗已齐，无需执行")
            return []
        slog.info("GN-41 将执行 %d 个周五: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(_run_one_day(config, data_date, logged_in=logged_in))
            except LoginError as exc:
                slog.error("GN-41 登录失败，中止后续: %s", exc)
                start, end = resolve_stat_range(data_date)
                outcomes.append({
                    "ok": False,
                    "code": exc.code,
                    "message": str(exc),
                    "error_type": "LoginError",
                    "login_status": exc.status,
                    "start_date": start.strftime("%Y-%m-%d"),
                    "end_date": end.strftime("%Y-%m-%d"),
                    "work_dir": config.work_dir,
                })
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
