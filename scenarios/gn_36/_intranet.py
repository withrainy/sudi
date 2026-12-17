# -*- coding: utf-8 -*-
"""GN-36 内网：登录新一代 → 按报告月导出三张原始表 / 内网直发邮件。"""
from __future__ import annotations

import os
import shutil
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_36._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_36._const import DEMAND, TABLE_KEYS
from sudi_rpa.scenarios.gn_36._disk import (
    is_ready,
    plan_data_dates,
    remove_table_files,
    report_month_bounds,
    scene_day_dir,
    tables_complete,
)
from sudi_rpa.scenarios.gn_36._handler import Gn36Handler
from sudi_rpa.scenarios.gn_36._mail_attach import archive_path


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑报告月列表（空=已齐）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    items: list[dict[str, str]] = []
    for data_date in plan_data_dates(config):
        start, end = report_month_bounds(data_date)
        items.append(
            {
                "start_date": start,
                "end_date": end,
                "data_date": data_date,
            }
        )
    return items


def plan_need_browser(entry: str, params) -> bool:
    """有待跑报告月且仍需平台导出时才开浏览器（仅补发邮件时不开）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return False
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    dates = plan_data_dates(config)
    if not dates:
        slog.info("GN-36 预判无需浏览器：当期报告月已齐")
        return False
    if config.data_dates:
        slog.info("GN-36 预判需浏览器：手工指定报告月需重做 %s", dates)
        return True
    for data_date in dates:
        folder = scene_day_dir(config.work_dir, data_date)
        if not tables_complete(folder, data_date):
            slog.info("GN-36 预判需浏览器：待导出 %s", dates)
            return True
    slog.info("GN-36 预判无需浏览器：仅补发邮件 %s", dates)
    return False


def ensure_logged_in(config: IntranetConfig) -> None:
    """单次登录；失败 raise LoginError，中止后续报告月。"""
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


def _clear_force_markers(folder: str, data_date: str) -> None:
    """手工指定报告月：清幂等标记与旧原始表，迫使重新导出/发信。"""
    if not folder or not os.path.isdir(folder):
        return
    for table_key in TABLE_KEYS:
        remove_table_files(folder, data_date, table_key)
    archive = archive_path(folder, data_date)
    if os.path.isfile(archive):
        try:
            os.remove(archive)
        except OSError:
            pass
    for name in ("ready.flag", "processed.flag", "downloaded.flag"):
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            os.remove(path)
    mail_dir = os.path.join(folder, ".mail_sent")
    if os.path.isdir(mail_dir):
        shutil.rmtree(mail_dir, ignore_errors=True)


def _run_one_month(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    start, end = report_month_bounds(data_date)
    folder = scene_day_dir(config.work_dir, data_date)
    force = bool(config.data_dates)
    if force:
        _clear_force_markers(folder, data_date)
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "报告月 %s～%s 已就绪，跳过" % (start, end),
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
        }

    set_root_dir(config.root_dir)
    handler = Gn36Handler(
        data_date=data_date,
        org_code=config.org_code,
        recipients=list(config.target_emails),
        work_dir=config.work_dir,
    )
    handler.mail_config = dict(config.mail or {})
    try:
        if not handler.is_download_complete(data_date):
            if not logged_in[0]:
                ensure_logged_in(config)
                logged_in[0] = True
            status = handler.download(data_date)
            slog.info("GN-36 下载 data_date=%s status=%s", data_date, status)
            handler.mark_download_complete(data_date)
        else:
            slog.info(
                "GN-36 三张原始表已齐，跳过下载 data_date=%s", data_date
            )
        proc = handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": "GN-36 发信失败 data_date=%s（原始表已保留，下次将补发）"
                    % data_date,
                    "start_date": start,
                    "end_date": end,
                    "data_date": data_date,
                    "work_dir": folder,
                    "ferry_status": mail_status,
                }
        handler.mark_ready(data_date)
        return {
            "ok": True,
            "code": "success",
            "message": "GN-36 完成 报告月=%s～%s mail=%s"
            % (start, end, mail_status),
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
            "ferry_status": mail_status,
        }
    except LoginError:
        raise
    except Exception as exc:  # noqa: BLE001
        # 按业务要求忽略需求 4.1 的异常邮件预警，仅返回失败 outcome。
        slog.error("GN-36 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "GN-36 失败 data_date=%s: %s" % (data_date, exc),
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("GN-36 当期报告月已齐，无需执行")
            return []
        slog.info("GN-36 将执行 %d 个报告月: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_month(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("GN-36 登录失败，中止后续报告月: %s", exc)
                start, end = report_month_bounds(data_date)
                outcomes.append(
                    {
                        "ok": False,
                        "code": exc.code,
                        "message": str(exc),
                        "error_type": "LoginError",
                        "login_status": exc.status,
                        "start_date": start,
                        "end_date": end,
                        "data_date": data_date,
                        "work_dir": scene_day_dir(config.work_dir, data_date),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
