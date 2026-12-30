# -*- coding: utf-8 -*-
"""GN-96-2 内网：登录寄递资费平台 → 离线下载 12 张表 → 提醒邮件（无附件）。"""
from __future__ import annotations

import time
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.ems_postage.const import LOGIN_KIND, LOGIN_PAGE
from sudi_rpa.platforms.ems_postage.login import (
    is_logged_in,
    login as postage_login,
)
from sudi_rpa.platforms.ems_postage.login_page import read_login_state
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_96._config import config_for_entry
from sudi_rpa.scenarios.gn_96._const import DEMAND
from sudi_rpa.scenarios.gn_96._margin_config import MarginConfig
from sudi_rpa.scenarios.gn_96._margin_disk import (
    clear_scene_outputs,
    is_ready,
    plan_data_dates,
    report_month_bounds,
    tables_complete,
)
from sudi_rpa.scenarios.gn_96._margin_export import (
    ensure_portal_page,
    is_ems_host,
)
from sudi_rpa.scenarios.gn_96._margin_handler import Gn96MarginHandler


def _web():
    from packages.webdriver import webClient

    return webClient


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑报告月列表（空=已齐）。"""
    entry = (entry or "").strip().lower()
    if entry != "margin":
        return []
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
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
    """有待跑报告月且仍需平台下载时才开浏览器（仅补发提醒邮件时不开）。"""
    entry = (entry or "").strip().lower()
    if entry != "margin":
        return False
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
    if not isinstance(config, MarginConfig):
        return False
    dates = plan_data_dates(config)
    if not dates:
        slog.info("GN-96-2 预判无需浏览器：当期报告月已齐")
        return False
    if config.data_dates:
        slog.info("GN-96-2 预判需浏览器：手工指定报告月需重做 %s", dates)
        return True
    for data_date in dates:
        if not tables_complete(config.work_dir, data_date):
            slog.info("GN-96-2 预判需浏览器：待下载 %s", dates)
            return True
    slog.info("GN-96-2 预判无需浏览器：原始表已齐，仅补发提醒邮件 %s", dates)
    return False


def _current_login_state() -> dict[str, Any]:
    try:
        return read_login_state() or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("GN-96-2 读取寄递资费平台登录状态失败：%s", exc)
        return {}


def _ems_logged_in(state: dict[str, Any]) -> bool:
    if not state:
        return False
    url = str(state.get("url") or "")
    if not is_ems_host(url):
        return False
    return bool(state.get("logged_in") and not state.get("on_login_page"))


def _mark_logged_in(session) -> None:
    if isinstance(session, dict):
        bucket = session.setdefault("by_login_kind", {})
        if isinstance(bucket, dict):
            bucket[LOGIN_KIND] = True


def _wait_login_page(timeout: float = 20.0) -> None:
    deadline = time.time() + timeout
    while time.time() < deadline:
        state = _current_login_state()
        url = str(state.get("url") or "")
        if is_ems_host(url) and state.get("ready") == "complete":
            if state.get("has_account") or state.get("has_password"):
                return
            if state.get("logged_in"):
                return
        time.sleep(0.5)


def ensure_logged_in(config: MarginConfig) -> dict[str, Any]:
    """单次登录；失败 raise LoginError，中止后续报告月。"""
    session = config.login_session
    state = _current_login_state()
    if _ems_logged_in(state):
        slog.info(
            "寄递资费平台登录已生效（login_kind=%s url=%s）",
            LOGIN_KIND,
            state.get("url") or "",
        )
        _mark_logged_in(session)
        return {}

    # 当前可能还停在其它平台（如壳默认打开的 CRM 页面）。先切到本平台页面；
    # 若已在登录页（#username/#password）则直接沿用，不打断登录表单。
    on_ems = is_ems_host(str(state.get("url") or ""))
    on_login_form = bool(
        on_ems
        and (state.get("has_account") or state.get("has_password"))
    )
    if on_ems and not on_login_form and not state.get("has_login"):
        # 10.3.51.208 离线下载页等页面 read_login_state 不一定识别为已登录，
        # 用 portal 菜单页探测一次：能进菜单说明会话仍有效。
        try:
            ensure_portal_page(timeout=30)
            if _ems_logged_in(_current_login_state()):
                slog.info(
                    "寄递资费平台登录已生效（portal 探测通过）"
                )
                _mark_logged_in(session)
                return {}
        except LoginError:
            state = _current_login_state()
        except Exception as exc:  # noqa: BLE001
            slog.warning("GN-96-2 portal 会话探测失败：%s", exc)
            state = _current_login_state()

    if not on_ems or state.get("logged_in"):
        # 不在本平台，或其它平台页面被误判：显式打开寄递资费登录页。
        target = (config.home_page or LOGIN_PAGE).strip() or LOGIN_PAGE
        try:
            _web().open(target)
        except Exception as exc:  # noqa: BLE001
            slog.warning("GN-96-2 打开寄递资费登录页失败：%s", exc)
        _wait_login_page()

    if not (config.user_id or "").strip():
        raise RuntimeError("登录信息缺少用户编号")
    if config.password is None:
        raise RuntimeError("登录信息缺少用户密码")

    postage_login(
        username=config.user_id,
        password=config.password,
        home_page=(config.home_page or LOGIN_PAGE).strip() or LOGIN_PAGE,
    )
    state = _current_login_state()
    if not _ems_logged_in(state) and not is_logged_in():
        raise LoginError(
            "寄递资费平台登录后仍未进入系统",
            status="hard_fail",
            code="login_failed",
        )
    _mark_logged_in(session)
    slog.info(
        "寄递资费平台登录成功 login_kind=%s url=%s",
        LOGIN_KIND,
        state.get("url") or "",
    )
    return {}


def _run_one_month(
    config: MarginConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    start, end = report_month_bounds(data_date)
    force = bool(config.data_dates)
    if force:
        clear_scene_outputs(config.work_dir, data_date)
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": f"报告月 {start}～{end} 已就绪，跳过",
            "start_date": start,
            "end_date": end,
            "work_dir": config.work_dir,
        }
    set_root_dir(config.root_dir)
    handler = Gn96MarginHandler(
        data_date=data_date,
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
            slog.info(
                "GN-96-2 下载 data_date=%s status=%s", data_date, status
            )
            handler.mark_download_complete(data_date)
        else:
            slog.info(
                "GN-96-2 12 张边际贡献客户明细表已齐，跳过下载 data_date=%s",
                data_date,
            )
        handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": (
                        "GN-96-2 发信失败 data_date=%s"
                        "（原始表已保留，下次将补发提醒）" % data_date
                    ),
                    "start_date": start,
                    "end_date": end,
                    "work_dir": config.work_dir,
                    "ferry_status": mail_status,
                }
        handler.mark_ready(data_date)
        return {
            "ok": True,
            "code": "success",
            "message": (
                f"GN-96-2 完成 报告月={start}～{end} mail={mail_status}"
            ),
            "start_date": start,
            "end_date": end,
            "work_dir": config.work_dir,
            "ferry_status": mail_status,
        }
    except LoginError:
        raise
    except Exception as exc:  # noqa: BLE001
        # 按业务要求忽略需求 4.1 的异常邮件预警，仅返回失败 outcome。
        slog.error("GN-96-2 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": f"GN-96-2 失败 data_date={data_date}: {exc}",
            "start_date": start,
            "end_date": end,
            "work_dir": config.work_dir,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_margin(config: MarginConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("GN-96-2 当期报告月已齐，无需执行")
            return []
        slog.info("GN-96-2 将执行 %d 个报告月: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_month(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("GN-96-2 登录失败，中止后续报告月: %s", exc)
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
                        "work_dir": config.work_dir,
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, "margin", _body)
