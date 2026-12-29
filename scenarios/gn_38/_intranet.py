# -*- coding: utf-8 -*-
"""GN-38 内网：登录寄递资费管理平台 → 事后优先/事中回退下载 → 四表合并 → 发信。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.ems_postage.const import LOGIN_KIND
from sudi_rpa.platforms.ems_postage.login import (
    is_logged_in,
    login as postage_login,
)
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_38._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_38._const import DEMAND
from sudi_rpa.scenarios.gn_38._disk import (
    clear_scene_outputs,
    download_complete,
    is_ready,
    plan_data_dates,
    read_mode,
    report_month_bounds,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_38._handler import Gn38Handler


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑报告月列表（空=已齐）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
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
    """有原始表缺口且仍需平台取数时才开浏览器（仅补合并/发信时不开）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return False
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
    dates = plan_data_dates(config)
    if not dates:
        slog.info("GN-38 预判无需浏览器：当期报告月已齐")
        return False
    if config.data_dates:
        slog.info("GN-38 预判需浏览器：手工指定报告月需重做 %s", dates)
        return True
    for data_date in dates:
        folder = scene_day_dir(config.work_dir, data_date)
        if not download_complete(folder, data_date):
            slog.info("GN-38 预判需浏览器：待导出 %s", dates)
            return True
    slog.info("GN-38 预判无需浏览器：原始表已齐，仅补合并/发信 %s", dates)
    return False


def ensure_logged_in(config: IntranetConfig) -> dict[str, Any]:
    """单次登录；失败 raise LoginError，中止后续报告月。"""
    session = config.login_session
    if is_logged_in():
        slog.info("寄递资费平台登录已生效（login_kind=%s）", LOGIN_KIND)
        if isinstance(session, dict):
            bucket = session.setdefault("by_login_kind", {})
            if isinstance(bucket, dict):
                bucket[LOGIN_KIND] = True
        return {}
    if not (config.user_id or "").strip():
        raise RuntimeError("登录信息缺少用户编号")
    if config.password is None:
        raise RuntimeError("登录信息缺少用户密码")

    postage_login(
        username=config.user_id,
        password=config.password,
        home_page=config.home_page,
    )
    if not is_logged_in():
        raise LoginError(
            "寄递资费平台登录后仍未进入系统",
            status="hard_fail",
            code="login_failed",
        )
    if isinstance(session, dict):
        bucket = session.setdefault("by_login_kind", {})
        if isinstance(bucket, dict):
            bucket[LOGIN_KIND] = True
    slog.info("寄递资费平台登录成功 login_kind=%s", LOGIN_KIND)
    return {}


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
        clear_scene_outputs(config.work_dir, data_date)
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": f"报告月 {start}～{end} 已就绪，跳过",
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
        }
    set_root_dir(config.root_dir)
    handler = Gn38Handler(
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
            slog.info("GN-38 下载 data_date=%s status=%s", data_date, status)
            handler.mark_download_complete(data_date)
        else:
            slog.info(
                "GN-38 四张原始表已齐，跳过下载 data_date=%s", data_date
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
                        "GN-38 发信失败 data_date=%s"
                        "（原始数据与合并文件已保留，下次将补发）" % data_date
                    ),
                    "start_date": start,
                    "end_date": end,
                    "work_dir": folder,
                    "ferry_status": mail_status,
                }
        handler.mark_ready(data_date)
        mode = read_mode(folder)
        return {
            "ok": True,
            "code": "success",
            "message": (
                f"GN-38 完成 报告月={start}～{end} mode={mode} mail={mail_status}"
            ),
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
            "ferry_status": mail_status,
        }
    except LoginError:
        raise
    except Exception as exc:  # noqa: BLE001
        # 按业务要求忽略需求 4.1 的异常邮件预警，仅返回失败 outcome。
        slog.error("GN-38 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": f"GN-38 失败 data_date={data_date}: {exc}",
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("GN-38 当期报告月已齐，无需执行")
            return []
        slog.info("GN-38 将执行 %d 个报告月: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_month(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("GN-38 登录失败，中止后续报告月: %s", exc)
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
                        "work_dir": scene_day_dir(
                            config.work_dir, data_date
                        ),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
