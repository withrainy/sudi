# -*- coding: utf-8 -*-
"""GN-93 内网：登录 CRM → 导出表1~表14 → 生成结果工作簿 → 内网直发邮件。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.crm.const import LOGIN_KIND
from sudi_rpa.platforms.crm.login import (
    login as crm_login,
    read_user_info,
    user_info_complete,
    user_info_missing_fields,
)
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_93._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_93._const import DEMAND
from sudi_rpa.scenarios.gn_93._disk import (
    clear_scene_outputs,
    is_ready,
    plan_data_dates,
    report_month_bounds,
    scene_day_dir,
    tables_complete,
)
from sudi_rpa.scenarios.gn_93._handler import Gn93Handler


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
    """有待跑报告月且仍需平台导出时才开浏览器（仅补制表/发信不开）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return False
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
    dates = plan_data_dates(config)
    if not dates:
        slog.info("GN-93 预判无需浏览器：当期报告月已齐")
        return False
    if config.data_dates:
        slog.info("GN-93 预判需浏览器：手工指定报告月需重做 %s", dates)
        return True
    for data_date in dates:
        folder = scene_day_dir(config.work_dir, data_date)
        if not tables_complete(folder, data_date):
            slog.info("GN-93 预判需浏览器：待导出 %s", dates)
            return True
    slog.info("GN-93 预判无需浏览器：原始表已齐，仅本地制表/发信 %s", dates)
    return False


def ensure_logged_in(config: IntranetConfig) -> dict[str, Any]:
    """单次登录；失败 raise LoginError，中止后续报告月。"""
    session = config.login_session
    info = read_user_info()
    if user_info_complete(info):
        slog.info(
            "CRM 登录已生效（login_kind=%s user=%s）",
            LOGIN_KIND,
            info.get("username") or "",
        )
        if isinstance(session, dict):
            bucket = session.setdefault("by_login_kind", {})
            if isinstance(bucket, dict):
                bucket[LOGIN_KIND] = True
        return info
    if not (config.user_id or "").strip():
        raise RuntimeError("登录信息缺少用户编号")
    if config.password is None:
        raise RuntimeError("登录信息缺少用户密码")

    crm_login(
        username=config.user_id,
        password=config.password,
        home_page=config.home_page,
    )
    info = read_user_info()
    missing = user_info_missing_fields(info)
    if missing:
        raise LoginError(
            "CRM 登录成功但 sessionStorage.USER_INFO 缺少字段：%s"
            % "、".join(missing),
            status="hard_fail",
            code="login_failed",
        )
    if isinstance(session, dict):
        bucket = session.setdefault("by_login_kind", {})
        if isinstance(bucket, dict):
            bucket[LOGIN_KIND] = True
    slog.info(
        "CRM 登录成功 login_kind=%s user=%s",
        LOGIN_KIND,
        info.get("username") or config.user_id,
    )
    return info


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
        clear_scene_outputs(folder, data_date)
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": f"报告月 {start}～{end} 已就绪，跳过",
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
        }
    set_root_dir(config.root_dir)
    handler = Gn93Handler(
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
                "GN-93 下载 data_date=%s status=%s", data_date, status
            )
            handler.mark_download_complete(data_date)
        else:
            slog.info(
                "GN-93 表1~表14 原始表已齐，跳过下载 data_date=%s",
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
                        "GN-93 发信失败 data_date=%s"
                        "（原始表与结果文件已保留，下次将补发）" % data_date
                    ),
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
            "message": (
                f"GN-93 完成 报告月={start}～{end} mail={mail_status}"
            ),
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
        slog.error("GN-93 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": f"GN-93 失败 data_date={data_date}: {exc}",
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
            slog.info("GN-93 当期报告月已齐，无需执行")
            return []
        slog.info("GN-93 将执行 %d 个报告月: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_month(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error(
                    "GN-93 登录失败，中止后续报告月: %s", exc
                )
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
