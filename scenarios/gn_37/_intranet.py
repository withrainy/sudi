# -*- coding: utf-8 -*-
"""GN-37 内网：登录新一代（机构固定 00000100）→ 下载欠费账龄原始 CSV。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.gn_37._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_37._const import DEMAND, ORG_CODE
from sudi_rpa.scenarios.gn_37._disk import (
    clear_download,
    csv_path,
    is_download_done,
    mark_downloaded,
    plan_data_dates,
    raw_csv_name,
    report_month_bounds,
    report_month_param,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_37._export import export_raw_csv


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    items = []
    for data_date in plan_data_dates(config):
        start, end = report_month_bounds(data_date)
        items.append({
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
        })
    return items


def plan_need_browser(entry: str, params) -> bool:
    items = plan_work_items(entry, params)
    if items:
        slog.info("GN-37 预判需浏览器：待下载 %d 个月", len(items))
        return True
    slog.info("GN-37 预判无需浏览器：当月原始表已下载")
    return False


def ensure_logged_in(config: IntranetConfig) -> None:
    from sudi_rpa.platforms.xinyidai import login as xinyidai_login
    from sudi_rpa.platforms.xinyidai.login import (
        login_org_selected,
        raise_login_failed,
    )

    session = config.login_session
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(LOGIN_KIND):
        try:
            if login_org_selected(ORG_CODE):
                slog.info("登录已共用且机构 %s 已生效", ORG_CODE)
                return
        except Exception as exc:
            slog.info("共用登录未确认机构 %s：%s", ORG_CODE, exc)
        slog.info("重新登录以固定机构 %s", ORG_CODE)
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
        org_code=ORG_CODE,
    )
    if status == "success":
        if isinstance(session, dict):
            bucket = session.setdefault("by_login_kind", {})
            if isinstance(bucket, dict):
                bucket[LOGIN_KIND] = True
        slog.info("新一代登录成功 login_kind=%s org=%s", LOGIN_KIND, ORG_CODE)
        return
    raise_login_failed(status)


def _run_one_month(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    start, end = report_month_bounds(data_date)
    folder = scene_day_dir(config.work_dir, data_date)
    dest = csv_path(config.work_dir, data_date)
    month = report_month_param(data_date)
    if config.data_dates:
        clear_download(folder, raw_csv_name(data_date))
    elif is_download_done(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "报告月 %s 原始表已下载，跳过" % month,
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
        }
    if not logged_in[0]:
        ensure_logged_in(config)
        logged_in[0] = True
    try:
        attachment = export_raw_csv(month, dest)
        mark_downloaded(folder, month=month, attachment=attachment)
        return {
            "ok": True,
            "code": "success",
            "message": "GN-37 原始表已下载 month=%s file=%s" % (month, dest),
            "start_date": start,
            "end_date": end,
            "work_dir": folder,
        }
    except LoginError:
        raise
    except Exception as exc:
        slog.error("GN-37 下载失败 month=%s: %s", month, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "GN-37 下载失败 month=%s: %s" % (month, exc),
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
            slog.info("GN-37 当月原始表已下载，无需执行")
            return []
        slog.info("GN-37 将下载 %d 个报告月: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_month(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("GN-37 登录失败，中止后续: %s", exc)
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
                        "work_dir": scene_day_dir(config.work_dir, data_date),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
