# -*- coding: utf-8 -*-
"""YG-90 内网：登录新一代 → 导出三张表 / 加工 / 通报 / 直发邮件；支持日更补数。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.yg_90._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_90._const import (
    DEMAND,
    normalize_entry,
)
from sudi_rpa.scenarios.yg_90._disk import (
    baseline_folder,
    baseline_province_path,
    find_previous_province_table,
    is_ready,
    plan_data_dates,
    previous_date,
    scene_day_dir,
)
from sudi_rpa.scenarios.yg_90._export import export_tables
from sudi_rpa.scenarios.yg_90._handler import Yg90Handler


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑数据日列表（空=近窗已齐）。"""
    raw_entry = (entry or "").strip().lower()
    if raw_entry in ("auto", "intranet"):
        canonical = "auto"
    else:
        canonical = normalize_entry(entry)
    if not canonical:
        return []
    config = config_for_entry(canonical, params if isinstance(params, dict) else {})
    items: list[dict[str, str]] = []
    for data_date in plan_data_dates(config):
        items.append(
            {
                "start_date": data_date,
                "end_date": data_date,
                "data_date": data_date,
            }
        )
    return items


def plan_need_browser(entry: str, params) -> bool:
    """兼容旧 ``browser_open_plan``；新壳以 ``plan_work_items`` 为准。"""
    items = plan_work_items(entry, params)
    if items:
        slog.info("YG-90 预判需浏览器：待跑 %d 日", len(items))
        return True
    slog.info("YG-90 预判无需浏览器：近窗已齐")
    return False


def ensure_logged_in(config: IntranetConfig) -> None:
    """单次登录；失败 raise LoginError，中止后续数据日。"""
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


def _ensure_baseline(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> str | None:
    """确保前一日按省份表可用于环比；盘上没有时尽力向平台补取一次。

    补取失败只记日志并返回 None，不阻断当天报表与通报；登录失败仍向上抛。
    """
    existing = find_previous_province_table(
        config.work_dir, config.entry, data_date
    )
    if existing:
        return existing
    cache = baseline_province_path(config.work_dir, config.entry, data_date)
    if is_valid_download_file(cache):
        return cache
    prev = previous_date(data_date)
    try:
        if not logged_in[0]:
            ensure_logged_in(config)
            logged_in[0] = True
        slog.info(
            "YG-90 环比基准缺失，尝试补取前一日按省份表 data_date=%s baseline=%s",
            data_date,
            prev,
        )
        export_tables(
            config.entry,
            prev,
            baseline_folder(config.work_dir, config.entry, data_date),
            org_code=config.org_code,
            suffixes=("省份",),
        )
    except LoginError:
        raise
    except Exception as exc:
        slog.warning("YG-90 补取环比基准失败，本次通报不含环比：%s", exc)
        return None
    return cache if is_valid_download_file(cache) else None


def _run_one_day(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    folder = scene_day_dir(config.work_dir, config.entry, data_date)
    if is_ready(config.work_dir, config.entry, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "数据日 %s 已就绪，跳过" % data_date,
            "start_date": data_date,
            "end_date": data_date,
            "data_date": data_date,
            "work_dir": folder,
        }
    if not logged_in[0]:
        ensure_logged_in(config)
        logged_in[0] = True
    set_root_dir(config.root_dir)
    handler = Yg90Handler(
        entry=config.entry,
        data_date=data_date,
        org_code=config.org_code,
        recipients=list(config.target_emails),
        work_dir=config.work_dir,
    )
    handler.mail_config = dict(config.mail or {})
    try:
        if not handler.is_download_complete(data_date):
            status = handler.download(data_date)
            slog.info("YG-90 下载 data_date=%s status=%s", data_date, status)
            handler.mark_download_complete(data_date)
        _ensure_baseline(config, data_date, logged_in=logged_in)
        proc = handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": "YG-90 发信失败 data_date=%s（表与通报已保留，下次将补发）"
                    % data_date,
                    "start_date": data_date,
                    "end_date": data_date,
                    "data_date": data_date,
                    "work_dir": folder,
                    "ferry_status": mail_status,
                }
        handler.mark_ready(data_date)
        return {
            "ok": True,
            "code": "success",
            "message": "YG-90 完成 entry=%s data_date=%s mail=%s output=%s"
            % (
                config.entry,
                data_date,
                mail_status,
                (proc or {}).get("output_path"),
            ),
            "start_date": data_date,
            "end_date": data_date,
            "data_date": data_date,
            "work_dir": folder,
            "ferry_status": mail_status,
            "notice_path": (proc or {}).get("output_path"),
        }
    except LoginError:
        raise
    except Exception as exc:
        slog.error("YG-90 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "YG-90 失败 data_date=%s: %s" % (data_date, exc),
            "start_date": data_date,
            "end_date": data_date,
            "data_date": data_date,
            "work_dir": folder,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("YG-90 近窗已齐，无需执行 entry=%s", config.entry)
            return []
        slog.info(
            "YG-90 将执行 entry=%s 共 %d 个数据日: %s",
            config.entry,
            len(dates),
            dates,
        )
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_day(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("YG-90 登录失败，中止后续数据日: %s", exc)
                outcomes.append(
                    {
                        "ok": False,
                        "code": exc.code,
                        "message": str(exc),
                        "error_type": "LoginError",
                        "login_status": exc.status,
                        "start_date": data_date,
                        "end_date": data_date,
                        "data_date": data_date,
                        "work_dir": scene_day_dir(
                            config.work_dir, config.entry, data_date
                        ),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, config.entry, _body)
