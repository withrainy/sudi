# -*- coding: utf-8 -*-
"""YG-98 内网：登录新一代 → 导出两张原始表 → 制表/通报 → 内网直发邮件。

按业务要求忽略需求 4.1 的异常邮件预警：运行失败只记日志并返回失败 outcome，
不发送预警邮件；单表下载异常仍由导出层重试三次。
"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.yg_98._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_98._const import DEMAND
from sudi_rpa.scenarios.yg_98._disk import (
    clear_scene_outputs,
    is_ready,
    plan_data_dates,
    scene_day_dir,
    tables_complete,
)
from sudi_rpa.scenarios.yg_98._handler import Yg98Handler


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑数据日列表（空 = 近窗已齐）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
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
    """有待跑数据日且仍需平台导出时才开浏览器（仅本地制表/补发邮件不开）。"""
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return False
    config = config_for_entry(
        entry, params if isinstance(params, dict) else {}
    )
    dates = plan_data_dates(config)
    if not dates:
        slog.info("YG-98 预判无需浏览器：近窗已齐")
        return False
    if config.data_dates:
        slog.info("YG-98 预判需浏览器：手工指定数据日期需重做 %s", dates)
        return True
    for data_date in dates:
        folder = scene_day_dir(config.work_dir, data_date)
        if not tables_complete(folder, data_date):
            slog.info("YG-98 预判需浏览器：待导出 %s", dates)
            return True
    slog.info("YG-98 预判无需浏览器：原始表已齐，仅本地制表/发信 %s", dates)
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

        open_url = getattr(webClient, "open_url", None) or getattr(
            webClient, "open", None
        )
        if open_url:
            open_url(home)
    except Exception as exc:  # noqa: BLE001
        slog.warning("打开新一代登录页失败（若壳已打开可忽略）：%s", exc)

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
        slog.info(
            "新一代登录成功 login_kind=%s org=%s",
            LOGIN_KIND,
            config.org_code,
        )
        return
    raise_login_failed(status)


def _run_one_day(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    folder = scene_day_dir(config.work_dir, data_date)
    force = bool(config.data_dates)
    if force:
        # 手工指定数据日期 = 强制重做：清该日期目录下的原始表、结果、标记与发信记录。
        clear_scene_outputs(folder, data_date)
    elif is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "数据日 %s 已就绪，跳过" % data_date,
            "start_date": data_date,
            "end_date": data_date,
            "data_date": data_date,
            "work_dir": folder,
        }

    set_root_dir(config.root_dir)
    handler = Yg98Handler(
        data_date=data_date,
        org_code=config.org_code,
        recipients=list(config.target_emails),
        work_dir=config.work_dir,
        user_id=config.user_id,
    )
    handler.mail_config = dict(config.mail or {})
    try:
        if not handler.is_download_complete(data_date):
            if not logged_in[0]:
                ensure_logged_in(config)
                logged_in[0] = True
            status = handler.download(data_date)
            slog.info("YG-98 下载 data_date=%s status=%s", data_date, status)
            handler.mark_download_complete(data_date)
        else:
            slog.info("YG-98 两张原始表已齐，跳过下载 data_date=%s", data_date)
        proc = handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": (
                        "YG-98 发信失败 data_date=%s"
                        "（原始数据与结果文件已保留，下次将补发）" % data_date
                    ),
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
            "message": "YG-98 完成 data_date=%s mail=%s output=%s"
            % (
                data_date,
                mail_status,
                (proc or {}).get("output_path"),
            ),
            "start_date": data_date,
            "end_date": data_date,
            "data_date": data_date,
            "work_dir": folder,
            "ferry_status": mail_status,
            "output_path": (proc or {}).get("output_path"),
        }
    except LoginError:
        raise
    except Exception as exc:  # noqa: BLE001
        # 按业务要求忽略需求 4.1 的异常邮件预警，仅返回失败 outcome。
        slog.error("YG-98 失败 data_date=%s: %s", data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "YG-98 失败 data_date=%s: %s" % (data_date, exc),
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
            slog.info("YG-98 近窗已齐，无需执行")
            return []
        slog.info("YG-98 将执行 %d 个数据日: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_day(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("YG-98 登录失败，中止后续数据日: %s", exc)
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
                            config.work_dir, data_date
                        ),
                    }
                )
                break
        return outcomes

    return run_guard(DEMAND, "intranet", _body)
