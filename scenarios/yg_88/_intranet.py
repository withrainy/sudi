# -*- coding: utf-8 -*-
"""YG-88 内网：登录新一代 → 按数据日导出三张表 / 生成通报 / 直发邮件；支持日更补数。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.yg_88._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_88._const import ALERT_BODY, ALERT_SUBJECT, DEMAND
from sudi_rpa.scenarios.yg_88._disk import (
    is_ready,
    plan_data_dates,
    scene_day_dir,
    stat_window,
)
from sudi_rpa.scenarios.yg_88._handler import Yg88Handler


def plan_work_items(entry: str, params) -> list[dict[str, str]]:
    """供 ``runner.plan_step``：待跑数据日列表（空=近窗已齐）。

    每项带统计周期 start_date/end_date，便于壳侧展示实际取数窗口。
    """
    entry = (entry or "").strip().lower()
    if entry != "intranet":
        return []
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    items: list[dict[str, str]] = []
    for data_date in plan_data_dates(config):
        start, end = stat_window(data_date)
        items.append({"start_date": start, "end_date": end, "data_date": data_date})
    return items


def plan_need_browser(entry: str, params) -> bool:
    """兼容旧 ``browser_open_plan``；新壳以 ``plan_work_items`` 为准。"""
    items = plan_work_items(entry, params)
    if items:
        slog.info("YG-88 预判需浏览器：待跑 %d 日", len(items))
        return True
    slog.info("YG-88 预判无需浏览器：近窗已齐")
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


def send_alert(config: IntranetConfig, data_date: str, exc: BaseException) -> str:
    """运行异常预警邮件（需求 4.1 异常处理 2/3）。

    尽力而为：预警本身失败只记日志，不影响 outcome 返回。
    """
    from sudi_rpa.platforms.xinyidai.mail_notify import notify

    targets = [t for t in (config.target_emails or ()) if str(t).strip()]
    if not targets:
        slog.warning("YG-88 未配置目标邮箱，跳过异常预警 data_date=%s", data_date)
        return "skipped"
    msg_data = {
        "receiver_email": targets,
        "title": ALERT_SUBJECT.format(data_date=data_date),
        "msg": ALERT_BODY.format(
            data_date=data_date,
            error_type=type(exc).__name__,
            detail=str(exc),
        ),
        "file_list": [],
    }
    try:
        result = notify(msg_data, mail=config.mail)
    except Exception as alert_exc:  # 预警失败不能再抛，否则吞掉原始异常
        slog.error("YG-88 异常预警邮件发送失败：%s", alert_exc)
        return "failed"
    if result.get("failed"):
        slog.error("YG-88 异常预警邮件部分失败：%s", result.get("failed"))
        return "failed"
    slog.info("YG-88 异常预警邮件已发送 data_date=%s", data_date)
    return "sent"


def _run_one_day(
    config: IntranetConfig,
    data_date: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    start, end = stat_window(data_date)
    folder = scene_day_dir(config.work_dir, data_date)
    if is_ready(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "success",
            "message": "数据日 %s 已就绪，跳过" % data_date,
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
        }
    if not logged_in[0]:
        ensure_logged_in(config)
        logged_in[0] = True
    set_root_dir(config.root_dir)
    handler = Yg88Handler(
        data_date=data_date,
        org_code=config.org_code,
        recipients=list(config.target_emails),
    )
    handler.mail_config = dict(config.mail or {})
    try:
        if not handler.is_download_complete(data_date):
            status = handler.download(data_date)
            slog.info("YG-88 下载 data_date=%s status=%s", data_date, status)
            handler.mark_download_complete(data_date)
        proc = handler.process(data_date)
        mail_status = "skipped"
        if config.send_mail:
            mail_status = handler.send_mail(data_date)
            if mail_status == "failed":
                return {
                    "ok": False,
                    "code": "mail_error",
                    "message": "YG-88 发信失败 data_date=%s（表与通报已保留，下次将补发）"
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
            "message": "YG-88 完成 data_date=%s 统计周期=%s~%s mail=%s output=%s"
            % (data_date, start, end, mail_status, (proc or {}).get("output_path")),
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
            "ferry_status": mail_status,
            "notice_path": (proc or {}).get("output_path"),
        }
    except LoginError:
        raise
    except Exception as exc:
        slog.error("YG-88 失败 data_date=%s: %s", data_date, exc)
        alert_status = send_alert(config, data_date, exc)
        return {
            "ok": False,
            "code": "platform_error",
            "message": "YG-88 失败 data_date=%s: %s" % (data_date, exc),
            "start_date": start,
            "end_date": end,
            "data_date": data_date,
            "work_dir": folder,
            "error_type": type(exc).__name__,
            "errors_json": json_column([str(exc)]),
            "alert_status": alert_status,
        }


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        dates = plan_data_dates(config)
        if not dates:
            slog.info("YG-88 近窗已齐，无需执行")
            return []
        slog.info("YG-88 将执行 %d 个数据日: %s", len(dates), dates)
        logged_in = [False]
        outcomes: list[dict[str, Any]] = []
        for data_date in dates:
            try:
                outcomes.append(
                    _run_one_day(config, data_date, logged_in=logged_in)
                )
            except LoginError as exc:
                slog.error("YG-88 登录失败，中止后续数据日: %s", exc)
                start, end = stat_window(data_date)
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
