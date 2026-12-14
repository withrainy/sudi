# -*- coding: utf-8 -*-
"""FZ-81 内网：制表 / 摆渡。飞书群不在这里处理。"""
from __future__ import annotations

import datetime as dt
import os
from typing import Any

from sudi_rpa import contracts
from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.quality_platform import LOGIN_KIND as QUALITY_LOGIN_KIND
from sudi_rpa.platforms.quality_platform import login as quality_login
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.scenarios.fz_81._config import IntranetConfig, manual_date_range
from sudi_rpa.scenarios.fz_81._const import (
    DAILY_OFFSET_DAYS,
    DEMAND,
    SUBJECT_PREFIX,
    wants_download,
    wants_ferry,
)
from sudi_rpa.scenarios.fz_81._disk import (
    is_ferry_done,
    is_report_complete,
    mark_ferry_done,
    period_dir,
    plan_run_periods,
    result_xlsx_path,
)
from sudi_rpa.scenarios.fz_81._page import MissingPageControl, download_raw
from sudi_rpa.scenarios.fz_81._report import build_report
from sudi_rpa.toolkit import make_mail_client


def ensure_logged_in(config: IntranetConfig) -> None:
    session = config.login_session
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(QUALITY_LOGIN_KIND):
        slog.info("登录已共用（login_kind=%s），本场景跳过登录", QUALITY_LOGIN_KIND)
        return
    if not (config.user_id or "").strip():
        raise LoginError("登录信息缺少用户编号")
    if config.password is None:
        raise LoginError("登录信息缺少用户密码")
    slog.info("开始服质登录 user=%s", config.user_id)
    ok = quality_login(
        login_name=config.user_id,
        password=config.password,
        work_dir=config.work_dir,
        log_info=slog.info,
        log_error=slog.error,
    )
    if not ok:
        raise LoginError("服质平台登录失败")
    slog.info("服质登录成功（login_kind=%s）", QUALITY_LOGIN_KIND)
    if isinstance(by_kind, dict):
        by_kind[QUALITY_LOGIN_KIND] = True
    elif isinstance(session, dict):
        session.setdefault("by_login_kind", {})[QUALITY_LOGIN_KIND] = True


def _run_day_for_file(start: str) -> dt.date:
    """日文件名里的日期 = 数据日 + 15，与样例「T-15-运行日」一致。"""
    return dt.date.fromisoformat(start[:10]) + dt.timedelta(days=DAILY_OFFSET_DAYS)


def _produce_report(config: IntranetConfig, kind: str, start: str, end: str) -> str:
    folder = period_dir(config.work_dir, start, end)
    os.makedirs(folder, exist_ok=True)
    raw_path = download_raw(
        None,
        start,
        end,
        folder,
        download_dir=config.root_dir,
        log=slog.info,
    )
    run_day = _run_day_for_file(start) if kind == "daily" else dt.date.today()
    return build_report(
        kind,
        raw_path,
        folder,
        expect_start=start,
        expect_end=end,
        run_day=run_day,
    )


def send_ferry(config: IntranetConfig, kind: str, start: str, end: str, xlsx_path: str) -> str:
    if not config.target_emails:
        raise RuntimeError("目标邮箱为空，无法摆渡")
    module = "日报" if kind == "daily" else "周报"
    subject = contracts.ferry_subject(SUBJECT_PREFIX, module, start, end)
    body = contracts.build_ferry_body(
        "",
        demand_code=DEMAND,
        module=module,
        period="%s~%s" % (start, end),
    )
    slog.info("发送摆渡邮件 subject=%s to=%s", subject, config.target_emails)
    mail = make_mail_client(dict(config.mail))
    mail.send(
        subject,
        body_text=body,
        attachments=[xlsx_path],
        to=list(config.target_emails),
    )
    mark_ferry_done(config.work_dir, start, end, subjects=[subject])
    return subject


def _period_item(
    config: IntranetConfig,
    kind: str,
    start: str,
    end: str,
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    daily = kind == "daily"
    manual = manual_date_range(config)
    base = {
        "start_date": start,
        "end_date": end,
        "work_dir": config.work_dir,
    }
    report_ok = is_report_complete(config.work_dir, start, end, daily=daily)
    xlsx = result_xlsx_path(config.work_dir, start, end, daily=daily) if report_ok else ""

    if wants_download(config.entry) and (manual or not report_ok):
        if not logged_in[0]:
            ensure_logged_in(config)
            logged_in[0] = True
        try:
            xlsx = _produce_report(config, kind, start, end)
        except MissingPageControl as exc:
            raise MissingPageControl(str(exc)) from exc
        except LoginError:
            raise
        except Exception as exc:
            slog.error("制表失败 %s~%s: %s", start, end, exc)
            return {
                "ok": False,
                "code": "platform_error",
                "message": "制表失败 %s~%s：%s" % (start, end, exc),
                "error_type": type(exc).__name__,
                **base,
            }
        report_ok = True
        message = "制表完成 %s~%s" % (start, end)
    elif report_ok:
        message = "制表已存在 %s~%s，跳过下载" % (start, end)
    else:
        return {
            "ok": False,
            "code": "config_error",
            "message": "没有可摆渡的结果表 %s~%s" % (start, end),
            **base,
        }

    item: dict[str, Any] = {
        "ok": True,
        "code": "success",
        "message": message,
        "modules_json": json_column([kind]),
        **base,
    }
    if not wants_ferry(config.entry) or not config.send_ferry:
        item["ferry_status"] = "skipped"
        item["ferry_count"] = 0
        return item
    if is_ferry_done(config.work_dir, start, end) and not manual:
        item["message"] = message + "；摆渡已做过，跳过"
        item["ferry_status"] = "skipped"
        item["ferry_count"] = 0
        return item
    try:
        subject = send_ferry(config, kind, start, end, xlsx)
    except Exception as exc:
        slog.error("摆渡失败 %s~%s: %s", start, end, exc)
        item["ok"] = False
        item["code"] = "mail_error"
        item["message"] = message + "；摆渡失败：%s" % exc
        item["ferry_status"] = "failed"
        item["ferry_count"] = 0
        item["error_type"] = type(exc).__name__
        return item
    item["message"] = message + "；摆渡 1 封"
    item["ferry_status"] = "sent"
    item["ferry_count"] = 1
    item["ferry_subjects_json"] = json_column([subject])
    return item


def run_periods(config: IntranetConfig) -> list[dict[str, Any]]:
    os.makedirs(config.work_dir, exist_ok=True)
    periods = plan_run_periods(config)
    if not periods:
        slog.info("FZ-81 %s 近窗已齐，无需执行", config.entry)
        return []
    if wants_ferry(config.entry) and not config.target_emails and config.entry.endswith("_ferry"):
        return [
            {
                "ok": False,
                "code": "config_error",
                "message": "目标邮箱为空",
                "work_dir": config.work_dir,
            }
        ]
    slog.info("FZ-81 %s 将执行 %s", config.entry, periods)
    logged_in = [False]
    outcomes: list[dict[str, Any]] = []
    for kind, start, end in periods:
        outcomes.append(_period_item(config, kind, start, end, logged_in=logged_in))
    return outcomes


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    def _body() -> list[dict[str, Any]]:
        return run_periods(config)

    return run_guard(DEMAND, config.entry or "intranet", _body)
