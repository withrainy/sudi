# -*- coding: utf-8 -*-
"""84-FZ 内网：制表 / 摆渡 / 制表+摆渡。

同日多次调度（如 8/9/10 点）：以区间落盘为准幂等——
制表齐则不再下载；``.ferry_done.json`` 存在则不再摆渡。
"""
from __future__ import annotations

import os
from typing import Any

from sudi_rpa import contracts
from sudi_rpa import logger as slog
from sudi_rpa.result import json_column, pipeline_columns, run_guard
from sudi_rpa.scenarios.fz_84._workorder import run_pipeline as workorder_run_pipeline
from sudi_rpa.scenarios.fz_84._config import (
    IntranetConfig,
    manual_date_range,
    resolve_date_range,
)
from sudi_rpa.scenarios.fz_84._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    SUBJECT_PREFIX,
)
from sudi_rpa.scenarios.fz_84._disk import (
    complete_periods_on_disk,
    is_ferry_done,
    is_report_complete,
    load_pipeline_from_disk,
    mark_ferry_done,
    plan_auto_backfill_periods,
    plan_intranet_periods,
)
from sudi_rpa.platforms.quality_platform import LOGIN_KIND as QUALITY_LOGIN_KIND
from sudi_rpa.platforms.quality_platform import login as quality_login
from sudi_rpa.toolkit import make_mail_client


def ensure_logged_in(config: IntranetConfig) -> None:
    """内网取数前登录服质。

    一次调度里若多个场景共用服质登录，以 LOGIN_KIND 为键只登一次
    （不是按需求号隔离；不同登录体系不要塞进同一次步骤列表）。
    """
    session = config.login_session
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(QUALITY_LOGIN_KIND):
        slog.info(
            "登录已共用（login_kind=%s），本场景跳过登录",
            QUALITY_LOGIN_KIND,
        )
        return
    if not (config.user_id or "").strip():
        raise RuntimeError("登录信息缺少用户编号")
    if config.password is None:
        raise RuntimeError("登录信息缺少用户密码")
    slog.info("开始服质登录 user=%s work_dir=%s", config.user_id, config.work_dir)
    ok = quality_login(
        login_name=config.user_id,
        password=config.password,
        work_dir=config.work_dir,
        log_info=slog.info,
        log_error=slog.error,
    )
    if not ok:
        slog.error("服质平台登录失败")
        raise RuntimeError("服质平台登录失败")
    slog.info("服质登录成功（login_kind=%s）", QUALITY_LOGIN_KIND)
    if isinstance(by_kind, dict):
        by_kind[QUALITY_LOGIN_KIND] = True
    elif isinstance(session, dict):
        session.setdefault("by_login_kind", {})[QUALITY_LOGIN_KIND] = True


def _outcome_base(
    config: IntranetConfig, pipeline: dict[str, Any] | None = None
) -> dict[str, Any]:
    if pipeline:
        return pipeline_columns(pipeline)
    cols: dict[str, Any] = {"work_dir": config.work_dir, "modules_json": ""}
    try:
        start, end = resolve_date_range(config)
        cols["start_date"] = start
        cols["end_date"] = end
    except (ValueError, TypeError):
        cols["start_date"] = ""
        cols["end_date"] = ""
    return cols


def _run_pipeline(
    config: IntranetConfig,
    *,
    date_range: tuple[str, str],
) -> dict[str, Any]:
    os.makedirs(config.work_dir, exist_ok=True)
    slog.info(
        "阶段 report 开始 period=%s~%s work_dir=%s",
        date_range[0],
        date_range[1],
        config.work_dir,
    )
    pipeline = workorder_run_pipeline(
        config.work_dir,
        base_url=config.base_url,
        user_id=config.user_id,
        date_range=date_range,
        mail_enabled=False,
        log=slog.info,
    )
    if not pipeline.get("ok"):
        slog.error(
            "阶段 report 失败 period=%s~%s errors=%s",
            date_range[0],
            date_range[1],
            pipeline.get("errors"),
        )
    else:
        slog.info(
            "阶段 report 完成 period=%s~%s modules=%s",
            date_range[0],
            date_range[1],
            list((pipeline.get("results") or {}).keys()),
        )
    return pipeline


def periods_to_run(
    config: IntranetConfig,
    *,
    with_ferry: bool,
) -> list[tuple[str, str]]:
    """手工日期：始终跑该区间（显式重做）。自动：只跑仍缺的（制表或摆渡）。"""
    if manual_date_range(config):
        return [resolve_date_range(config)]
    if with_ferry:
        planned = plan_intranet_periods(config.work_dir)
    else:
        planned = plan_auto_backfill_periods(config.work_dir)
    slog.info(
        "自动规划 %d 个区间（本地制表完整=%d with_ferry=%s）: %s",
        len(planned),
        len(complete_periods_on_disk(config.work_dir)),
        with_ferry,
        planned,
    )
    return planned


def _module_paths(mod_result: dict[str, Any]) -> list[str]:
    paths: list[str] = []
    for key in ("xlsx_path", "output_xlsx", "out_path"):
        if mod_result.get(key):
            paths.append(mod_result[key])
    txt = mod_result.get("text_path") or mod_result.get("bulletin_txt")
    if txt:
        paths.append(txt)
    return paths


def send_ferry(
    pipeline: dict[str, Any],
    config: IntranetConfig,
) -> list[str]:
    if not config.target_emails:
        slog.warning("未配置 target_emails，跳过摆渡")
        return []
    start, end = pipeline["start"], pipeline["end"]
    slog.info(
        "开始摆渡 period=%s~%s receivers=%s",
        start,
        end,
        config.target_emails,
    )
    mail = make_mail_client(dict(config.mail))
    receivers = list(config.target_emails)
    sent: list[str] = []
    for mod in ("A", "B"):
        mod_result = (pipeline.get("results") or {}).get(mod)
        if not mod_result:
            slog.warning("模块 %s 无产出，跳过摆渡", mod)
            continue
        attachments = _module_paths(mod_result)
        if not attachments:
            slog.warning("模块 %s 无附件路径", mod)
            continue
        subject = contracts.ferry_subject(SUBJECT_PREFIX, mod, start, end)
        bulletin = mod_result.get("report_text") or mod_result.get("bulletin_text") or ""
        # 内网不关心飞书；群 id / 凭据由外网场景常量写死
        body = contracts.build_ferry_body(
            bulletin,
            demand_code=DEMAND,
            module=mod,
            period="%s~%s" % (start, end),
        )
        slog.info("发送摆渡邮件 module=%s subject=%s attachments=%s", mod, subject, attachments)
        mail.send(subject, body_text=body, attachments=attachments, to=receivers)
        sent.append(subject)
        slog.info("摆渡已发送 subject=%s attachments=%s", subject, attachments)
    if sent:
        mark_ferry_done(config.work_dir, start, end, subjects=sent)
        slog.info("已写摆渡成功标记 period=%s~%s", start, end)
    return sent


def _attach_ferry_result(
    item: dict[str, Any],
    pipeline: dict[str, Any],
    config: IntranetConfig,
) -> dict[str, Any]:
    if not config.send_ferry or not config.target_emails:
        item["ferry_status"] = "skipped"
        item["ferry_count"] = 0
        return item
    start, end = pipeline["start"], pipeline["end"]
    if is_ferry_done(config.work_dir, start, end):
        item["message"] = (item.get("message") or "") + "；摆渡已做过，跳过"
        item["ferry_status"] = "skipped"
        item["ferry_count"] = 0
        return item
    sent = send_ferry(pipeline, config)
    if not sent:
        item["ok"] = False
        item["code"] = "mail_error"
        item["message"] = (item.get("message") or "") + "但摆渡未发出"
        item["ferry_count"] = 0
        item["ferry_status"] = "failed"
        return item
    item["message"] = (item.get("message") or "") + "；摆渡 %d 封" % len(sent)
    item["ferry_count"] = len(sent)
    item["ferry_status"] = "sent"
    item["ferry_subjects_json"] = json_column(sent)
    return item


def _period_item(
    config: IntranetConfig,
    start: str,
    end: str,
    *,
    with_ferry: bool,
    logged_in: list[bool],
) -> dict[str, Any]:
    """单区间：缺表则制表；表齐仅缺摆渡则只发信；都齐则不应进入本函数（自动规划已过滤）。"""
    report_ok = is_report_complete(config.work_dir, start, end)

    if report_ok:
        slog.info("区间 %s~%s 制表已齐，跳过下载", start, end)
        try:
            pipeline = load_pipeline_from_disk(config.work_dir, date_range=(start, end))
        except FileNotFoundError as exc:
            return {
                "ok": False,
                "code": "config_error",
                "message": str(exc),
                "start_date": start,
                "end_date": end,
                "work_dir": config.work_dir,
            }
        item: dict[str, Any] = {
            "ok": True,
            "code": "success",
            "message": "制表已存在 period=%s~%s，跳过下载" % (start, end),
            **_outcome_base(config, pipeline),
        }
        if with_ferry:
            return _attach_ferry_result(item, pipeline, config)
        return item

    if not logged_in[0]:
        ensure_logged_in(config)
        logged_in[0] = True

    pipeline = _run_pipeline(config, date_range=(start, end))
    if not pipeline.get("ok"):
        return {
            "ok": False,
            "code": "platform_error",
            "message": "制表失败 period=%s~%s" % (start, end),
            "start_date": start,
            "end_date": end,
            "work_dir": config.work_dir,
            "errors_json": json_column(pipeline.get("errors") or ["report"]),
        }
    item = {
        "ok": True,
        "code": "success",
        "message": "制表完成 period=%s~%s" % (start, end),
        **_outcome_base(config, pipeline),
    }
    if with_ferry:
        return _attach_ferry_result(item, pipeline, config)
    return item


def run_periods(
    config: IntranetConfig,
    *,
    with_ferry: bool,
) -> list[dict[str, Any]]:
    """按规划区间循环；每区间一项；已全部成功则 []（同日后续调度直接成功空跑）。"""
    periods = periods_to_run(config, with_ferry=with_ferry)
    if not periods:
        slog.info("近 %d 日已齐，无需执行", BACKFILL_LOOKBACK_DAYS)
        return []
    slog.info("将执行 %d 个区间 with_ferry=%s: %s", len(periods), with_ferry, periods)
    # 仅当确有缺表需开页下载时才登录（同会话只登一次）
    logged_in = [False]
    return [
        _period_item(
            config, start, end, with_ferry=with_ferry, logged_in=logged_in
        )
        for start, end in periods
    ]


def run_report(config: IntranetConfig) -> list[dict[str, Any]]:
    """仅取数 + 制表。"""

    def _body() -> list[dict[str, Any]]:
        return run_periods(config, with_ferry=False)

    return run_guard(DEMAND, "run_report", _body)


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    """制表 + 摆渡。"""

    def _body() -> list[dict[str, Any]]:
        return run_periods(config, with_ferry=True)

    return run_guard(DEMAND, "run_intranet", _body)


def run_ferry(config: IntranetConfig) -> list[dict[str, Any]]:
    """仅摆渡：手工日期发该区间；自动则发业务最新完整区间（已标记则跳过）。"""

    def _body() -> dict[str, Any]:
        if not config.target_emails:
            return {
                "ok": False,
                "code": "config_error",
                "message": "target_emails 为空",
                **_outcome_base(config),
            }
        date_range = resolve_date_range(config) if manual_date_range(config) else None
        try:
            pipeline = load_pipeline_from_disk(config.work_dir, date_range=date_range)
        except FileNotFoundError as exc:
            return {
                "ok": False,
                "code": "config_error",
                "message": str(exc),
                **_outcome_base(config),
            }
        start, end = pipeline["start"], pipeline["end"]
        if is_ferry_done(config.work_dir, start, end) and not manual_date_range(config):
            return {
                "ok": True,
                "code": "skipped",
                "message": "摆渡已做过 period=%s~%s，跳过" % (start, end),
                **_outcome_base(config, pipeline),
                "ferry_count": 0,
                "ferry_status": "skipped",
            }
        sent = send_ferry(pipeline, config)
        if not sent:
            return {
                "ok": False,
                "code": "mail_error",
                "message": "未发出任何摆渡邮件",
                **_outcome_base(config, pipeline),
                "ferry_count": 0,
                "ferry_status": "failed",
            }
        return {
            "ok": True,
            "code": "success",
            "message": "摆渡 %d 封" % len(sent),
            **_outcome_base(config, pipeline),
            "ferry_count": len(sent),
            "ferry_status": "sent",
            "ferry_subjects_json": json_column(sent),
        }

    return run_guard(DEMAND, "run_ferry", _body)
