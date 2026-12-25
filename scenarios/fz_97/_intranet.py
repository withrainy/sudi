# -*- coding: utf-8 -*-
"""FZ-97 内网：取数（12 张原始表）+ 两封摆渡邮件。

流程：
1. 取数前若 12 张表不齐，先登录服质平台（同一次调度共用登录，只登一次）；
2. ``_page.run_pipeline`` 逐表下载（每表失败重试 3 次）；
3. 12 张齐后，按需求发两封邮件（第一组 6 张 / 第二组 6 张）；
4. 按业务要求忽略需求 4.1 的异常邮件预警：失败只记日志并返回失败 outcome。

手工 ``start_date``/``end_date``：目标查询窗口，两个都填或都留空；自动则固定取
上一自然周（上周一~上周日），并按周一调度锚点近 10 日补缺。
"""
from __future__ import annotations

import datetime as dt
import os
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.toolkit import make_mail_client

from sudi_rpa.scenarios.fz_97._compat import (
    LoginError,
    QUALITY_LOGIN_KIND,
    quality_login,
)
from sudi_rpa.scenarios.fz_97._config import (
    IntranetConfig,
    config_for_entry,
    manual_date_range,
    resolve_date_range,
)
from sudi_rpa.scenarios.fz_97._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
)
from sudi_rpa.scenarios.fz_97._disk import (
    existing_report_path,
    is_mail_done,
    latest_complete_period,
    load_pipeline_from_disk,
    mail_done_groups,
    mark_mail_done,
    plan_auto_backfill_periods,
    plan_intranet_periods,
    reports_complete,
)
from sudi_rpa.scenarios.fz_97._page import (
    restore_quality_home,
    run_pipeline as reports_run_pipeline,
)
from sudi_rpa.scenarios.fz_97._reports import (
    MAIL_GROUPS,
    MailGroup,
    mail_attachment_names,
    mail_subject,
)


# ============================================================================
# 登录（与 FZ-84 共用同一服质登录体系）
# ============================================================================
def ensure_logged_in(config: IntranetConfig) -> None:
    """内网取数前登录服质。同一次调度多个场景共用服质登录只登一次。"""
    session = config.login_session
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(QUALITY_LOGIN_KIND):
        slog.info(
            "登录已共用（login_kind=%s），本场景跳过登录", QUALITY_LOGIN_KIND
        )
        return
    if not (config.user_id or "").strip():
        raise LoginError("登录信息缺少用户编号")
    if config.password is None:
        raise LoginError("登录信息缺少用户密码")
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
        raise LoginError("服质平台登录失败")
    slog.info("服质登录成功（login_kind=%s）", QUALITY_LOGIN_KIND)
    if isinstance(by_kind, dict):
        by_kind[QUALITY_LOGIN_KIND] = True
    elif isinstance(session, dict):
        session.setdefault("by_login_kind", {})[QUALITY_LOGIN_KIND] = True


# ============================================================================
# outcome 基础列
# ============================================================================
def _sorted_report_keys(results: dict[str, Any] | None) -> list[str]:
    keys = list((results or {}).keys())

    def _rank(value: str) -> tuple[int, str]:
        text = str(value)
        return (int(text), text) if text.isdigit() else (10**6, text)

    return sorted(keys, key=_rank)


def _outcome_base(
    config: IntranetConfig,
    start: str,
    end: str,
    pipeline: dict[str, Any] | None = None,
) -> dict[str, Any]:
    return {
        "start_date": start,
        "end_date": end,
        "work_dir": config.work_dir,
        "modules_json": json_column(
            _sorted_report_keys((pipeline or {}).get("results"))
        ),
        "ferry_status": "skipped",
        "ferry_count": 0,
    }


# ============================================================================
# 邮件（两封，按组记录成功；失败不写标记）
# ============================================================================
def send_pending_mails(
    config: IntranetConfig,
    start: str,
    end: str,
    *,
    groups: tuple[MailGroup, ...] | None = None,
) -> dict[str, Any]:
    """把还没成功发出的组逐封发送。返回 sent/skipped/failed/errors。"""
    result: dict[str, Any] = {
        "sent": [],
        "skipped": [],
        "failed": [],
        "errors": {},
    }
    if not config.target_emails:
        result["errors"]["_"] = "目标邮箱为空"
        result["failed"] = [g.key for g in (groups or MAIL_GROUPS)]
        return result

    done = mail_done_groups(config.work_dir, start, end)
    chosen = groups or MAIL_GROUPS
    pending: list[MailGroup] = []
    for group in chosen:
        try:
            gid = int(group.key)
        except ValueError:
            gid = -1
        if gid in done:
            result["skipped"].append(group.key)
            slog.info("邮件组 %s 已发送成功，跳过", group.key)
            continue
        pending.append(group)
    if not pending:
        return result

    try:
        mail = make_mail_client(dict(config.mail))
    except Exception as exc:  # noqa: BLE001
        slog.error("FZ-97 邮件客户端初始化失败：%s", exc)
        for group in pending:
            result["failed"].append(group.key)
            result["errors"][group.key] = str(exc)
        return result

    for group in pending:
        attachments = [
            existing_report_path(config.work_dir, start, end, spec)
            for spec in group.report_specs
        ]
        if not all(attachments):
            missing = [
                spec.key
                for spec, path in zip(group.report_specs, attachments)
                if not path
            ]
            message = "邮件组 %s 附件不齐（缺表 %s）" % (group.key, ",".join(missing))
            slog.error("FZ-97 %s", message)
            result["failed"].append(group.key)
            result["errors"][group.key] = message
            continue
        subject = mail_subject(group, start, end)
        expected_names = list(mail_attachment_names(group, start, end))
        actual_names = [os.path.basename(p) for p in attachments]
        if actual_names != expected_names:
            # 兼容历史 .xlsx 命名：发送时附件名按实际存在的文件，不重命名
            slog.info(
                "邮件组 %s 附件扩展名按现有文件：%s", group.key, actual_names
            )
        slog.info(
            "发送 FZ-97 邮件组 %s subject=%s attachments=%s to=%s",
            group.key,
            subject,
            actual_names,
            list(config.target_emails),
        )
        try:
            mail.send(
                subject,
                body_text="",
                attachments=attachments,
                to=list(config.target_emails),
            )
        except Exception as exc:  # noqa: BLE001 — 单封失败不影响另一封
            slog.error("FZ-97 邮件组 %s 发送失败：%s", group.key, exc)
            result["failed"].append(group.key)
            result["errors"][group.key] = str(exc)
            continue
        mark_mail_done(
            config.work_dir,
            start,
            end,
            group.key,
            subject=subject,
            attachments=attachments,
        )
        result["sent"].append(subject)
        slog.info("FZ-97 邮件组 %s 已发送并落标记 subject=%s", group.key, subject)
    return result


def send_ferry(pipeline: dict[str, Any], config: IntranetConfig) -> list[str]:
    """FZ-84 同构兼容：按读盘 pipeline 的区间发送未成功的邮件组，返回已发主题。"""
    start = str(pipeline.get("start") or "")
    end = str(pipeline.get("end") or "")
    if not start or not end:
        raise ValueError("pipeline 缺少 start/end")
    result = send_pending_mails(config, start, end)
    return list(result.get("sent") or [])


def _apply_mail_result(item: dict[str, Any], result: dict[str, Any]) -> dict[str, Any]:
    sent = list(result.get("sent") or [])
    failed = list(result.get("failed") or [])
    skipped = list(result.get("skipped") or [])
    if sent:
        item["ferry_status"] = "failed" if failed else "sent"
        item["ferry_count"] = len(sent)
        item["ferry_subjects_json"] = json_column(sent)
        item["message"] = (item.get("message") or "") + "；邮件已发送 %d 封" % len(sent)
    if failed:
        item["ok"] = False
        item["code"] = "mail_error"
        errors = result.get("errors") or {}
        item["errors_json"] = json_column(errors)
        detail = "；".join("%s:%s" % (k, v) for k, v in errors.items())
        item["message"] = (item.get("message") or "") + "；邮件发送失败（%s）" % detail
        item["ferry_status"] = "failed"
    elif not sent and skipped:
        item["ferry_status"] = "skipped"
        item["ferry_count"] = 0
        item["message"] = (item.get("message") or "") + "；邮件已发送过，跳过"
    return item


# ============================================================================
# 区间执行
# ============================================================================
def periods_to_run(
    config: IntranetConfig,
    *,
    with_mail: bool,
    today: dt.date | None = None,
) -> list[tuple[str, str]]:
    if manual_date_range(config):
        return [resolve_date_range(config)]
    if with_mail:
        return plan_intranet_periods(config.work_dir, today=today)
    return plan_auto_backfill_periods(config.work_dir, today=today)


def _period_item(
    config: IntranetConfig,
    start: str,
    end: str,
    *,
    with_mail: bool,
    logged_in: list[bool],
) -> dict[str, Any]:
    """单区间：缺表则下载（每表重试 3 次）→ 12 张齐后再发两封邮件。"""
    base = _outcome_base(config, start, end)
    report_ok = reports_complete(config.work_dir, start, end)

    if report_ok:
        slog.info("区间 %s~%s 12 张原始表已齐，跳过下载", start, end)
        try:
            pipeline = load_pipeline_from_disk(
                config.work_dir, date_range=(start, end)
            )
        except FileNotFoundError as exc:
            return {
                "ok": False,
                "code": "config_error",
                "message": str(exc),
                **base,
                "errors_json": json_column([str(exc)]),
            }
        message = "原始文件已齐 period=%s~%s，跳过下载" % (start, end)
    else:
        if not logged_in[0]:
            ensure_logged_in(config)
            logged_in[0] = True
        pipeline = reports_run_pipeline(
            config.work_dir,
            base_url=config.base_url,
            user_id=config.user_id,
            date_range=(start, end),
        )
        if not pipeline.get("ok"):
            errors = pipeline.get("errors") or {}
            slog.error(
                "阶段 report 失败 period=%s~%s errors=%s",
                start,
                end,
                errors,
            )
            detail = "；".join(
                "表%s:%s" % (k, v) for k, v in errors.items()
            )
            return {
                "ok": False,
                "code": "platform_error",
                "message": "原始文件下载失败 period=%s~%s：%s"
                % (start, end, detail or "存在未下载的表"),
                **_outcome_base(config, start, end, pipeline),
                "errors_json": json_column(errors),
            }
        message = "原始文件下载完成 period=%s~%s（12 张）" % (start, end)

    item: dict[str, Any] = {
        "ok": True,
        "code": "success",
        "message": message,
        **_outcome_base(config, start, end, pipeline),
    }

    if not with_mail or not config.send_mail or not config.target_emails:
        return item

    if is_mail_done(config.work_dir, start, end):
        item["message"] += "；邮件已发送过，跳过"
        return item

    result = send_pending_mails(config, start, end)
    return _apply_mail_result(item, result)


def run_periods(
    config: IntranetConfig,
    *,
    with_mail: bool,
    today: dt.date | None = None,
) -> list[dict[str, Any]]:
    periods = periods_to_run(config, with_mail=with_mail, today=today)
    if not periods:
        slog.info("FZ-97 近 %d 日已齐，无需执行", BACKFILL_LOOKBACK_DAYS)
        return []
    slog.info(
        "FZ-97 将执行 %d 个区间 with_mail=%s: %s",
        len(periods),
        with_mail,
        periods,
    )
    logged_in = [False]
    try:
        outcomes = [
            _period_item(
                config, start, end, with_mail=with_mail, logged_in=logged_in
            )
            for start, end in periods
        ]
    finally:
        # 报表直链页面没有菜单/头像，quality_platform.logout 的 already_in_system
        # 会返回 False 而跳过注销。任务结束前回服质主页面，壳的统一 logout 才能
        # 点到 //div[contains(@class,"avatar-wrapper")] → //span[text()="退出登录"]。
        if logged_in[0]:
            restore_quality_home()
    return outcomes


# ============================================================================
# 对外入口
# ============================================================================
def run_report(config: IntranetConfig) -> list[dict[str, Any]]:
    """仅取数（12 张原始表）。"""

    def _body() -> list[dict[str, Any]]:
        return run_periods(config, with_mail=False)

    return run_guard(DEMAND, "run_report", _body)


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    """取数 + 两封邮件（默认入口）。"""

    def _body() -> list[dict[str, Any]]:
        return run_periods(config, with_mail=True)

    return run_guard(DEMAND, "run_intranet", _body)


def run_mail(config: IntranetConfig) -> list[dict[str, Any]]:
    """仅发信：手工日期发该窗口；自动取盘上最新完整窗口（已发则 skipped）。"""

    def _body() -> dict[str, Any]:
        if not config.target_emails:
            return {
                "ok": False,
                "code": "config_error",
                "message": "target_emails 为空",
                **_outcome_base(config, config.start_date, config.end_date),
            }
        if manual_date_range(config):
            start, end = resolve_date_range(config)
        else:
            latest = latest_complete_period(config.work_dir)
            if latest is None:
                return {
                    "ok": False,
                    "code": "config_error",
                    "message": "未找到 12 张原始表齐全的区间目录（请先 run_report）",
                    "work_dir": config.work_dir,
                    "ferry_status": "skipped",
                    "ferry_count": 0,
                }
            start, end = latest

        if not reports_complete(config.work_dir, start, end):
            return {
                "ok": False,
                "code": "config_error",
                "message": "原始文件不齐 period=%s~%s（请先 run_report）"
                % (start, end),
                **_outcome_base(config, start, end),
            }
        try:
            pipeline = load_pipeline_from_disk(
                config.work_dir, date_range=(start, end)
            )
        except FileNotFoundError as exc:
            return {
                "ok": False,
                "code": "config_error",
                "message": str(exc),
                **_outcome_base(config, start, end),
            }

        if is_mail_done(config.work_dir, start, end):
            return {
                "ok": True,
                "code": "skipped",
                "message": "邮件已发送过 period=%s~%s，跳过" % (start, end),
                **_outcome_base(config, start, end, pipeline),
            }
        result = send_pending_mails(config, start, end)
        item: dict[str, Any] = {
            "ok": True,
            "code": "success",
            "message": "邮件发送完成 period=%s~%s" % (start, end),
            **_outcome_base(config, start, end, pipeline),
        }
        item = _apply_mail_result(item, result)
        return item

    return run_guard(DEMAND, "run_mail", _body)


# 兼容 FZ-84 的叫法：邮件摆渡入口别名
def run_ferry(config: IntranetConfig) -> list[dict[str, Any]]:
    return run_mail(config)


# ============================================================================
# runner.plan_step 适配（推荐壳编排）
# ============================================================================
def plan_work_items(entry: str, params: Any) -> list[dict[str, str]]:
    """返回待执行区间；空 = 近窗已齐/无需执行。"""
    config = config_for_entry(entry, params if isinstance(params, dict) else {})
    name = (entry or "").strip().lower()
    if name == "report":
        periods = periods_to_run(config, with_mail=False)
    elif name == "intranet":
        periods = periods_to_run(config, with_mail=True)
    elif name in ("mail", "ferry"):
        if manual_date_range(config):
            periods = [resolve_date_range(config)]
        else:
            latest = latest_complete_period(config.work_dir)
            if latest is None:
                raise ValueError(
                    "未找到 12 张原始表齐全的区间目录（请先 run_report）"
                )
            periods = [] if is_mail_done(config.work_dir, *latest) else [latest]
    else:
        periods = []
    return [
        {"start_date": start, "end_date": end} for start, end in periods
    ]
