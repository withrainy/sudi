# -*- coding: utf-8 -*-
"""FZ-101 内网阶段：收邮件 → 服质平台匹配收寄信息 → 回邮件（摆渡到外网）。

流程：
1. 从收件邮箱找到外网发来的结果邮件（主题 ``[FZ-101][RESULT][数据日期]``），
   下载两张结果表到 ``{work}/FZ-101/{数据日期}/input/``；
2. 按平台指定模板（邮件号、抖音工单号）生成上传文件，上传后轮询「工单下载」任务；
3. 下载并解出查询结果（收寄省/市/区/网点机构/机构编码），把收寄信息列合并回原结果表，
   保存为同名结果文件到 ``{work}/FZ-101/{数据日期}/``；
4. 用内网 SMTP 把两张结果表 + 话术发送到目标邮箱：
   主题 ``[FZ-101][未解决明细][日期~日期][FEISHU]``，供外网飞书摆渡管线推送飞书群。
"""
from __future__ import annotations

import datetime as dt
import os
import re
import time
import traceback
from typing import Any, Mapping

from sudi_rpa import contracts
from sudi_rpa import logger as slog
from sudi_rpa.result import json_column, run_guard
from sudi_rpa.toolkit import make_mail_client
from sudi_rpa.scenarios.fz_101._compat import LoginError
from sudi_rpa.scenarios.fz_101._config import IntranetConfig
from sudi_rpa.scenarios.fz_101._const import (
    DEMAND,
    FERRY_DONE_FILENAME,
    FERRY_MODULE,
    FERRY_SUBJECT_PREFIX,
    FEISHU_MESSAGE,
    INTRANET_MAIL_SCAN_SUBJECT,
    INTRANET_MAIL_SUBJECT_RE,
    INPUT_DIR_NAME,
    TASK_POLL_INTERVAL,
    TASK_TIMEOUT,
    UPLOAD_DIR_NAME,
    QUERY_DIR_NAME,
)
from sudi_rpa.scenarios.fz_101._dates import parse_iso_date, today_shanghai
from sudi_rpa.scenarios.fz_101._disk import (
    date_dir,
    has_intranet_final,
    input_dir,
    is_ferry_done,
    list_date_dirs,
    mark_ferry_done,
    query_dir,
    result1_name,
    result2_name,
    result_paths,
    upload_dir,
    write_intake_meta,
    write_intranet_meta,
)
from sudi_rpa.scenarios.fz_101._platform import (
    build_upload_template,
    ensure_platform_logged_in,
    merge_query_into_result,
    pick_platform_session,
    platform_query_and_download,
    resolve_web_client,
    restore_quality_home,
)


# ---------------------------------------------------------------------------
# 邮箱：收件 / 分类
# ---------------------------------------------------------------------------
def _parse_subject_date(subject: str) -> str:
    match = INTRANET_MAIL_SUBJECT_RE.match(str(subject or "").strip())
    if not match:
        return ""
    day = parse_iso_date(match.group("date"))
    return day.isoformat() if day else ""


def _mail_since(config: IntranetConfig) -> dt.date:
    run_date = str(getattr(config, "run_date", "") or "").strip()
    today = parse_iso_date(run_date) if run_date else today_shanghai()
    if today is None:
        today = today_shanghai()
    days = max(1, int(getattr(config, "scan_days", 10) or 10))
    return today - dt.timedelta(days=days)


def _list_result_emails(
    config: IntranetConfig, client: Any
) -> list[Any]:
    return list(
        client.list_uid_summaries(
            mailbox="INBOX",
            since=_mail_since(config),
            subject_contains=INTRANET_MAIL_SCAN_SUBJECT,
            subject_mode="contains",
            limit=200,
            order="uid_desc",
        )
        or []
    )


def _email_summaries_by_date(
    config: IntranetConfig, client: Any
) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for summary in _list_result_emails(config, client):
        date = _parse_subject_date(getattr(summary, "subject", ""))
        if not date:
            continue
        if date not in out:
            out[date] = summary
    return out


def _find_email_for_date(
    config: IntranetConfig, client: Any, data_date: str
) -> Any:
    for summary in _list_result_emails(config, client):
        if _parse_subject_date(getattr(summary, "subject", "")) == data_date:
            return summary
    return None


def _classify_input_dir(folder: str) -> dict[str, str]:
    inner = input_dir(folder)
    if not os.path.isdir(inner):
        return {}
    files = [
        os.path.join(inner, name)
        for name in os.listdir(inner)
        if name.lower().endswith((".xlsx", ".xlsm"))
        and os.path.isfile(os.path.join(inner, name))
    ]
    first = ""
    second = ""
    for path in files:
        name = os.path.basename(path)
        if "签收未收到" in name or "虚假签收" in name:
            first = path
        elif "派送地址错误" in name or "催派送" in name:
            second = path
    if not first:
        candidates = [p for p in files if p != second]
        if candidates:
            first = sorted(candidates)[0]
    if not second:
        candidates = [p for p in files if p != first]
        if candidates:
            second = sorted(candidates)[0]
    return {"result1": first, "result2": second} if first and second else {}


def _clear_input_dir(folder: str) -> None:
    inner = input_dir(folder)
    if not os.path.isdir(inner):
        return
    for name in os.listdir(inner):
        if name.lower().endswith((".xlsx", ".xlsm")):
            try:
                os.remove(os.path.join(inner, name))
            except OSError:
                pass


def _download_email_inputs(
    config: IntranetConfig,
    client: Any,
    summary: Any,
    folder: str,
    data_date: str,
) -> dict[str, str]:
    inner = input_dir(folder)
    os.makedirs(inner, exist_ok=True)
    _clear_input_dir(folder)
    paths = client.fetch_uid_attachments(getattr(summary, "uid", ""), inner)
    classified = _classify_input_dir(folder)
    if not classified:
        raise RuntimeError(
            "邮件附件缺少两张结果表（已下载：%s）"
            % [os.path.basename(str(p)) for p in (paths or [])]
        )
    write_intake_meta(
        folder,
        {
            "uid": str(getattr(summary, "uid", "") or ""),
            "subject": str(getattr(summary, "subject", "") or ""),
            "message_id": str(getattr(summary, "message_id", "") or ""),
            "data_date": data_date,
            "attachments": [os.path.basename(p) for p in (paths or [])],
            "result1": os.path.basename(classified["result1"]),
            "result2": os.path.basename(classified["result2"]),
        },
    )
    return classified


def _ensure_input_files(
    config: IntranetConfig,
    folder: str,
    data_date: str,
    summary: Any,
    *,
    manual: bool,
    client: Any = None,
) -> dict[str, str]:
    existing = _classify_input_dir(folder)
    if existing and not manual:
        return existing
    mail_client = client
    if mail_client is None and config.fetch_mail:
        try:
            mail_client = make_mail_client(dict(config.fetch_mail))
        except Exception as exc:
            slog.warning("FZ-101 构造收件邮箱客户端失败：%s", exc)
            mail_client = None
    if mail_client is not None:
        email = summary
        if email is None:
            try:
                email = _find_email_for_date(config, mail_client, data_date)
            except Exception as exc:
                slog.warning("FZ-101 查询收件邮箱失败：%s", exc)
                email = None
        if email is not None:
            try:
                return _download_email_inputs(
                    config, mail_client, email, folder, data_date
                )
            except Exception as exc:
                if not existing:
                    raise
                slog.warning(
                    "FZ-101 重新下载邮件附件失败，退回使用本地输入：%s", exc
                )
    if existing:
        return existing
    raise FileNotFoundError(
        "未找到数据日期 %s 的结果邮件附件（且本地 input 目录无可用文件）"
        % data_date
    )


# ---------------------------------------------------------------------------
# 平台匹配
# ---------------------------------------------------------------------------
def _platform_match_date(
    config: IntranetConfig,
    folder: str,
    data_date: str,
    inputs: Mapping[str, str],
    *,
    logged_in: list[bool],
) -> dict[str, Any]:
    ensure_platform_logged_in(config)
    logged_in[0] = True
    wc = resolve_web_client()
    session = pick_platform_session(wc)
    token = session.get("token") or ""
    if not token:
        raise RuntimeError("未读到服质平台登录 token（请确认浏览器已登录）")
    slog.info(
        "FZ-101 平台会话就绪 userId=%s origin=%s",
        session.get("userId"),
        session.get("origin"),
    )
    up_dir = upload_dir(folder)
    q_dir = query_dir(folder)
    os.makedirs(up_dir, exist_ok=True)
    os.makedirs(q_dir, exist_ok=True)
    outputs: dict[str, Any] = {}
    for index, (key, filename) in enumerate(
        (("result1", result1_name(data_date)), ("result2", result2_name(data_date))),
        start=1,
    ):
        input_path = inputs[key]
        template_path = os.path.join(up_dir, "上传模板%s.xlsx" % index)
        build_info = build_upload_template(input_path, template_path)
        slog.info(
            "FZ-101 上传模板已生成 data_date=%s key=%s rows=%s path=%s",
            data_date,
            key,
            build_info.get("rows"),
            template_path,
        )
        query_info = platform_query_and_download(
            wc,
            token,
            template_path,
            q_dir,
            label=str(index),
            retries=config.retries,
            retry_delay=config.retry_delay,
            poll_interval=TASK_POLL_INTERVAL,
            timeout_s=TASK_TIMEOUT,
        )
        final_path = os.path.join(folder, filename)
        merge_info = merge_query_into_result(
            input_path, query_info["query_path"], final_path
        )
        outputs[key] = {
            "input": input_path,
            "template": template_path,
            "query": query_info["query_path"],
            "query_task": query_info.get("task_name") or "",
            "output": final_path,
            "merge": merge_info,
        }
        slog.info(
            "FZ-101 收寄信息合并完成 key=%s total=%s matched=%s unmatched=%s out=%s",
            key,
            merge_info.get("total"),
            merge_info.get("matched"),
            merge_info.get("unmatched"),
            final_path,
        )
    return outputs


# ---------------------------------------------------------------------------
# 最终摆渡邮件（给外网飞书摆渡管线）
# ---------------------------------------------------------------------------
def ferry_subject(data_date: str) -> str:
    return contracts.ferry_subject(
        FERRY_SUBJECT_PREFIX, FERRY_MODULE, data_date, data_date
    )


def ferry_body(data_date: str) -> str:
    period = "%s~%s" % (data_date, data_date)
    return contracts.build_ferry_body(
        FEISHU_MESSAGE,
        demand_code=DEMAND,
        module=FERRY_MODULE,
        period=period,
    )


def send_ferry_mail(
    config: IntranetConfig,
    folder: str,
    data_date: str,
    *,
    force: bool = False,
    mail_client: Any = None,
) -> dict[str, Any]:
    subject = ferry_subject(data_date)
    attachments = result_paths(folder, data_date)
    if not config.target_emails:
        return {
            "ok": True,
            "status": "skipped",
            "code": "skipped",
            "subject": subject,
            "attachments": list(attachments),
            "message": "未配置目标邮箱，跳过最终结果邮件",
        }
    if not force and is_ferry_done(config.work_dir, data_date):
        return {
            "ok": True,
            "status": "skipped",
            "code": "skipped",
            "subject": subject,
            "attachments": list(attachments),
            "message": "最终结果邮件已发送过，跳过",
        }
    missing = [
        path
        for path in attachments
        if not os.path.isfile(path) or os.path.getsize(path) <= 0
    ]
    if missing:
        return {
            "ok": False,
            "status": "failed",
            "code": "mail_error",
            "subject": subject,
            "attachments": list(attachments),
            "message": "最终结果文件缺失：%s" % "、".join(missing),
        }
    mail_cfg = dict(config.mail or {})
    address = str(
        mail_cfg.get("address") or mail_cfg.get("smtp_sender") or ""
    ).strip()
    if not address:
        return {
            "ok": False,
            "status": "failed",
            "code": "config_error",
            "subject": subject,
            "attachments": list(attachments),
            "message": "未配置内网发件邮箱（发件邮箱/邮箱账号）",
        }
    body = ferry_body(data_date)
    attempts = max(1, int(config.retries or 1))
    delay = max(0.0, float(config.retry_delay or 0))
    errors: list[str] = []
    for attempt in range(1, attempts + 1):
        try:
            client = mail_client or make_mail_client(mail_cfg)
            client.send(
                subject,
                body_text=body,
                attachments=list(attachments),
                to=list(config.target_emails),
            )
            mark_ferry_done(
                config.work_dir,
                data_date,
                subjects=[subject],
                attachments=list(attachments),
                payload={
                    "subject": subject,
                    "attachments": [
                        os.path.basename(p) for p in attachments
                    ],
                    "targets": list(config.target_emails),
                    "message": FEISHU_MESSAGE,
                },
            )
            slog.info(
                "FZ-101 最终结果摆渡邮件已发送 subject=%s attachments=%s to=%s",
                subject,
                [os.path.basename(p) for p in attachments],
                list(config.target_emails),
            )
            return {
                "ok": True,
                "status": "sent",
                "code": "success",
                "subject": subject,
                "attachments": list(attachments),
                "message": "最终结果邮件已发送到 %s" % "、".join(config.target_emails),
            }
        except Exception as exc:
            errors.append(
                "第%d次：%s: %s" % (attempt, type(exc).__name__, exc)
            )
            slog.warning(
                "FZ-101 最终结果邮件发送失败（第%s/%s次）：%s",
                attempt,
                attempts,
                exc,
            )
            if attempt < attempts:
                time.sleep(delay)
    return {
        "ok": False,
        "status": "failed",
        "code": "mail_error",
        "subject": subject,
        "attachments": list(attachments),
        "message": "最终结果邮件发送失败（已重试 %s 次）：%s"
        % (attempts, errors[-1] if errors else ""),
    }


# ---------------------------------------------------------------------------
# 单日期处理
# ---------------------------------------------------------------------------
def _outcome_base(
    folder: str = "",
    data_date: str = "",
    *,
    modules: Any = None,
    errors: Any = None,
) -> dict[str, Any]:
    out: dict[str, Any] = {
        "work_dir": folder,
        "start_date": data_date,
        "end_date": data_date,
    }
    if modules is not None:
        out["modules_json"] = modules
    if errors:
        out["errors_json"] = list(errors)
    return out


def _process_date(
    config: IntranetConfig,
    data_date: str,
    *,
    manual: bool,
    summary: Any,
    mail_client: Any,
    logged_in: list[bool],
) -> dict[str, Any]:
    folder = date_dir(config.work_dir, data_date)
    os.makedirs(folder, exist_ok=True)
    if not manual and is_ferry_done(config.work_dir, data_date):
        return {
            "ok": True,
            "code": "skipped",
            "message": "FZ-101 内网 %s 已处理并摆渡，跳过" % data_date,
            "ferry_status": "skipped",
            "ferry_count": 0,
            **_outcome_base(folder, data_date),
        }
    final_paths = result_paths(folder, data_date)
    have_final = has_intranet_final(config.work_dir, data_date)
    outputs: dict[str, Any] = {}
    if manual or not have_final:
        inputs = _ensure_input_files(
            config,
            folder,
            data_date,
            summary,
            manual=manual,
            client=mail_client,
        )
        outputs = _platform_match_date(
            config,
            folder,
            data_date,
            inputs,
            logged_in=logged_in,
        )
        write_intranet_meta(
            folder,
            {
                "demand": DEMAND,
                "data_date": data_date,
                "inputs": {
                    key: os.path.basename(value["input"])
                    for key, value in outputs.items()
                },
                "outputs": {
                    key: {
                        "file": os.path.basename(value["output"]),
                        "query_task": value.get("query_task") or "",
                        "total": (value.get("merge") or {}).get("total"),
                        "matched": (value.get("merge") or {}).get("matched"),
                        "unmatched": (value.get("merge") or {}).get("unmatched"),
                    }
                    for key, value in outputs.items()
                },
                "finished_at": dt.datetime.now()
                .astimezone()
                .isoformat(timespec="seconds"),
            },
        )
    else:
        outputs = {
            "result1": {
                "output": final_paths[0],
                "merge": {},
                "query": "",
                "query_task": "",
                "input": "",
                "template": "",
            },
            "result2": {
                "output": final_paths[1],
                "merge": {},
                "query": "",
                "query_task": "",
                "input": "",
                "template": "",
            },
        }
    mail_result = send_ferry_mail(
        config, folder, data_date, force=manual
    )
    status = str(mail_result.get("status") or "failed")
    subject = str(mail_result.get("subject") or "")
    modules = {
        "result1": outputs.get("result1", {}).get("output") or final_paths[0],
        "result2": outputs.get("result2", {}).get("output") or final_paths[1],
        "query1": outputs.get("result1", {}).get("query") or "",
        "query2": outputs.get("result2", {}).get("query") or "",
        "merge1": outputs.get("result1", {}).get("merge") or {},
        "merge2": outputs.get("result2", {}).get("merge") or {},
    }
    message = "FZ-101 内网匹配完成 data_date=%s（结果1 匹配 %s/%s，结果2 匹配 %s/%s）" % (
        data_date,
        (modules["merge1"] or {}).get("matched", "-"),
        (modules["merge1"] or {}).get("total", "-"),
        (modules["merge2"] or {}).get("matched", "-"),
        (modules["merge2"] or {}).get("total", "-"),
    )
    if status == "sent":
        message += "；最终结果邮件已发送"
    elif status == "skipped":
        message += "；%s" % (mail_result.get("message") or "跳过最终邮件")
    else:
        message += "；%s" % (mail_result.get("message") or "最终邮件发送失败")
    return {
        "ok": bool(mail_result.get("ok")),
        "code": str(mail_result.get("code") or ("success" if mail_result.get("ok") else "internal_error")),
        "message": message,
        "ferry_status": status,
        "ferry_count": 1 if status == "sent" else 0,
        "ferry_subjects_json": json_column([subject]) if subject else "",
        "errors_json": (
            json_column([mail_result.get("message")])
            if not mail_result.get("ok")
            else ""
        ),
        **_outcome_base(folder, data_date, modules=modules),
    }


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------
def _resolve_dates(
    config: IntranetConfig, mail_client: Any = None
) -> list[dict[str, Any]]:
    if config.data_date:
        return [
            {
                "data_date": config.data_date,
                "manual": True,
                "summary": None,
            }
        ]
    dates: dict[str, Any] = {}
    # 本地已有输入或最终结果（缺 ferry_done）优先
    for date in list_date_dirs(config.work_dir):
        if is_ferry_done(config.work_dir, date):
            continue
        folder = date_dir(config.work_dir, date)
        has_final = has_intranet_final(config.work_dir, date)
        has_input = bool(_classify_input_dir(folder))
        if has_final or has_input:
            dates[date] = None
    # 邮箱中新的结果邮件
    if config.fetch_mail:
        client = mail_client
        if client is None:
            client = make_mail_client(dict(config.fetch_mail))
        for date, summary in _email_summaries_by_date(config, client).items():
            if is_ferry_done(config.work_dir, date):
                continue
            if date not in dates:
                dates[date] = summary
    return [
        {"data_date": date, "manual": False, "summary": dates[date]}
        for date in sorted(dates)
    ]


def run_items(config: IntranetConfig) -> list[dict[str, Any]]:
    mail_client = None
    if config.fetch_mail:
        try:
            mail_client = make_mail_client(dict(config.fetch_mail))
        except Exception as exc:
            slog.warning("FZ-101 构造收件邮箱客户端失败：%s", exc)
            mail_client = None
    try:
        items = _resolve_dates(config, mail_client=mail_client)
    except Exception as exc:
        return [
            {
                "ok": False,
                "code": "config_error",
                "message": "FZ-101 内网解析待处理日期失败：%s" % exc,
                **_outcome_base(errors=[str(exc)]),
            }
        ]
    if not items:
        slog.info("FZ-101 内网无待处理数据日期")
        return []
    logged_in = [False]
    outcomes: list[dict[str, Any]] = []
    try:
        for item in items:
            try:
                outcomes.append(
                    _process_date(
                        config,
                        item["data_date"],
                        manual=bool(item.get("manual")),
                        summary=item.get("summary"),
                        mail_client=mail_client,
                        logged_in=logged_in,
                    )
                )
            except Exception as exc:
                # LoginError 交给 runner 统一收成登录失败并中止
                if isinstance(exc, LoginError):
                    raise
                slog.error(
                    "FZ-101 内网处理日期异常 date=%s: %s\n%s",
                    item.get("data_date"),
                    exc,
                    traceback.format_exc(),
                )
                outcomes.append(
                    {
                        "ok": False,
                        "code": "platform_error",
                        "error_type": type(exc).__name__,
                        "message": "FZ-101 内网处理失败 date=%s：%s"
                        % (item.get("data_date"), exc),
                        **_outcome_base(
                            date_dir(config.work_dir, item.get("data_date") or ""),
                            item.get("data_date") or "",
                            errors=[str(exc)],
                        ),
                    }
                )
    finally:
        # 同 FZ-97：报表/接口页面退出前先回带菜单/头像的主页面，
        # 壳统一 logout（头像→退出登录）才能点击；这里只导航不注销。
        if logged_in[0]:
            restore_quality_home(web_client=None)
    return outcomes


def plan_work_items(entry: str, params: Mapping[str, Any]) -> list[dict[str, Any]]:
    config = config_for_entry(entry, params)
    if entry.strip().lower() == "intranet":
        return plan_intranet_work_items(config)
    return plan_config_items(config)


def run_intranet(config: IntranetConfig) -> list[dict[str, Any]]:
    """内网：收邮件 → 平台匹配收寄信息 → 回邮件（一步）。"""

    def _body() -> list[dict[str, Any]]:
        return run_items(config)

    return run_guard(DEMAND, "run_intranet", _body)


# 延迟导入避免循环
from sudi_rpa.scenarios.fz_101._config import config_for_entry  # noqa: E402
from sudi_rpa.scenarios.fz_101._disk import (  # noqa: E402
    plan_config_items,
    plan_intranet_work_items,
)
