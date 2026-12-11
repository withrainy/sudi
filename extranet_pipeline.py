# -*- coding: utf-8 -*-
"""外网邮箱驱动：扫收件箱，按主题 DEMAND 路由到场景 ``ferry_feishu``。

主题：以 ``[FEISHU]`` 结尾；如 ``[001][FZ-84][A][…~…][FEISHU]``。

场景自行注册（``DEMAND`` + ``ferry_feishu`` + ``FERRY_KEY`` + ``FERRY_MAIL_EARLIEST``）。
管线不发飞书，只投递主题/正文/附件；场景用 toolkit + 本机凭据自行推送。
"""
from __future__ import annotations

import datetime as dt
import os
import traceback
from email.utils import parsedate_to_datetime
from typing import Any, Mapping, Optional

from sudi_rpa import __version__ as SUDI_RPA_VERSION
from sudi_rpa import contracts
from sudi_rpa import idempotency as idem
from sudi_rpa import logger as slog
from sudi_rpa.extranet_const import WORK_BASE, build_mail
from sudi_rpa.feishu_const import resolve_config_path
from sudi_rpa.ferry_registry import (
    enabled_ferry_demands,
    get_ferry,
    mail_earliest_for_demand,
)
from sudi_rpa.flow_params import work_dir
from sudi_rpa.result import begin_run, finish_run, json_column
from sudi_rpa.toolkit import make_mail_client

_IDEM_FILE = "ferry_processed.json"
_IDEM_LEGACY = ("84_ferry_processed.json",)
_SUBJECT_FILTER = "FEISHU"
_DEFAULT_SCAN_LIMIT = 500


def _mail_from_params(params: Mapping[str, Any]) -> dict[str, Any]:
    address = str(params.get("邮箱账号") or "").strip()
    password = params.get("邮箱密码")
    return build_mail(address, "" if password is None else str(password))


def _parse_day(raw: Any) -> Optional[dt.date]:
    text = str(raw or "").strip()
    if not text:
        return None
    try:
        return parsedate_to_datetime(text).date()
    except (TypeError, ValueError, IndexError, OverflowError):
        pass
    if len(text) >= 2 and text[0] == text[-1] == '"':
        try:
            return parsedate_to_datetime(text[1:-1]).date()
        except (TypeError, ValueError, IndexError, OverflowError):
            return None
    return None


def _message_day(msg: Any, summary: Any = None) -> Optional[dt.date]:
    for raw in (
        getattr(msg, "date", None),
        getattr(summary, "date", None) if summary is not None else None,
        getattr(summary, "internal_date", None) if summary is not None else None,
    ):
        day = _parse_day(raw)
        if day is not None:
            return day
    return None


def _idem_paths(work_dir_path: str) -> tuple[str, list[str]]:
    primary = os.path.join(work_dir_path, _IDEM_FILE)
    legacy = [os.path.join(work_dir_path, name) for name in _IDEM_LEGACY]
    idem.migrate_store(primary, legacy)
    return primary, [primary] + legacy


def process_mailbox(
    *,
    mail: Mapping[str, Any],
    work_base: str = "",
    scan_limit: int = _DEFAULT_SCAN_LIMIT,
    push_feishu: bool = True,
    demand_allow: set[str] | None = None,
    params: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """扫描邮箱，按主题 demand 调用已注册场景的 ferry_feishu。"""
    flow_params = params if isinstance(params, Mapping) else {}
    base = (work_base or WORK_BASE or "").strip() or WORK_BASE
    cfg_path = resolve_config_path(flow_params)
    enabled = enabled_ferry_demands(flow_params, config_path=cfg_path)
    allow = set(demand_allow) & enabled if demand_allow is not None else set(enabled)
    earliest_list = [mail_earliest_for_demand(d) for d in allow]
    earliest_list = [d for d in earliest_list if d is not None]
    since = min(earliest_list) if earliest_list else dt.date.today()
    limit = int(scan_limit or _DEFAULT_SCAN_LIMIT)
    slog.info(
        "外网邮箱扫描 sudi_rpa=%s subject~=%s imap_since=%s limit=%s push_feishu=%s allow=%s feishu_config=%s",
        SUDI_RPA_VERSION,
        _SUBJECT_FILTER,
        since,
        limit,
        push_feishu,
        sorted(allow),
        cfg_path,
    )
    if not allow:
        return {
            "ok": False,
            "code": "config_error",
            "message": (
                "无已开启外网飞书场景（需场景导出 ferry_feishu + FERRY_KEY + "
                f"FERRY_MAIL_EARLIEST，且 {cfg_path} 中对应 key 凭据齐全）"
            ),
            "pushed": [],
            "downloaded": [],
            "skipped": [],
            "errors": [],
        }

    client = make_mail_client(dict(mail))
    pushed: list[str] = []
    downloaded: list[str] = []
    skipped: list[str] = []
    errors: list[str] = []
    stores: dict[str, str] = {}

    for item in client.list_uid_summaries(
        subject=_SUBJECT_FILTER,
        since=since,
        limit=limit,
        order="uid_desc",
    ):
        msg = client.fetch_by_uid(item.uid)
        parsed = contracts.parse_ferry_subject(msg.subject)
        if not parsed:
            continue
        demand = parsed["demand"]
        if demand not in allow:
            slog.info("主题场景 %s 未开启，跳过 uid=%s", demand, item.uid)
            continue
        reg = get_ferry(demand)
        if reg is None:
            slog.warning("主题场景 %s 无 ferry 注册，跳过 uid=%s", demand, item.uid)
            continue
        floor = reg.mail_earliest
        msg_day = _message_day(msg, item)
        if msg_day is None or msg_day < floor:
            if msg_day is None:
                slog.warning(
                    "无法解析邮件日期（头 Date / INTERNALDATE 皆失败），"
                    "按早于 earliest 跳过 demand=%s floor=%s uid=%s subject=%r",
                    demand,
                    floor,
                    item.uid,
                    msg.subject,
                )
            else:
                slog.info(
                    "早于场景最早日 demand=%s mail_date=%s floor=%s uid=%s，跳过",
                    demand,
                    msg_day,
                    floor,
                    item.uid,
                )
            skipped.append("before_earliest:%s" % item.uid)
            continue
        wd = work_dir(base, demand)
        os.makedirs(wd, exist_ok=True)
        if demand not in stores:
            primary, _paths = _idem_paths(wd)
            stores[demand] = primary
        store = stores[demand]
        digest = msg.attachment_payload_digest()
        key = idem.make_key(msg.subject, item.message_id or msg.message_id, digest)
        if idem.seen_any([store] + [os.path.join(wd, n) for n in _IDEM_LEGACY], key):
            skipped.append(key)
            continue
        attach_dir = os.path.join(wd, "uid_%s" % item.uid)
        paths = client.fetch_uid_attachments(item.uid, attach_dir)
        record = {
            "uid": item.uid,
            "subject": msg.subject,
            "demand": demand,
            "module": parsed.get("module") or "",
            "period": parsed.get("period") or "",
            "seq": parsed.get("seq") or "",
            "files": paths,
        }
        if not push_feishu:
            idem.mark(store, key, {**record, "feishu": "download_only"})
            downloaded.append(key)
            slog.info("已下载未推飞书 demand=%s uid=%s", demand, item.uid)
            continue
        try:
            # 管线只投递主题/正文/附件；发飞书由场景 ferry_feishu 自行完成
            result = reg.handler(
                subject=msg.subject or "",
                body=contracts.strip_ferry_meta(msg.body_text),
                files=paths,
                parsed=parsed,
                demand=demand,
                config_path=cfg_path,
                params=flow_params,
            )
            meta = result if isinstance(result, dict) else {}
            group_name = str(meta.get("group_name") or reg.key)
            idem.mark(store, key, {**record, "feishu_group": group_name})
            pushed.append(key)
            slog.info(
                "飞书已推送 demand=%s key=%s module=%s seq=%s files=%s",
                demand,
                reg.key,
                record["module"],
                record["seq"] or "-",
                paths,
            )
        except Exception as exc:
            slog.error(
                "飞书失败 demand=%s uid=%s: %s\n%s",
                demand,
                item.uid,
                exc,
                traceback.format_exc(),
            )
            errors.append("%s: %s" % (msg.subject, exc))

    ok = not errors or bool(pushed or downloaded or skipped)
    return {
        "ok": ok,
        "pushed": pushed,
        "downloaded": downloaded,
        "skipped": skipped,
        "errors": errors,
    }


def run_mailbox_extranet(params: Mapping[str, Any]) -> list[dict[str, Any]]:
    """壳入口：流程参数 → 扫邮箱按主题路由场景。"""
    span = begin_run("mailbox", "extranet")
    mail = _mail_from_params(params)
    if not (mail.get("address") or "").strip():
        return [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message="邮箱账号为空",
            ).to_dict()
        ]
    if not (mail.get("password") or ""):
        return [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message="邮箱密码为空",
            ).to_dict()
        ]
    base = str(params.get("基础文件夹路径") or "").strip() or WORK_BASE
    scan_limit = int(params.get("扫描上限") or _DEFAULT_SCAN_LIMIT)
    push = bool(params.get("推送飞书", True))
    try:
        raw = process_mailbox(
            mail=mail,
            work_base=base,
            scan_limit=scan_limit,
            push_feishu=push,
            params=params,
        )
    except Exception as exc:
        slog.error("外网邮箱处理异常: %s\n%s", exc, traceback.format_exc())
        return [
            finish_run(
                span,
                ok=False,
                code="internal_error",
                message=str(exc),
                error_type=type(exc).__name__,
            ).to_dict()
        ]

    pushed = raw.get("pushed") or []
    downloaded = raw.get("downloaded") or []
    skipped = raw.get("skipped") or []
    errors = raw.get("errors") or []
    counts = {
        "extranet_pushed_count": len(pushed),
        "extranet_downloaded_count": len(downloaded),
        "extranet_skipped_count": len(skipped),
        "errors_json": json_column(errors),
        "work_dir": base,
    }
    if not raw.get("ok") and not (pushed or downloaded or skipped):
        return [
            finish_run(
                span,
                ok=False,
                code=str(raw.get("code") or "mail_error"),
                message=str(raw.get("message") or "外网摆渡处理失败"),
                **counts,
            ).to_dict()
        ]
    msg = "下载 %d，推送 %d，跳过 %d" % (len(downloaded), len(pushed), len(skipped))
    if errors:
        return [
            finish_run(
                span,
                ok=False,
                code="partial_success",
                message=msg,
                **counts,
            ).to_dict()
        ]
    return [
        finish_run(
            span,
            ok=True,
            code="success",
            message=msg,
            **counts,
        ).to_dict()
    ]
