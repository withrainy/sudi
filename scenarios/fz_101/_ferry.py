# -*- coding: utf-8 -*-
"""FZ-101 外网飞书：接收摆渡邮件，把最终两张结果表 + 话术发送到飞书群。

外网邮箱管线按主题 ``[FZ-101][未解决明细][日期~日期][FEISHU]`` 路由到本场景；
凭据通过 ``FERRY_KEY`` 从壳「配置路径」下的 ``feishu_config.json`` 读取。
"""
from __future__ import annotations

import datetime as dt
import os
import traceback
from typing import Any, Mapping, Sequence

from sudi_rpa.toolkit import make_feishu
from sudi_rpa.scenarios.fz_101._compat import (
    credentials_ok,
    resolve_feishu_by_key,
)
from sudi_rpa.scenarios.fz_101._const import (
    DEFAULT_BASE_DIR,
    DEMAND,
    FERRY_KEY,
    FERRY_MAIL_EARLIEST,
)

_FERRY_SUBJECT_FILTER = "FEISHU"
_IDEM_FILE = "ferry_processed.json"
_DEFAULT_SCAN_LIMIT = 500


def _attachment_paths(paths: Sequence[str] | None) -> list[str]:
    kept = [str(path).strip() for path in (paths or []) if str(path).strip()]
    if not kept:
        raise ValueError("FZ-101 摆渡邮件无附件，无法发送飞书")
    missing = [path for path in kept if not os.path.isfile(path)]
    if missing:
        raise FileNotFoundError(
            "FZ-101 摆渡附件不存在：%s" % "、".join(missing)
        )
    return kept


def ferry_feishu(
    *,
    subject: str = "",
    body: str = "",
    files: Sequence[str] | None = None,
    parsed: Mapping[str, Any] | None = None,
    config_path: str = "",
    params: Mapping[str, Any] | None = None,
    **_: Any,
) -> dict[str, Any]:
    """外网邮箱壳调用：正文话术 + 最终结果附件发送到配置的飞书群。"""
    del subject, parsed
    cfg = resolve_feishu_by_key(FERRY_KEY, path=config_path, params=params)
    if not credentials_ok(cfg):
        raise RuntimeError(
            "FZ-101 飞书凭据不齐全 key=%r config=%r"
            % (FERRY_KEY, cfg.get("config_path"))
        )
    paths = _attachment_paths(files)
    feishu = make_feishu(cfg)
    text = (body or "").strip()
    if text:
        feishu.im.send_text(text)
    for path in paths:
        feishu.im.send_file(path)
    return {
        "key": FERRY_KEY,
        "group_name": str(cfg.get("group_name") or FERRY_KEY),
        "files": paths,
    }


def _pipeline_accepts_params(func: Any) -> bool:
    """旧内核（如 0.1.1）的 ``process_mailbox`` 没有 ``params`` 参数。"""
    import inspect

    try:
        parameters = inspect.signature(func).parameters.values()
    except (TypeError, ValueError):
        return False
    return any(
        item.name == "params" or item.kind == inspect.Parameter.VAR_KEYWORD
        for item in parameters
    )


def _parse_mail_day(raw: Any) -> Any:
    from email.utils import parsedate_to_datetime

    text = str(raw or "").strip()
    if not text:
        return None
    if len(text) >= 2 and text[0] == text[-1] == '"':
        text = text[1:-1]
    # FERRY_MAIL_EARLIEST 是 ISO 日期（yyyy-MM-dd），邮件头是 RFC 日期
    if len(text) >= 10 and text[4] == "-" and text[7] == "-":
        try:
            return dt.date.fromisoformat(text[:10])
        except ValueError:
            pass
    try:
        return parsedate_to_datetime(text).date()
    except (TypeError, ValueError, IndexError, OverflowError):
        return None


def _message_day(msg: Any, item: Any = None) -> Any:
    for raw in (
        getattr(msg, "date", None),
        getattr(item, "date", None) if item is not None else None,
        getattr(item, "internal_date", None) if item is not None else None,
    ):
        day = _parse_mail_day(raw)
        if day is not None:
            return day
    return None


def _legacy_scan_ferry(
    flow_params: Mapping[str, Any],
    *,
    mail: Mapping[str, Any],
    base: str,
    scan_limit: int,
    push: bool,
    config_path: str,
) -> dict[str, Any]:
    """旧内核回退：不依赖 ``extranet_pipeline`` 新旧签名，只处理 FZ-101。

    旧版 ``0.1.1`` 的管线由 ``feishu_const`` 内写死的映射直接发飞书，
    不会调用场景的 ``ferry_feishu``，因此这里用底层邮件/幂等/飞书 API
    自行扫描摆渡邮件。
    """
    import datetime as dt

    from sudi_rpa import contracts
    from sudi_rpa import idempotency as idem
    from sudi_rpa import logger as slog
    from sudi_rpa.flow_params import work_dir
    from sudi_rpa.toolkit import make_mail_client

    push_keys: list[str] = []
    skipped: list[str] = []
    downloaded: list[str] = []
    errors: list[str] = []
    earliest = _parse_mail_day(FERRY_MAIL_EARLIEST) or dt.date.today()
    limit = int(scan_limit or _DEFAULT_SCAN_LIMIT)
    work = work_dir(base, DEMAND)
    os.makedirs(work, exist_ok=True)
    store = os.path.join(work, _IDEM_FILE)
    client = make_mail_client(dict(mail))
    for item in client.list_uid_summaries(
        subject=_FERRY_SUBJECT_FILTER,
        since=earliest,
        limit=limit,
        order="uid_desc",
    ):
        msg = client.fetch_by_uid(item.uid)
        parsed = contracts.parse_ferry_subject(msg.subject)
        if not parsed:
            continue
        if str(parsed.get("demand") or "").strip() != DEMAND:
            continue
        msg_day = _message_day(msg, item)
        if msg_day is None or msg_day < earliest:
            skipped.append("before_earliest:%s" % item.uid)
            continue
        digest = msg.attachment_payload_digest()
        key = idem.make_key(
            msg.subject, item.message_id or msg.message_id, digest
        )
        if idem.seen_any([store], key):
            skipped.append(key)
            continue
        attach_dir = os.path.join(work, "uid_%s" % item.uid)
        paths = client.fetch_uid_attachments(item.uid, attach_dir)
        record = {
            "uid": item.uid,
            "subject": msg.subject,
            "demand": DEMAND,
            "module": parsed.get("module") or "",
            "period": parsed.get("period") or "",
            "seq": parsed.get("seq") or "",
            "files": paths,
        }
        if not push:
            idem.mark(store, key, {**record, "feishu": "download_only"})
            downloaded.append(key)
            slog.info("已下载未推飞书 demand=%s uid=%s", DEMAND, item.uid)
            continue
        try:
            result = ferry_feishu(
                subject=msg.subject or "",
                body=contracts.strip_ferry_meta(msg.body_text),
                files=paths,
                parsed=parsed,
                demand=DEMAND,
                config_path=config_path,
                params=flow_params,
            )
            meta = result if isinstance(result, dict) else {}
            group_name = str(meta.get("group_name") or FERRY_KEY)
            idem.mark(store, key, {**record, "feishu_group": group_name})
            push_keys.append(key)
            slog.info(
                "飞书已推送 demand=%s key=%s module=%s seq=%s files=%s",
                DEMAND,
                FERRY_KEY,
                record["module"],
                record["seq"] or "-",
                paths,
            )
        except Exception as exc:
            slog.error(
                "飞书失败 demand=%s uid=%s: %s\n%s",
                DEMAND,
                item.uid,
                exc,
                traceback.format_exc(),
            )
            errors.append("%s: %s" % (msg.subject, exc))
    ok = not errors or bool(push_keys or downloaded or skipped)
    return {
        "ok": ok,
        "pushed": push_keys,
        "downloaded": downloaded,
        "skipped": skipped,
        "errors": errors,
    }


def run_ferry(params: Mapping[str, Any] | None = None) -> list[dict[str, Any]]:
    """外网发飞书壳入口：只扫描 FZ-101 摆渡邮件并发送飞书。

    新版内核走 ``extranet_pipeline.process_mailbox`` 并限定
    ``demand_allow={"FZ-101"}``；旧内核（如 0.1.1）的管线不接受
    ``params`` 且不调用场景 ``ferry_feishu``，自动回退到场景内的
    兼容扫描，只处理本场景的 ``[FEISHU]`` 摆渡邮件。
    """
    from sudi_rpa import logger as slog
    from sudi_rpa.extranet_const import WORK_BASE, build_mail
    from sudi_rpa.result import begin_run, finish_run, json_column
    from sudi_rpa.scenarios.fz_101._compat import (
        resolve_config_path,
        resolve_feishu_by_key,
    )

    flow_params = params if isinstance(params, Mapping) else {}
    span = begin_run("mailbox", "extranet")
    address = str(flow_params.get("邮箱账号") or "").strip()
    password = flow_params.get("邮箱密码")
    if not address:
        return [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message="邮箱账号为空",
            ).to_dict()
        ]
    if not (password or ""):
        return [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message="邮箱密码为空",
            ).to_dict()
        ]
    mail = build_mail(address, str(password or ""))
    base = (
        str(flow_params.get("基础文件夹路径") or "").strip()
        or WORK_BASE
        or DEFAULT_BASE_DIR
    )
    scan_limit = int(flow_params.get("扫描上限") or 500)
    push = bool(flow_params.get("推送飞书", True))
    config_path = resolve_config_path(flow_params)
    cfg = resolve_feishu_by_key(
        FERRY_KEY, path=config_path, params=flow_params
    )
    if not credentials_ok(cfg):
        return [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message=(
                    "FZ-101 飞书凭据不齐全 key=%r config=%r"
                    % (FERRY_KEY, cfg.get("config_path") or config_path)
                ),
                work_dir=base,
            ).to_dict()
        ]
    try:
        try:
            from sudi_rpa.extranet_pipeline import process_mailbox
        except ImportError:
            process_mailbox = None
        if process_mailbox is not None and _pipeline_accepts_params(
            process_mailbox
        ):
            raw = process_mailbox(
                mail=mail,
                work_base=base,
                scan_limit=scan_limit,
                push_feishu=push,
                demand_allow={DEMAND},
                params=flow_params,
            )
        else:
            raw = _legacy_scan_ferry(
                flow_params,
                mail=mail,
                base=base,
                scan_limit=scan_limit,
                push=push,
                config_path=config_path,
            )
    except Exception as exc:
        slog.error(
            "FZ-101 外网发飞书异常: %s\n%s", exc, traceback.format_exc()
        )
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
                message=str(raw.get("message") or "FZ-101 外网发飞书失败"),
                **counts,
            ).to_dict()
        ]
    message = "下载 %d，推送 %d，跳过 %d" % (
        len(downloaded),
        len(pushed),
        len(skipped),
    )
    if errors:
        return [
            finish_run(
                span,
                ok=False,
                code="partial_success",
                message=message,
                **counts,
            ).to_dict()
        ]
    return [
        finish_run(
            span,
            ok=True,
            code="success",
            message=message,
            **counts,
        ).to_dict()
    ]


__all__ = [
    "FERRY_KEY",
    "FERRY_MAIL_EARLIEST",
    "ferry_feishu",
    "run_ferry",
]
