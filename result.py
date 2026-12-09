# -*- coding: utf-8 -*-
"""场景入口统一返回（扁平字段，便于落库）。"""
from __future__ import annotations

import json
import time
import traceback
import uuid
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from typing import Any, Callable, Mapping, TypeVar

from sudi_rpa import __version__ as SUDI_RPA_VERSION
from sudi_rpa import logger as slog

F = TypeVar("F", bound=Callable[..., Any])

# 业务层可写入的扩展列（不含 run 信封字段）
_OUTCOME_OPTIONAL_KEYS = frozenset(
    {
        "step_code",
        "error_type",
        "start_date",
        "end_date",
        "work_dir",
        "ferry_count",
        "ferry_status",
        "extranet_pushed_count",
        "extranet_downloaded_count",
        "extranet_skipped_count",
        "ferry_subjects_json",
        "errors_json",
        "modules_json",
    }
)


def json_column(value: Any) -> str:
    """列表/字典 → 库表 TEXT/JSON 列字符串；空值 → 空串。"""
    if value is None or value == "" or value == {} or value == []:
        return ""
    return json.dumps(value, ensure_ascii=False)


def _iso_now() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def make_biz_key(
    *,
    demand: str,
    step_code: str = "",
    start_date: str = "",
    end_date: str = "",
) -> str:
    """业务唯一键：步骤/需求编码 + 查询日期区间（库表幂等、去重用）。"""
    code = (step_code or demand or "").strip()
    start = (start_date or "").strip()[:10]
    end = (end_date or "").strip()[:10]
    if not code:
        return ""
    if start and end:
        return "%s|%s|%s" % (code, start, end)
    if start:
        return "%s|%s|" % (code, start)
    if end:
        return "%s||%s" % (code, end)
    return "%s|" % code


@dataclass
class RunOutcome:
    """一次运行的落库行：顶层字段各对应一列，无 detail 嵌套。"""

    run_id: str
    ok: bool
    code: str
    message: str
    demand: str
    entry: str
    step_code: str
    started_at: str
    finished_at: str
    duration_ms: int
    error_type: str = ""
    start_date: str = ""
    end_date: str = ""
    work_dir: str = ""
    ferry_count: int = 0
    ferry_status: str = ""
    extranet_pushed_count: int = 0
    extranet_downloaded_count: int = 0
    extranet_skipped_count: int = 0
    ferry_subjects_json: str = ""
    errors_json: str = ""
    modules_json: str = ""
    biz_key: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class _RunSpan:
    run_id: str
    demand: str
    entry: str
    started_at: str
    t0: float


def begin_run(demand: str, entry: str) -> _RunSpan:
    run_id = uuid.uuid4().hex[:12]
    started_at = _iso_now()
    slog.info(
        "开始 sudi_rpa=%s demand=%s entry=%s run_id=%s",
        SUDI_RPA_VERSION,
        demand,
        entry,
        run_id,
    )
    return _RunSpan(run_id=run_id, demand=demand, entry=entry, started_at=started_at, t0=time.monotonic())


def _normalize_extra(raw: Mapping[str, Any]) -> dict[str, Any]:
    """把场景返回的松散 dict 收成扁平行；兼容旧 detail 一层。"""
    extra: dict[str, Any] = {}
    legacy = raw.get("detail")
    if isinstance(legacy, dict):
        blob = dict(legacy)
        for key in ("pipeline", "period"):
            blob.pop(key, None)
        if "pipeline" in legacy and isinstance(legacy["pipeline"], dict):
            extra.update(pipeline_columns(legacy["pipeline"]))
        if "ferry_subjects" in legacy:
            extra["ferry_subjects_json"] = json_column(legacy["ferry_subjects"])
        if "errors" in legacy:
            extra["errors_json"] = json_column(legacy["errors"])
        if legacy.get("ferry") == "skipped":
            extra["ferry_status"] = "skipped"
        for k, v in blob.items():
            if k in _OUTCOME_OPTIONAL_KEYS:
                extra[k] = v
            elif k in ("pushed", "downloaded", "skipped") and isinstance(v, list):
                pass
        if isinstance(legacy.get("pushed"), list):
            extra["extranet_pushed_count"] = len(legacy["pushed"])
        if isinstance(legacy.get("downloaded"), list):
            extra["extranet_downloaded_count"] = len(legacy["downloaded"])
        if isinstance(legacy.get("skipped"), list):
            extra["extranet_skipped_count"] = len(legacy["skipped"])

    for key, value in raw.items():
        if key in ("ok", "code", "message", "msg", "detail"):
            continue
        if key == "ferry_subjects" and isinstance(value, list):
            extra["ferry_subjects_json"] = json_column(value)
            continue
        if key == "errors":
            extra["errors_json"] = json_column(value)
            continue
        if key == "modules" and isinstance(value, list):
            extra["modules_json"] = json_column(value)
            continue
        if key in ("period_start", "period_end"):
            alias = "start_date" if key == "period_start" else "end_date"
            extra[alias] = str(value or "")[:10]
            continue
        if key in _OUTCOME_OPTIONAL_KEYS:
            extra[key] = value

    return _coerce_optional(extra)


def pipeline_columns(pipeline: Mapping[str, Any]) -> dict[str, Any]:
    results = pipeline.get("results") or {}
    modules = list(results.keys()) if isinstance(results, dict) else []
    errors = pipeline.get("errors")
    cols = {
        "start_date": str(pipeline.get("start") or "")[:10],
        "end_date": str(pipeline.get("end") or "")[:10],
        "work_dir": str(pipeline.get("work_dir") or ""),
        "modules_json": json_column(modules),
    }
    if errors:
        cols["errors_json"] = json_column(errors)
    return cols


def _coerce_optional(extra: Mapping[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for key in _OUTCOME_OPTIONAL_KEYS:
        if key not in extra:
            continue
        val = extra[key]
        if key.endswith("_json"):
            out[key] = val if isinstance(val, str) else json_column(val)
        elif key.endswith("_count"):
            out[key] = int(val) if val is not None else 0
        else:
            out[key] = "" if val is None else val
    return out


def finish_run(
    span: _RunSpan,
    *,
    ok: bool,
    code: str,
    message: str,
    **extra: Any,
) -> RunOutcome:
    duration_ms = int((time.monotonic() - span.t0) * 1000)
    finished_at = _iso_now()
    fields = _coerce_optional(_normalize_extra(extra))

    out = RunOutcome(
        run_id=span.run_id,
        ok=ok,
        code=code,
        message=message,
        demand=span.demand,
        entry=span.entry,
        step_code=str(fields.get("step_code") or ""),
        started_at=span.started_at,
        finished_at=finished_at,
        duration_ms=duration_ms,
        error_type=str(fields.get("error_type") or ""),
        start_date=str(fields.get("start_date") or ""),
        end_date=str(fields.get("end_date") or ""),
        work_dir=str(fields.get("work_dir") or ""),
        ferry_count=int(fields.get("ferry_count") or 0),
        ferry_status=str(fields.get("ferry_status") or ""),
        extranet_pushed_count=int(fields.get("extranet_pushed_count") or 0),
        extranet_downloaded_count=int(fields.get("extranet_downloaded_count") or 0),
        extranet_skipped_count=int(fields.get("extranet_skipped_count") or 0),
        ferry_subjects_json=str(fields.get("ferry_subjects_json") or ""),
        errors_json=str(fields.get("errors_json") or ""),
        modules_json=str(fields.get("modules_json") or ""),
        biz_key=make_biz_key(
            demand=span.demand,
            step_code=str(fields.get("step_code") or ""),
            start_date=str(fields.get("start_date") or ""),
            end_date=str(fields.get("end_date") or ""),
        ),
    )
    emit = slog.info if ok else slog.error
    emit(
        "结束 demand=%s entry=%s run_id=%s ok=%s code=%s duration_ms=%s msg=%s",
        span.demand,
        span.entry,
        span.run_id,
        ok,
        code,
        duration_ms,
        message,
    )
    return out


def _finish_one(
    span: _RunSpan,
    raw: Mapping[str, Any] | RunOutcome,
) -> dict[str, Any]:
    if isinstance(raw, RunOutcome):
        return raw.to_dict()
    ok = bool(raw.get("ok"))
    code = str(raw.get("code") or ("success" if ok else "internal_error"))
    msg = str(raw.get("message") or raw.get("msg") or "")
    passthrough = {
        k: v
        for k, v in raw.items()
        if k not in ("ok", "code", "message", "msg", "_pipeline")
    }
    return finish_run(
        span,
        ok=ok,
        code=code,
        message=msg,
        **passthrough,
    ).to_dict()


def run_guard(
    demand: str,
    entry: str,
    fn: Callable[[], Mapping[str, Any] | RunOutcome | list[Mapping[str, Any] | RunOutcome]],
) -> list[dict[str, Any]]:
    """包装场景入口：记录日志、捕获异常；恒返回 outcome 数组（每业务区间一项；空列表=无需执行）。

    ``LoginError`` 向上抛出，由 ``runner.execute_step`` 收成单条登录失败 outcome。
    """
    from sudi_rpa.errors import LoginError

    span = begin_run(demand, entry)
    try:
        raw = fn()
        if isinstance(raw, list):
            return [_finish_one(span, item) for item in raw]
        return [_finish_one(span, raw)]
    except LoginError:
        raise
    except Exception as exc:
        slog.error(
            "未捕获异常 run_id=%s: %s\n%s",
            span.run_id,
            exc,
            traceback.format_exc(),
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