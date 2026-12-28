# -*- coding: utf-8 -*-
"""FZ-101 落盘/幂等/补数规划。

目录：``{基础文件夹路径}/FZ-101/{data_date}/``，原始表与结果表平铺。
- ``ready.flag``：两张结果表都成功落盘后写入，自动运行据此跳过。
- ``.run_meta.json``：记录数据日期 / 消息发送日 / 源文件 / 行数等。
- ``.processed_days.json``：记录已处理的消息发送日（含无数据日），供补数规划。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import Any, Mapping

from sudi_rpa.scenarios.fz_101._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEMAND,
    FERRY_DONE_FILENAME,
    INPUT_DIR_NAME,
    INTAKE_META_FILENAME,
    INTRANET_MAIL_DONE_FILENAME,
    INTRANET_META_FILENAME,
    META_FILENAME,
    PROCESSED_DAYS_FILENAME,
    QUERY_DIR_NAME,
    READY_FILENAME,
    RESULT1_NAME_TEMPLATE,
    RESULT2_NAME_TEMPLATE,
    TABLE1_NAME_TEMPLATE,
    TABLE2_FILENAME,
    UPLOAD_DIR_NAME,
)
from sudi_rpa.scenarios.fz_101._dates import (
    date_label,
    parse_iso_date,
    today_shanghai,
    ymd_compact,
)
from sudi_rpa.scenarios.fz_101._fs import replace_file

_DATE_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def date_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, data_date)


def raw_table1_name(file_date: str) -> str:
    return TABLE1_NAME_TEMPLATE.format(ymd=ymd_compact(file_date))


def raw_table2_name() -> str:
    return TABLE2_FILENAME


def result1_name(data_date: str) -> str:
    day = parse_iso_date(data_date)
    if day is None:
        raise ValueError("无效数据日期：%r" % (data_date,))
    return RESULT1_NAME_TEMPLATE.format(month=day.month, day=day.day)


def result2_name(data_date: str) -> str:
    day = parse_iso_date(data_date)
    if day is None:
        raise ValueError("无效数据日期：%r" % (data_date,))
    return RESULT2_NAME_TEMPLATE.format(month=day.month, day=day.day)


def result_paths(date_dir_path: str, data_date: str) -> tuple[str, str]:
    return (
        os.path.join(date_dir_path, result1_name(data_date)),
        os.path.join(date_dir_path, result2_name(data_date)),
    )


def is_ready(work_dir: str, data_date: str) -> bool:
    folder = date_dir(work_dir, data_date)
    if not os.path.isfile(os.path.join(folder, READY_FILENAME)):
        return False
    for path in result_paths(folder, data_date):
        if not os.path.isfile(path) or os.path.getsize(path) <= 0:
            return False
    return True


def read_json_file(path: str, default: Any) -> Any:
    try:
        with open(path, "r", encoding="utf-8") as stream:
            payload = json.load(stream)
        return payload
    except (OSError, ValueError, TypeError):
        return default


def _write_json_atomic(path: str, payload: Any) -> str:
    folder = os.path.dirname(os.path.abspath(path))
    if folder:
        os.makedirs(folder, exist_ok=True)
    temp_path = path + ".part"
    with open(temp_path, "w", encoding="utf-8") as stream:
        json.dump(payload, stream, ensure_ascii=False, indent=2)
    replace_file(temp_path, path)
    return path


def meta_path(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, META_FILENAME)


def read_meta(date_dir_path: str) -> dict[str, Any]:
    payload = read_json_file(meta_path(date_dir_path), {})
    return dict(payload) if isinstance(payload, Mapping) else {}


def write_meta(date_dir_path: str, meta: Mapping[str, Any]) -> str:
    return _write_json_atomic(meta_path(date_dir_path), dict(meta))


def write_ready(date_dir_path: str, data_date: str) -> str:
    path = os.path.join(date_dir_path, READY_FILENAME)
    temp_path = path + ".part"
    os.makedirs(date_dir_path, exist_ok=True)
    with open(temp_path, "w", encoding="utf-8") as stream:
        stream.write(data_date)
    replace_file(temp_path, path)
    return path


def ready_data_dates(work_dir: str) -> dict[str, dict[str, Any]]:
    """已完整落盘的数据日期 → meta。"""
    result: dict[str, dict[str, Any]] = {}
    if not os.path.isdir(work_dir):
        return result
    for name in os.listdir(work_dir):
        if not _DATE_DIR_RE.match(name):
            continue
        folder = os.path.join(work_dir, name)
        if not os.path.isdir(folder):
            continue
        if is_ready(work_dir, name):
            result[name] = read_meta(folder)
    return result


# ---------------------------------------------------------------------------
# 已处理消息日台账（补数规划）
# ---------------------------------------------------------------------------
def processed_days_path(work_dir: str) -> str:
    return os.path.join(work_dir, PROCESSED_DAYS_FILENAME)


def read_processed_days(work_dir: str) -> dict[str, dict[str, Any]]:
    payload = read_json_file(processed_days_path(work_dir), {})
    if not isinstance(payload, Mapping):
        return {}
    out: dict[str, dict[str, Any]] = {}
    for key, value in payload.items():
        day = parse_iso_date(key)
        if day is None:
            continue
        out[day.isoformat()] = dict(value) if isinstance(value, Mapping) else {}
    return out


def processed_message_days(work_dir: str) -> set[str]:
    days = set(read_processed_days(work_dir))
    for meta in ready_data_dates(work_dir).values():
        message_date = str(meta.get("message_date") or "").strip()[:10]
        if parse_iso_date(message_date):
            days.add(message_date)
    return days


def record_processed_day(
    work_dir: str,
    message_date: str,
    *,
    data_date: str = "",
    status: str = "ok",
) -> str:
    day = parse_iso_date(message_date)
    if day is None:
        return processed_days_path(work_dir)
    payload = read_processed_days(work_dir)
    payload[day.isoformat()] = {
        "data_date": str(data_date or ""),
        "status": str(status or "ok"),
        "finished_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    return _write_json_atomic(processed_days_path(work_dir), payload)


# ---------------------------------------------------------------------------
# 日期规划
# ---------------------------------------------------------------------------
def resolve_today(config: Any) -> dt.date:
    run_date = str(getattr(config, "run_date", "") or "").strip()
    if run_date:
        day = parse_iso_date(run_date)
        if day is None:
            raise ValueError("运行日期格式应为 yyyy-MM-dd，收到 %r" % (run_date,))
        return day
    return today_shanghai()


def current_target_message_date(config: Any) -> str:
    """自动运行默认处理的消息发送日：运行日前一日。"""
    return (resolve_today(config) - dt.timedelta(days=1)).isoformat()


def plan_config_items(config: Any, *, today: Any = None) -> list[dict[str, Any]]:
    """返回待处理的业务项。

    - 手工 ``数据日期``：强制重做该数据日（即使已有 ready.flag）。
    - 自动：数据日期留空时，默认取运行日前一日发送的看板消息；
      无历史只跑当次；有历史则在近 10 日窗口内补未处理的消息日。
    """
    manual_date = str(getattr(config, "data_date", "") or "").strip()
    if manual_date:
        day = parse_iso_date(manual_date)
        if day is None:
            raise ValueError("数据日期格式应为 yyyy-MM-dd，收到 %r" % (manual_date,))
        return [
            {
                "data_date": day.isoformat(),
                "message_date": "",
                "manual": True,
            }
        ]

    work_dir = str(getattr(config, "work_dir", "") or "")
    if today is not None:
        today_day = parse_iso_date(today)
        if today_day is None:
            raise ValueError("today 需为日期：%r" % (today,))
    else:
        today_day = resolve_today(config)
    target = today_day - dt.timedelta(days=1)

    history = ready_data_dates(work_dir)
    if not history:
        return [
            {
                "data_date": "",
                "message_date": target.isoformat(),
                "manual": False,
            }
        ]

    processed = processed_message_days(work_dir)
    lookback = max(1, int(getattr(config, "backfill_lookback_days", BACKFILL_LOOKBACK_DAYS) or BACKFILL_LOOKBACK_DAYS))
    start = target - dt.timedelta(days=lookback - 1)
    items: list[dict[str, Any]] = []
    day = start
    while day <= target:
        text = day.isoformat()
        if text not in processed:
            items.append(
                {
                    "data_date": "",
                    "message_date": text,
                    "manual": False,
                }
            )
        day += dt.timedelta(days=1)
    return items


# 内部兼容名（包级标准入口见 _extranet.plan_work_items(entry, params)）
plan_work_items = plan_config_items


# ---------------------------------------------------------------------------
# 内网阶段：邮件/平台落盘与最终摆渡标记
# ---------------------------------------------------------------------------
def input_dir(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, INPUT_DIR_NAME)


def upload_dir(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, UPLOAD_DIR_NAME)


def query_dir(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, QUERY_DIR_NAME)


def intranet_mail_done_path(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, INTRANET_MAIL_DONE_FILENAME)


def is_intranet_mail_sent(date_dir_path: str) -> bool:
    return os.path.isfile(intranet_mail_done_path(date_dir_path))


def mark_intranet_mail_sent(
    date_dir_path: str, payload: Mapping[str, Any]
) -> str:
    return _write_json_atomic(intranet_mail_done_path(date_dir_path), dict(payload))


def ferry_done_path(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, FERRY_DONE_FILENAME)


def is_ferry_done(work_dir: str, data_date: str) -> bool:
    return os.path.isfile(ferry_done_path(date_dir(work_dir, data_date)))


def mark_ferry_done(
    work_dir: str,
    data_date: str,
    *,
    subjects: list[str] | tuple[str, ...] = (),
    attachments: list[str] | tuple[str, ...] = (),
    payload: Mapping[str, Any] | None = None,
) -> str:
    folder = date_dir(work_dir, data_date)
    os.makedirs(folder, exist_ok=True)
    data = dict(payload or {})
    data.setdefault("subjects", list(subjects or []))
    data.setdefault("attachments", [os.path.basename(str(p)) for p in attachments or []])
    data.setdefault(
        "finished_at",
        dt.datetime.now().astimezone().isoformat(timespec="seconds"),
    )
    return _write_json_atomic(ferry_done_path(folder), data)


def intranet_meta_path(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, INTRANET_META_FILENAME)


def read_intranet_meta(date_dir_path: str) -> dict[str, Any]:
    payload = read_json_file(intranet_meta_path(date_dir_path), {})
    return dict(payload) if isinstance(payload, Mapping) else {}


def write_intranet_meta(
    date_dir_path: str, meta: Mapping[str, Any]
) -> str:
    return _write_json_atomic(intranet_meta_path(date_dir_path), dict(meta))


def has_intranet_final(work_dir: str, data_date: str) -> bool:
    """内网阶段是否已产出最终结果（必须由内网阶段 meta/摆渡标记确认）。"""
    folder = date_dir(work_dir, data_date)
    paths = result_paths(folder, data_date)
    if not all(
        os.path.isfile(path) and os.path.getsize(path) > 0 for path in paths
    ):
        return False
    return os.path.isfile(intranet_meta_path(folder)) or os.path.isfile(
        ferry_done_path(folder)
    )


def intake_meta_path(date_dir_path: str) -> str:
    return os.path.join(date_dir_path, INTAKE_META_FILENAME)


def read_intake_meta(date_dir_path: str) -> dict[str, Any]:
    payload = read_json_file(intake_meta_path(date_dir_path), {})
    return dict(payload) if isinstance(payload, Mapping) else {}


def write_intake_meta(
    date_dir_path: str, meta: Mapping[str, Any]
) -> str:
    return _write_json_atomic(intake_meta_path(date_dir_path), dict(meta))


def list_date_dirs(work_dir: str) -> list[str]:
    """work_dir 下所有 yyyy-MM-dd 子目录（升序）。"""
    if not os.path.isdir(work_dir):
        return []
    dates: list[str] = []
    for name in os.listdir(work_dir):
        if not _DATE_DIR_RE.match(name):
            continue
        if os.path.isdir(os.path.join(work_dir, name)):
            dates.append(name)
    return sorted(dates)


def plan_intranet_work_items(
    config: Any, *, today: Any = None
) -> list[dict[str, Any]]:
    """内网阶段规划：手工日期强制重做；自动列出本地待处理日期或占位扫描邮件。"""
    manual_date = str(getattr(config, "data_date", "") or "").strip()
    if manual_date:
        day = parse_iso_date(manual_date)
        if day is None:
            raise ValueError("数据日期格式应为 yyyy-MM-dd，收到 %r" % (manual_date,))
        return [
            {
                "start_date": day.isoformat(),
                "end_date": day.isoformat(),
                "data_date": day.isoformat(),
                "manual": True,
            }
        ]
    del today
    work_dir = str(getattr(config, "work_dir", "") or "")
    items: list[dict[str, Any]] = []
    for name in list_date_dirs(work_dir):
        folder = date_dir(work_dir, name)
        if is_ferry_done(work_dir, name):
            continue
        has_final = has_intranet_final(work_dir, name)
        inner = input_dir(folder)
        has_input = False
        if os.path.isdir(inner):
            has_input = any(
                os.path.isfile(os.path.join(inner, filename))
                and filename.lower().endswith((".xlsx", ".xlsm"))
                for filename in os.listdir(inner)
            )
        if has_final or has_input:
            items.append(
                {
                    "start_date": name,
                    "end_date": name,
                    "data_date": name,
                    "manual": False,
                }
            )
    if items:
        return items
    # 自动模式可能需要从邮箱发现新的数据日；运行时再扫描邮箱
    return [
        {
            "start_date": "",
            "end_date": "",
            "data_date": "",
            "manual": False,
            "discover_email": True,
        }
    ]
