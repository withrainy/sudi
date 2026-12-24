# -*- coding: utf-8 -*-
"""GN-95 落盘、日期窗口规划、文件命名与原始表校验。

数据日期 D（yyyy-MM-dd）就是运行当天日期：
  * 表1：D 所在月 1 号 ~ D-2；
  * 表2：D 所在月 1 号 ~ D-1；
  * 原始表/结果文件名都带 D（原始表 yyyyMMdd，结果文件 mmDD）。
留空时自动按近 10 日窗口补缺（只补调度日：每周一、周四及每月 4 号）；
无历史 ready 时只跑当天，不扫空近窗。手工指定数据日期即强制重做。
"""
from __future__ import annotations

import datetime as dt
import os
import re
import shutil
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_95._const import (
    BACKFILL_LOOKBACK_DAYS,
    MIX_RAW_FILE_TEMPLATE,
    RESULT_FILE_TEMPLATE,
    RESULT_TITLE_TEMPLATE,
    SCHEDULE_MONTH_DAY,
    SCHEDULE_WEEKDAYS,
    SHOULD_RAW_FILE_TEMPLATE,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_95._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
TABLE_KEYS = ("mix", "should")


# ---------------------------------------------------------------------------
# 日期
# ---------------------------------------------------------------------------

def normalize_data_date(day_text: str) -> str:
    """校验并归一化数据日期为 yyyy-MM-dd。"""
    text = str(day_text or "").strip()[:10]
    try:
        day = dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(
            "GN-95 数据日期格式应为 yyyy-MM-dd，收到 %r" % (day_text,)
        ) from exc
    return day.isoformat()


def data_date_value(data_date: str) -> dt.date:
    return dt.date.fromisoformat(normalize_data_date(data_date))


def month_start(data_date: str) -> dt.date:
    day = data_date_value(data_date)
    return day.replace(day=1)


def yyyymmdd(data_date: str) -> str:
    return data_date_value(data_date).strftime("%Y%m%d")


def mmdd(data_date: str) -> str:
    return data_date_value(data_date).strftime("%m%d")


def mix_date_range(data_date: str) -> tuple[str, str]:
    """表1 查询区间：当月 1 号 ~ t-2。"""
    day = data_date_value(data_date)
    start = day.replace(day=1)
    end = day - dt.timedelta(days=2)
    if end < start:
        raise ValueError(
            "GN-95 数据日期 %s 过早：表1 结束日期 t-2=%s 早于当月 1 号 %s"
            % (day.isoformat(), end.isoformat(), start.isoformat())
        )
    return start.isoformat(), end.isoformat()


def should_date_range(data_date: str) -> tuple[str, str]:
    """表2 查询区间：当月 1 号 ~ t-1。"""
    day = data_date_value(data_date)
    start = day.replace(day=1)
    end = day - dt.timedelta(days=1)
    if end < start:
        raise ValueError(
            "GN-95 数据日期 %s 过早：表2 结束日期 t-1=%s 早于当月 1 号 %s"
            % (day.isoformat(), end.isoformat(), start.isoformat())
        )
    return start.isoformat(), end.isoformat()


def previous_month_slash(data_date: str) -> str:
    """表2 表单附带字段 dateMonth，形如 2026/11（数据日的上一自然月）。"""
    start = month_start(data_date)
    prev = start - dt.timedelta(days=1)
    return "%04d/%02d" % (prev.year, prev.month)


# ---------------------------------------------------------------------------
# 落盘路径
# ---------------------------------------------------------------------------

def mix_raw_file_name(data_date: str) -> str:
    return MIX_RAW_FILE_TEMPLATE.format(yyyymmdd=yyyymmdd(data_date))


def should_raw_file_name(data_date: str) -> str:
    return SHOULD_RAW_FILE_TEMPLATE.format(yyyymmdd=yyyymmdd(data_date))


def raw_file_name(table_key: str, data_date: str) -> str:
    if table_key == "mix":
        return mix_raw_file_name(data_date)
    if table_key == "should":
        return should_raw_file_name(data_date)
    raise ValueError("GN-95 未知原始表：%r" % (table_key,))


def mix_raw_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, mix_raw_file_name(data_date))


def should_raw_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, should_raw_file_name(data_date))


def raw_path(folder: str, table_key: str, data_date: str) -> str:
    return os.path.join(folder, raw_file_name(table_key, data_date))


def result_file_name(data_date: str) -> str:
    return RESULT_FILE_TEMPLATE.format(mmdd=mmdd(data_date))


def result_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(data_date))


def result_title(data_date: str) -> str:
    day = data_date_value(data_date)
    return RESULT_TITLE_TEMPLATE.format(
        year=day.year, month=day.month, day=day.day
    )


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, normalize_data_date(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    return os.path.isfile(
        os.path.join(scene_day_dir(work_dir, data_date), "ready.flag")
    )


def list_ready_dates(work_dir: str) -> set[str]:
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return set()
    out: set[str] = set()
    for name in os.listdir(root):
        if not _DAY_DIR_RE.match(name):
            continue
        if os.path.isfile(os.path.join(root, name, "ready.flag")):
            out.add(name)
    return out


# ---------------------------------------------------------------------------
# 调度 / 补数
# ---------------------------------------------------------------------------

def is_scheduled_day(day: dt.date) -> bool:
    """每周一、周四，或每月 4 号。"""
    return day.weekday() in SCHEDULE_WEEKDAYS or day.day == SCHEDULE_MONTH_DAY


def plan_data_dates(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[str]:
    """手工指定数据日期（强制重做），留空按近窗补缺。

    - 盘上完全没有 ready：只跑当天一次（不扫空 10 日窗口）；
    - 已有历史 ready：从 ``max(近窗起点, 最早就绪日)`` 扫到当天，
      只补调度日（周一/周四/4号）及当天，已有的跳过。
    """
    manual = [
        str(d).strip()[:10]
        for d in (config.data_dates or ())
        if str(d).strip()
    ]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10 or day in seen:
                continue
            text = normalize_data_date(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return sorted(out)

    latest = today or dt.date.today()
    latest_text = latest.isoformat()
    ready = list_ready_dates(config.work_dir)
    if not ready:
        return [latest_text]

    earliest = min(dt.date.fromisoformat(text) for text in ready)
    lookback_start = latest - dt.timedelta(days=BACKFILL_LOOKBACK_DAYS - 1)
    first = max(lookback_start, earliest)
    out: list[str] = []
    day = first
    while day <= latest:
        text = day.isoformat()
        if text not in ready and (
            day == latest or is_scheduled_day(day)
        ):
            out.append(text)
        day += dt.timedelta(days=1)
    return out


# ---------------------------------------------------------------------------
# 完成状态与清理
# ---------------------------------------------------------------------------

def missing_tables(folder: str, data_date: str) -> list[str]:
    """返回缺失或无效的原始表键（'mix'/'should'）。"""
    from sudi_rpa.scenarios.gn_95._report import (
        is_valid_mix_raw,
        is_valid_should_raw,
    )

    missing: list[str] = []
    mix = mix_raw_path(folder, data_date)
    if not is_valid_mix_raw(mix):
        missing.append("mix")
    should = should_raw_path(folder, data_date)
    if not is_valid_should_raw(should, data_date):
        missing.append("should")
    return missing


def tables_complete(folder: str, data_date: str) -> bool:
    return not missing_tables(folder, data_date)


def remove_file_quietly(path: str) -> None:
    try:
        if path and os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def remove_raw_table(folder: str, table_key: str, data_date: str) -> None:
    """删除一张原始表及临时/失败文件（重试或强制重做前清理）。"""
    if not folder:
        return
    dest = raw_path(folder, table_key, data_date)
    for candidate in (
        dest,
        dest + ".part",
        dest + ".tmp",
        dest + ".invalid.xlsx",
        dest + ".invalid.xls",
    ):
        remove_file_quietly(candidate)


def clear_scene_outputs(folder: str, data_date: str) -> None:
    """手工指定数据日期重做：清原始表、结果文件、幂等标记与发信记录。"""
    if not folder or not os.path.isdir(folder):
        return
    for key in TABLE_KEYS:
        remove_raw_table(folder, key, data_date)
    result = result_path(folder, data_date)
    for candidate in (
        result,
        result + ".part",
        result + ".tmp",
        result + ".invalid.xlsx",
    ):
        remove_file_quietly(candidate)
    for name in os.listdir(folder):
        if name.endswith((".part", ".tmp")):
            remove_file_quietly(os.path.join(folder, name))
    for name in ("ready.flag", "processed.flag", "downloaded.flag"):
        remove_file_quietly(os.path.join(folder, name))
    mail_dir = os.path.join(folder, ".mail_sent")
    if os.path.isdir(mail_dir):
        shutil.rmtree(mail_dir, ignore_errors=True)
