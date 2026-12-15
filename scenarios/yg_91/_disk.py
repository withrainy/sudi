# -*- coding: utf-8 -*-
"""YG-91 落盘与数据日规划：四张原始表 + 结果文件，按数据日目录幂等。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.scenarios.yg_91._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DETAIL_FILE,
    RESULT_FILE,
    STAT_END_OFFSET_DAYS,
    STAT_START_MONTH_DAY,
    SUMMARY_LETTER_FILE,
    SUMMARY_STUDENT_FILE,
    TABLE_DETAIL,
    TABLE_KINDS,
    TABLE_LETTER,
    TABLE_STUDENT,
    TABLE_VIOLATION,
    VIOLATION_FILE,
    VIOLATION_OFFSET_DAYS,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.yg_91._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def data_date_for_run(run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS) -> str:
    """运行日 → 数据日（yyyy-MM-dd）。"""
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def yyyymmdd(data_date: str) -> str:
    """'2026-12-15' → '20261215'（文件名用）。"""
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text).strftime("%Y%m%d")
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{数据日}/``（work_dir 已含 YG-91）。"""
    return os.path.join(work_dir, (data_date or "").strip()[:10])


def _file_name(template: str, data_date: str) -> str:
    return template.format(D=yyyymmdd(data_date))


def table_file_name(data_date: str, kind: str) -> str:
    """按数据表类别返回需求命名的原始表文件名。"""
    if kind == TABLE_STUDENT:
        return _file_name(SUMMARY_STUDENT_FILE, data_date)
    if kind == TABLE_LETTER:
        return _file_name(SUMMARY_LETTER_FILE, data_date)
    if kind == TABLE_DETAIL:
        return _file_name(DETAIL_FILE, data_date)
    if kind == TABLE_VIOLATION:
        return _file_name(VIOLATION_FILE, data_date)
    raise ValueError("YG-91 未知数据表类别：%r" % (kind,))


def table_path(folder: str, data_date: str, kind: str) -> str:
    """某数据日目录下的原始表路径。"""
    return os.path.join(folder, table_file_name(data_date, kind))


def result_file_name(data_date: str) -> str:
    """结果文件：投递环节高录通报_yyyyMMdd.xlsx。"""
    return _file_name(RESULT_FILE, data_date)


def result_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(data_date))


def summary_window(data_date: str) -> tuple[str, str]:
    """汇总表 / 明细表查询窗：起始固定 yyyy-07-08，结束 t-2。

    yyyy 取数据日所属的高录监控年度（7 月起算）；如 2026-12-15 → 2026-07-08。
    """
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    year = day.year if day.month >= STAT_START_MONTH_DAY[0] else day.year - 1
    start = dt.date(year, STAT_START_MONTH_DAY[0], STAT_START_MONTH_DAY[1])
    end = day - dt.timedelta(days=STAT_END_OFFSET_DAYS)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def violation_window(data_date: str) -> tuple[str, str]:
    """违规详情查询窗：起始/结束均为 t-1（运行日 - 1 当天）。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    target = day - dt.timedelta(days=VIOLATION_OFFSET_DAYS)
    text = target.strftime("%Y-%m-%d")
    return text, text


def is_ready(work_dir: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
    return os.path.isfile(os.path.join(scene_day_dir(work_dir, data_date), "ready.flag"))


def tables_complete(folder: str, data_date: str) -> bool:
    """四张原始表都已落盘且内容有效（登录页 HTML 不算有效）。"""
    return all(
        is_valid_download_file(table_path(folder, data_date, kind))
        for kind in TABLE_KINDS
    )


def list_ready_dates(work_dir: str) -> set[str]:
    """``work_dir`` 下已有 ``ready.flag`` 的数据日。"""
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


def plan_data_dates(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[str]:
    """手工指定（可多日）则按给定列表；否则自动规划（对齐 AGENTS.md §6.4）：

    - 盘上**完全没有** ready：只跑当前应跑日一次，不扫满近窗；
    - 已有历史 ready：从 ``max(近窗起点, 最早就绪日)`` 扫到当前应跑日，只补缺口。
    """
    manual = [
        str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()
    ]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10 or day in seen:
                continue
            # 校验日期格式，避免后续拼文件名时才报错
            dt.date.fromisoformat(day)
            seen.add(day)
            out.append(day)
        return out

    latest = (today or dt.date.today()) - dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    latest_text = latest.strftime("%Y-%m-%d")
    ready = list_ready_dates(config.work_dir)

    if not ready:
        return [latest_text]

    earliest = min(dt.date.fromisoformat(d) for d in ready)
    lookback_start = latest - dt.timedelta(days=BACKFILL_LOOKBACK_DAYS - 1)
    first = max(lookback_start, earliest)

    out: list[str] = []
    day = first
    while day <= latest:
        text = day.strftime("%Y-%m-%d")
        if text not in ready:
            out.append(text)
        day += dt.timedelta(days=1)
    return out
