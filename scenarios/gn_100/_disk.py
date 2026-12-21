# -*- coding: utf-8 -*-
"""GN-100 落盘、数据日规划与文件命名。

数据日 = 昨日（运行日 − 1）；结果文件名中的 mm月DD日 为当天日期（运行日）。
目录：``{work_dir}/{数据日}/``（work_dir 已含 GN-100）。
"""
from __future__ import annotations

import datetime as dt
import os
import re
import zipfile
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_100._const import (
    BACKFILL_LOOKBACK_DAYS,
    DATA_KEYS,
    DEFAULT_OFFSET_DAYS,
    RAW_FILENAMES,
    RESULT_FILE_TEMPLATES,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_100._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _to_date(data_date: str) -> dt.date:
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{数据日}/``（work_dir 已含 GN-100）。"""
    return os.path.join(work_dir, _to_date(data_date).isoformat())


def is_ready(work_dir: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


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


def run_date_for_data_date(data_date: str) -> str:
    """数据日对应的运行日（当天日期，结果文件名使用）。"""
    day = _to_date(data_date) + dt.timedelta(days=DEFAULT_OFFSET_DAYS)
    return day.strftime("%Y-%m-%d")


def date_cn(day_text: str) -> str:
    """date → ``12月20日``（文件名与标题用，不补零）。"""
    day = _to_date(day_text)
    return "%d月%d日" % (day.month, day.day)


def result_file_name(kind: str, data_date: str) -> str:
    """结果文件：``1.特快业务TOP8省量收日通报（12月21日）.xlsx`` 等。"""
    template = RESULT_FILE_TEMPLATES.get(kind)
    if not template:
        raise ValueError("GN-100 未知结果文件类别：%r" % (kind,))
    return template.format(date_cn=date_cn(run_date_for_data_date(data_date)))


def result_path(folder: str, kind: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(kind, data_date))


def raw_file_name(kind: str) -> str:
    name = RAW_FILENAMES.get(kind)
    if not name:
        raise ValueError("GN-100 未知原始数据类别：%r" % (kind,))
    return name


def raw_path(folder: str, kind: str) -> str:
    return os.path.join(folder, raw_file_name(kind))


def find_previous_result(
    work_dir: str, kind: str, data_date: str
) -> str | None:
    """同月更早数据日的结果表（月度累计底表）；没有返回 None。"""
    target = _to_date(data_date)
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return None
    candidates: list[dt.date] = []
    for name in os.listdir(root):
        if not _DAY_DIR_RE.match(name):
            continue
        try:
            day = dt.date.fromisoformat(name)
        except ValueError:
            continue
        if (day.year, day.month) != (target.year, target.month):
            continue
        if day >= target:
            continue
        path = result_path(os.path.join(root, name), kind, name)
        if (
            os.path.isfile(path)
            and os.path.getsize(path) > 0
            and zipfile.is_zipfile(path)
        ):
            candidates.append(day)
    if not candidates:
        return None
    latest = max(candidates)
    return result_path(
        os.path.join(root, latest.isoformat()), kind, latest.isoformat()
    )


def plan_data_dates(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[str]:
    """手工指定（可多日，自动升序）否则按近窗补缺（对齐 AGENTS.md §6.4）：

    - 盘上完全没有 ready：只跑当前应跑日（昨日）一次，不扫满近窗；
    - 已有历史 ready：从 max(近窗起点, 最早就绪日) 扫到当前应跑日，只补缺口。
    """
    manual = [
        str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()
    ]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = _to_date(day).isoformat()
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return sorted(out)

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
