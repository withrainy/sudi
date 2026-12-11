# -*- coding: utf-8 -*-
"""GN-37 月报落盘：键=报告月1号。留空取运行日所在月；手工指定才重下。

本阶段「已齐」= 原始 CSV 有效且有 downloaded.flag。
制表接入后，预判应改为只认 ready.flag，下载仍跳过已有 CSV。
"""
from __future__ import annotations

import datetime as dt
import os
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_37._const import FILE_TITLE
from sudi_rpa.scenarios.gn_37._export import is_valid_raw_csv

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_37._config import IntranetConfig

DOWNLOADED_FLAG = "downloaded.flag"


def report_month_start_for_run(run_day: dt.date | None = None) -> dt.date:
    """运行日所在自然月的 1 号（需求：月份=当月）。"""
    day = run_day or dt.date.today()
    return dt.date(day.year, day.month, 1)


def require_report_month_start(day_text: str) -> str:
    day = dt.date.fromisoformat((day_text or "").strip()[:10])
    if day.day != 1:
        raise ValueError(
            "GN-37 月报「数据日期」必须填目标报告月的1号，收到 %s"
            % day.isoformat()
        )
    return day.strftime("%Y-%m-%d")


def report_month_bounds(data_date: str) -> tuple[str, str]:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    if start.month == 12:
        end = dt.date(start.year, 12, 31)
    else:
        end = dt.date(start.year, start.month + 1, 1) - dt.timedelta(days=1)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def report_month_param(data_date: str) -> str:
    """查询条件「月份」，形如 2026-12。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y-%m")


def raw_csv_name(data_date: str) -> str:
    """XX月大客户欠费账龄分析月报00000100.csv。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%d月%s.csv" % (start.month, FILE_TITLE)


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, require_report_month_start(data_date))


def csv_path(work_dir: str, data_date: str) -> str:
    return os.path.join(scene_day_dir(work_dir, data_date), raw_csv_name(data_date))


def is_download_done(work_dir: str, data_date: str) -> bool:
    folder = scene_day_dir(work_dir, data_date)
    if not is_valid_raw_csv(os.path.join(folder, raw_csv_name(data_date))):
        return False
    return os.path.isfile(os.path.join(folder, DOWNLOADED_FLAG))


def mark_downloaded(folder: str, *, month: str, attachment: str) -> None:
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, DOWNLOADED_FLAG)
    with open(path, "w", encoding="utf-8") as handle:
        handle.write("month=%s\nattachment=%s\n" % (month, attachment))


def clear_download(folder: str, csv_name: str) -> None:
    if not folder or not os.path.isdir(folder):
        return
    for name in (csv_name, DOWNLOADED_FLAG, "ready.flag"):
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            os.remove(path)


def plan_data_dates(config: "IntranetConfig") -> list[str]:
    """手工：报告月 1 号列表（强制重下）。留空：当月已下载则空。"""
    manual = [str(d).strip()[:10] for d in (config.data_dates or ()) if str(d).strip()]
    if manual:
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_report_month_start(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out

    latest = report_month_start_for_run().strftime("%Y-%m-%d")
    if is_download_done(config.work_dir, latest):
        return []
    return [latest]

