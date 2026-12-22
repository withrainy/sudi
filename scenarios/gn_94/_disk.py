# -*- coding: utf-8 -*-
"""GN-94 落盘、报告月规划、31 省文件名与原始表校验。"""
from __future__ import annotations

import datetime as dt
import os
import zipfile
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_94._const import (
    PROVINCE_COUNT,
    PROVINCE_FILE_TEMPLATE,
    PROVINCE_LIST,
    REPORT_TITLE,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_94._config import IntranetConfig


def report_month_start_for_run(run_day: dt.date | None = None) -> dt.date:
    day = run_day or dt.date.today()
    last = day.replace(day=1) - dt.timedelta(days=1)
    return dt.date(last.year, last.month, 1)


def require_report_month_start(day_text: str) -> str:
    text = (day_text or "").strip()[:10]
    try:
        day = dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(
            "GN-94 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "GN-94 月报「数据日期」必须填目标报告月的1号，收到 %s"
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
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y-%m")


def report_month_compact(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def report_query_period(data_date: str) -> dict[str, str]:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    year = start.year
    end_month = start.month
    return {
        "STATIS_DATE_START_1": "%04d-01" % year,
        "STATIS_DATE_END_1": "%04d-%02d" % (year, end_month),
        "CONT_DATE_START_1": "%04d-01" % (year - 1),
        "CONT_DATE_END_1": "%04d-%02d" % (year - 1, end_month),
    }


def report_period_label(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%04d年1-%d月" % (start.year, start.month)


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, require_report_month_start(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def province_file_name(index: int, province_name: str, data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return PROVINCE_FILE_TEMPLATE % (index, province_name, start.month)


def province_path(
    folder: str, data_date: str, index: int, province_name: str
) -> str:
    return os.path.join(
        folder,
        province_file_name(index, province_name, data_date),
    )


def province_file_names(data_date: str) -> list[str]:
    return [
        province_file_name(index, name, data_date)
        for index, (_code, name) in enumerate(PROVINCE_LIST, start=1)
    ]


def province_paths(folder: str, data_date: str) -> list[str]:
    return [
        province_path(folder, data_date, index, name)
        for index, (_code, name) in enumerate(PROVINCE_LIST, start=1)
    ]


def is_valid_province_xlsx(
    path: str, province_name: str = ""
) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        if os.path.getsize(path) < 64:
            return False
        with zipfile.ZipFile(path, "r") as archive:
            names = set(archive.namelist())
            if "xl/worksheets/sheet1.xml" not in names:
                return False
            if archive.testzip() is not None:
                return False
            sheet_xml = archive.read("xl/worksheets/sheet1.xml")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    title = REPORT_TITLE.encode("utf-8")
    if title not in sheet_xml:
        return False
    if province_name and province_name.encode("utf-8") not in sheet_xml:
        return False
    return True


def missing_provinces(folder: str, data_date: str) -> list[dict[str, str]]:
    missing: list[dict[str, str]] = []
    for index, (code, name) in enumerate(PROVINCE_LIST, start=1):
        path = province_path(folder, data_date, index, name)
        if is_valid_province_xlsx(path, name):
            continue
        missing.append(
            {
                "index": str(index),
                "code": code,
                "name": name,
                "path": path,
            }
        )
    return missing


def provinces_complete(folder: str, data_date: str) -> bool:
    if len(PROVINCE_LIST) != PROVINCE_COUNT:
        return False
    return not missing_provinces(folder, data_date)


def clear_scene_outputs(folder: str, data_date: str) -> None:
    """手工指定报告月重做：清省表、ZIP、幂等标记与发信记录。"""
    if not folder or not os.path.isdir(folder):
        return
    for path in province_paths(folder, data_date):
        if not os.path.isfile(path):
            continue
        try:
            os.remove(path)
        except OSError:
            pass
    for name in os.listdir(folder):
        if not name.lower().endswith((".zip", ".part")):
            continue
        path = os.path.join(folder, name)
        if not os.path.isfile(path):
            continue
        try:
            os.remove(path)
        except OSError:
            pass
    for name in ("ready.flag", "processed.flag", "downloaded.flag"):
        path = os.path.join(folder, name)
        if not os.path.isfile(path):
            continue
        try:
            os.remove(path)
        except OSError:
            pass
    mail_dir = os.path.join(folder, ".mail_sent")
    if os.path.isdir(mail_dir):
        import shutil

        shutil.rmtree(mail_dir, ignore_errors=True)


def plan_data_dates(
    config: "IntranetConfig",
    *,
    today: dt.date | None = None,
) -> list[str]:
    manual = [
        str(d).strip()[:10]
        for d in (config.data_dates or ())
        if str(d).strip()
    ]
    if manual:
        seen = set()
        out = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_report_month_start(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out
    latest_text = report_month_start_for_run(today).strftime("%Y-%m-%d")
    if is_ready(config.work_dir, latest_text):
        return []
    return [latest_text]
