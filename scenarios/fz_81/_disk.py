# -*- coding: utf-8 -*-
"""FZ-81 落盘与区间规划。

日报目录 ``{work_dir}/{数据日}/``，数据日 = 运行日 − 15。
周报目录 ``{work_dir}/{周一}_{周日}/``，区间为运行日所在周的上上周。
手工起止只跑指定目标；自动时日报近 10 日补缺，周报只看当期是否已齐。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.fz_81._const import (
    BACKFILL_LOOKBACK_DAYS,
    DAILY_OFFSET_DAYS,
    FERRY_DONE_FILENAME,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.fz_81._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DAILY_XLSX_RE = re.compile(r"^理赔及时率（T-\d+）-\d{4}-\d{2}-\d{2}\.xlsx$")
_WEEKLY_XLSX_RE = re.compile(
    r"^理赔及时率（\d{4}-\d{2}-\d{2}至\d{4}-\d{2}-\d{2}）\.xlsx$"
)


def daily_query_date(run_day: dt.date) -> str:
    return (run_day - dt.timedelta(days=DAILY_OFFSET_DAYS)).isoformat()


def weekly_query_range(run_day: dt.date) -> tuple[str, str]:
    """运行日所在周的上上周周一至周日。"""
    this_monday = run_day - dt.timedelta(days=run_day.weekday())
    start = this_monday - dt.timedelta(days=14)
    end = start + dt.timedelta(days=6)
    return start.isoformat(), end.isoformat()


def period_dir_name(start: str, end: str) -> str:
    s = (start or "").strip()[:10]
    e = (end or "").strip()[:10]
    if not s or not e:
        raise ValueError("区间起止日期不能为空")
    if s == e:
        return s
    return "%s_%s" % (s, e)


def period_dir(work_dir: str, start: str, end: str) -> str:
    return os.path.join(work_dir, period_dir_name(start, end))


def _is_result_xlsx(name: str, *, daily: bool) -> bool:
    if daily:
        return bool(_DAILY_XLSX_RE.match(name))
    return bool(_WEEKLY_XLSX_RE.match(name))


def result_xlsx_path(work_dir: str, start: str, end: str, *, daily: bool) -> str:
    folder = period_dir(work_dir, start, end)
    if not os.path.isdir(folder):
        return ""
    for name in sorted(os.listdir(folder)):
        if _is_result_xlsx(name, daily=daily):
            return os.path.join(folder, name)
    return ""


def is_report_complete(work_dir: str, start: str, end: str, *, daily: bool) -> bool:
    return bool(result_xlsx_path(work_dir, start, end, daily=daily))


def ferry_done_path(work_dir: str, start: str, end: str) -> str:
    return os.path.join(period_dir(work_dir, start, end), FERRY_DONE_FILENAME)


def is_ferry_done(work_dir: str, start: str, end: str) -> bool:
    return os.path.isfile(ferry_done_path(work_dir, start, end))


def mark_ferry_done(
    work_dir: str,
    start: str,
    end: str,
    *,
    subjects: list[str] | None = None,
) -> str:
    root = period_dir(work_dir, start, end)
    os.makedirs(root, exist_ok=True)
    path = ferry_done_path(work_dir, start, end)
    payload = {
        "start": start,
        "end": end,
        "subjects": list(subjects or []),
        "finished_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
    return path


def list_ready_daily_dates(work_dir: str) -> set[str]:
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return set()
    out: set[str] = set()
    for name in os.listdir(root):
        if not _DAY_DIR_RE.match(name):
            continue
        if is_report_complete(root, name, name, daily=True):
            out.add(name)
    return out


def _expand_days(start: str, end: str) -> list[tuple[str, str]]:
    s = dt.date.fromisoformat(start[:10])
    e = dt.date.fromisoformat(end[:10])
    if e < s:
        raise ValueError("end_date 早于 start_date")
    out: list[tuple[str, str]] = []
    day = s
    while day <= e:
        text = day.isoformat()
        out.append((text, text))
        day += dt.timedelta(days=1)
    return out


def expected_daily_periods(
    work_dir: str,
    *,
    today: dt.date,
    manual_start: str = "",
    manual_end: str = "",
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """日报应覆盖的数据日（含已齐）。无历史只有当天的 T−15。"""
    if manual_start and manual_end:
        return _expand_days(manual_start, manual_end)
    latest = dt.date.fromisoformat(daily_query_date(today))
    ready = list_ready_daily_dates(work_dir)
    if not ready:
        text = latest.isoformat()
        return [(text, text)]
    earliest = min(dt.date.fromisoformat(d) for d in ready)
    lookback_start = latest - dt.timedelta(days=lookback_days - 1)
    first = max(lookback_start, earliest)
    out: list[tuple[str, str]] = []
    day = first
    while day <= latest:
        text = day.isoformat()
        out.append((text, text))
        day += dt.timedelta(days=1)
    return out


def plan_daily_periods(
    work_dir: str,
    *,
    today: dt.date,
    manual_start: str = "",
    manual_end: str = "",
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """日报仍缺结果表的数据日。"""
    if manual_start and manual_end:
        return _expand_days(manual_start, manual_end)
    return [
        (start, end)
        for start, end in expected_daily_periods(
            work_dir,
            today=today,
            lookback_days=lookback_days,
        )
        if not is_report_complete(work_dir, start, end, daily=True)
    ]


_WEEK_DIR_RE = re.compile(
    r"^(?P<start>\d{4}-\d{2}-\d{2})_(?P<end>\d{4}-\d{2}-\d{2})$"
)


def weeks_inside(start: str, end: str) -> list[tuple[str, str]]:
    """起止范围内每个完整的周一至周日。"""
    s = dt.date.fromisoformat(start[:10])
    e = dt.date.fromisoformat(end[:10])
    if e < s:
        raise ValueError("end_date 早于 start_date")
    day = s + dt.timedelta(days=(7 - s.weekday()) % 7)
    out: list[tuple[str, str]] = []
    while day + dt.timedelta(days=6) <= e:
        out.append((day.isoformat(), (day + dt.timedelta(days=6)).isoformat()))
        day += dt.timedelta(days=7)
    return out


def list_ready_weeks(work_dir: str) -> set[tuple[str, str]]:
    root = (work_dir or "").strip()
    if not root or not os.path.isdir(root):
        return set()
    out: set[tuple[str, str]] = set()
    for name in os.listdir(root):
        matched = _WEEK_DIR_RE.match(name)
        if not matched:
            continue
        start, end = matched.group("start"), matched.group("end")
        if is_report_complete(root, start, end, daily=False):
            out.add((start, end))
    return out


def expected_weekly_periods(
    work_dir: str,
    *,
    today: dt.date,
    manual_start: str = "",
    manual_end: str = "",
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
    calendar_weeks: bool = False,
) -> list[tuple[str, str]]:
    """周报应覆盖的区间（含已齐）。

    无历史只跑当前上上周。有历史则把近窗运行日映射成周区间，只留到最早成功周为止。
    ``calendar_weeks`` 时，手工起止改成其中每个完整自然周，而不是整段当作一次查询。
    """
    if manual_start and manual_end:
        if calendar_weeks:
            return weeks_inside(manual_start, manual_end)
        start = manual_start[:10]
        end = manual_end[:10]
        start_d = dt.date.fromisoformat(start)
        end_d = dt.date.fromisoformat(end)
        if start_d.weekday() != 0:
            raise ValueError(
                "FZ-81 周报手工区间起始必须是周一，收到 %s（weekday=%s）"
                % (start, start_d.weekday())
            )
        if end_d != start_d + dt.timedelta(days=6):
            raise ValueError(
                "FZ-81 周报手工区间须为周一至周日（起+6=止），收到 %s～%s"
                % (start, end)
            )
        return [(start, end)]
    current = weekly_query_range(today)
    ready = list_ready_weeks(work_dir)
    if not ready:
        return [current]
    lookback_run = today - dt.timedelta(days=lookback_days - 1)
    oldest = weekly_query_range(lookback_run)[0]
    earliest = min(start for start, _end in ready)
    first = max(oldest, earliest)
    out: list[tuple[str, str]] = []
    day = lookback_run
    while day <= today:
        period = weekly_query_range(day)
        if first <= period[0] <= current[0] and period not in out:
            out.append(period)
        day += dt.timedelta(days=1)
    if current not in out and current[0] >= first:
        out.append(current)
    return out


def plan_weekly_periods(
    work_dir: str,
    *,
    today: dt.date,
    manual_start: str = "",
    manual_end: str = "",
    calendar_weeks: bool = False,
) -> list[tuple[str, str]]:
    """周报仍缺结果表的区间。"""
    periods = expected_weekly_periods(
        work_dir,
        today=today,
        manual_start=manual_start,
        manual_end=manual_end,
        calendar_weeks=calendar_weeks,
    )
    if manual_start and manual_end:
        return periods
    return [
        (start, end)
        for start, end in periods
        if not is_report_complete(work_dir, start, end, daily=False)
    ]


def _scoped_periods(
    config: "IntranetConfig",
    *,
    today: dt.date,
    manual: bool,
    expected: bool,
) -> list[tuple[str, str, str]]:
    """返回 (daily|weekly, start, end)。日报在前，周报在后。"""
    from sudi_rpa.scenarios.fz_81._const import covers_daily, covers_weekly

    manual_start = config.start_date if manual else ""
    manual_end = config.end_date if manual else ""
    items: list[tuple[str, str, str]] = []
    if covers_daily(config.entry):
        periods = (
            expected_daily_periods(
                config.work_dir,
                today=today,
                manual_start=manual_start,
                manual_end=manual_end,
            )
            if expected
            else plan_daily_periods(
                config.work_dir,
                today=today,
                manual_start=manual_start,
                manual_end=manual_end,
            )
        )
        items.extend(("daily", start, end) for start, end in periods)
    if covers_weekly(config.entry):
        # 合并入口的手工日期：只重做范围内的完整自然周。单跑周报时整段就是查询区间。
        calendar_weeks = covers_daily(config.entry)
        periods = (
            expected_weekly_periods(
                config.work_dir,
                today=today,
                manual_start=manual_start,
                manual_end=manual_end,
                calendar_weeks=calendar_weeks,
            )
            if expected
            else plan_weekly_periods(
                config.work_dir,
                today=today,
                manual_start=manual_start,
                manual_end=manual_end,
                calendar_weeks=calendar_weeks,
            )
        )
        items.extend(("weekly", start, end) for start, end in periods)
    return items


def plan_download_periods(config: "IntranetConfig", *, today: dt.date | None = None) -> list[tuple[str, str]]:
    """仍缺结果表、需要开页面的区间。摆渡缺口不在这里（不开浏览器）。"""
    from sudi_rpa.scenarios.fz_81._config import manual_date_range
    from sudi_rpa.scenarios.fz_81._const import wants_download

    if not wants_download(config.entry):
        return []
    today = today or dt.date.today()
    manual = manual_date_range(config)
    items = _scoped_periods(config, today=today, manual=manual, expected=False)
    if manual:
        return [(start, end) for _kind, start, end in items]
    return [
        (start, end)
        for kind, start, end in items
        if not is_report_complete(config.work_dir, start, end, daily=(kind == "daily"))
    ]


def plan_run_periods(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[tuple[str, str, str]]:
    """要执行的 (种类, 起, 止)：缺表，或表齐但还要摆渡。手工日期重做指定目标。"""
    from sudi_rpa.scenarios.fz_81._config import manual_date_range
    from sudi_rpa.scenarios.fz_81._const import wants_download, wants_ferry

    today = today or dt.date.today()
    manual = manual_date_range(config)
    items = _scoped_periods(config, today=today, manual=manual, expected=True)
    if manual:
        return items
    need: list[tuple[str, str, str]] = []
    for kind, start, end in items:
        report_ok = is_report_complete(
            config.work_dir, start, end, daily=(kind == "daily")
        )
        if wants_download(config.entry) and not report_ok:
            need.append((kind, start, end))
            continue
        if (
            wants_ferry(config.entry)
            and config.send_ferry
            and report_ok
            and not is_ferry_done(config.work_dir, start, end)
        ):
            need.append((kind, start, end))
    return need
