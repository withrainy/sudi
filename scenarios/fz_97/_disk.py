# -*- coding: utf-8 -*-
"""FZ-97 本地落盘：12 张原始表完整性、补数规划、邮件标记、读盘。

目录：``{work_dir}/{start}_{end}/``
文件：需求书命名的 12 张原始表平铺（``.xls``，兼容手工放入的 ``.xlsx``）
标记：``.mail_done.json``（两封邮件按组记录；支持只补发未成功的一封）
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import Any

from sudi_rpa.scenarios.fz_97._const import (
    BACKFILL_LOOKBACK_DAYS,
    MAIL_DONE_FILENAME,
    SCHEDULE_WEEKDAY,
)
from sudi_rpa.scenarios.fz_97._dates import (
    calc_window,
    implied_run_date,
    period_work_dir,
)
from sudi_rpa.scenarios.fz_97._reports import (
    REPORTS,
    REPORTS_BY_KEY,
    ReportSpec,
    report_filename_candidates,
)

PERIOD_DIR_RE = re.compile(
    r"^(?P<start>\d{4}-\d{2}-\d{2})_(?P<end>\d{4}-\d{2}-\d{2})$"
)


# ---------------------------------------------------------------------------
# 原始表文件
# ---------------------------------------------------------------------------
def existing_report_path(
    work_dir: str, start: str, end: str, spec: ReportSpec | str
) -> str:
    """区间目录内已存在的某张表路径；没有返回空串。"""
    s = REPORTS_BY_KEY[spec] if isinstance(spec, str) else spec
    folder = period_work_dir(work_dir, start[:10], end[:10])
    for name in report_filename_candidates(s, start[:10], end[:10]):
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            return path
    return ""


def missing_report_specs(work_dir: str, start: str, end: str) -> list[ReportSpec]:
    return [
        spec
        for spec in REPORTS
        if not existing_report_path(work_dir, start, end, spec)
    ]


def reports_complete(work_dir: str, start: str, end: str) -> bool:
    """12 张原始表是否齐全（文件名；下载成功后原子落盘）。"""
    return not missing_report_specs(work_dir, start, end)


# FZ-84 同构命名兼容
def is_report_complete(work_dir: str, start: str, end: str) -> bool:
    return reports_complete(work_dir, start, end)


def complete_periods_on_disk(work_dir: str) -> set[tuple[str, str]]:
    """已完整（12 张齐）的业务区间集合；以区间目录名为准。"""
    complete: set[tuple[str, str]] = set()
    if not os.path.isdir(work_dir):
        return complete
    for name in os.listdir(work_dir):
        path = os.path.join(work_dir, name)
        if not os.path.isdir(path):
            continue
        m = PERIOD_DIR_RE.match(name)
        if not m:
            continue
        key = (m.group("start"), m.group("end"))
        if reports_complete(work_dir, key[0], key[1]):
            complete.add(key)
    return complete


def latest_complete_period(work_dir: str) -> tuple[str, str] | None:
    """业务上最新的完整区间（按 end、start 排，不看 mtime）。"""
    complete = complete_periods_on_disk(work_dir)
    if not complete:
        return None
    return max(complete, key=lambda se: (se[1], se[0]))


# ---------------------------------------------------------------------------
# 邮件成功标记
# ---------------------------------------------------------------------------
def mail_done_path(work_dir: str, start: str, end: str) -> str:
    return os.path.join(period_work_dir(work_dir, start, end), MAIL_DONE_FILENAME)


def _read_mail_done(path: str) -> dict[str, Any]:
    try:
        with open(path, "r", encoding="utf-8") as handle:
            payload = json.load(handle)
        return payload if isinstance(payload, dict) else {}
    except (OSError, ValueError):
        return {}


def mail_done_record(work_dir: str, start: str, end: str) -> dict[str, Any]:
    return _read_mail_done(mail_done_path(work_dir, start, end))


def mail_done_groups(work_dir: str, start: str, end: str) -> set[int]:
    payload = mail_done_record(work_dir, start, end)
    groups = payload.get("groups")
    out: set[int] = set()
    if isinstance(groups, dict):
        for key in groups:
            try:
                out.add(int(str(key)))
            except (TypeError, ValueError):
                continue
    return out


def is_mail_done(work_dir: str, start: str, end: str) -> bool:
    """两封邮件都已成功发出。"""
    return {1, 2} <= mail_done_groups(work_dir, start, end)


# FZ-84 同构命名兼容
is_ferry_done = is_mail_done


def mark_mail_done(
    work_dir: str,
    start: str,
    end: str,
    group: str | int,
    *,
    subject: str = "",
    attachments: list[str] | tuple[str, ...] | None = None,
) -> str:
    """记录某一组邮件发送成功（只在该组 SMTP 成功后调用）。"""
    folder = period_work_dir(work_dir, start, end)
    os.makedirs(folder, exist_ok=True)
    path = mail_done_path(work_dir, start, end)
    payload = _read_mail_done(path)
    payload["start"] = start
    payload["end"] = end
    groups = payload.get("groups")
    if not isinstance(groups, dict):
        groups = {}
    groups[str(group)] = {
        "subject": subject,
        "attachments": [os.path.basename(str(p)) for p in (attachments or [])],
        "finished_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    payload["groups"] = groups
    staged = path + ".part"
    with open(staged, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
    os.replace(staged, path)
    return path


# ---------------------------------------------------------------------------
# 补数规划
# ---------------------------------------------------------------------------
def _expected_windows(
    work_dir: str,
    *,
    today: dt.date,
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """预期应存在的业务窗口（含已齐）。

    无历史：只跑当次，即当前日期所在周的上一自然周（上周一~上周日）。
    有历史：近 10 日内按**周一**调度锚点滚出的「上周一整周」窗口，最多补两个周一；
    周中运行也取上周整周（不是按执行日滚动的 T-7~T-1）；不扫更早、不扫无历史前的空白。
    """
    complete = complete_periods_on_disk(work_dir)
    current = calc_window(today)
    if not complete:
        return [current]

    earliest_run = min(
        implied_run_date(s, e) for s, e in complete
    )
    lookback_start = today - dt.timedelta(days=lookback_days - 1)
    first = max(lookback_start, earliest_run)

    windows: list[tuple[str, str]] = []
    day = first
    while day <= today:
        if day.weekday() == SCHEDULE_WEEKDAY:
            window = calc_window(day)
            if window not in windows:
                windows.append(window)
        day += dt.timedelta(days=1)
    return windows


def plan_auto_backfill_periods(
    work_dir: str,
    *,
    today: dt.date | None = None,
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """自动（未手工指定日期）：仍缺**原始表**的窗口。已齐返回 []。"""
    today = today or dt.date.today()
    complete = complete_periods_on_disk(work_dir)
    expected = _expected_windows(work_dir, today=today, lookback_days=lookback_days)
    return sorted({w for w in expected if w not in complete})


def plan_intranet_periods(
    work_dir: str,
    *,
    today: dt.date | None = None,
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """内网（取数+发信）：缺表，或表齐但两封邮件未都成功的窗口。"""
    today = today or dt.date.today()
    complete = complete_periods_on_disk(work_dir)
    expected = _expected_windows(work_dir, today=today, lookback_days=lookback_days)
    need: set[tuple[str, str]] = set()
    for start, end in expected:
        if (start, end) not in complete:
            need.add((start, end))
        elif not is_mail_done(work_dir, start, end):
            need.add((start, end))
    # 最新完整区间若邮件未成功（例如手工/非周一窗口），后续自动运行也要补发
    latest = latest_complete_period(work_dir)
    if latest is not None and not is_mail_done(work_dir, *latest):
        need.add(latest)
    return sorted(need)


def plan_mail_periods(
    work_dir: str,
    *,
    today: dt.date | None = None,
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """仅发信：近窗内原始表齐但邮件未全部成功的窗口。"""
    today = today or dt.date.today()
    complete = complete_periods_on_disk(work_dir)
    expected = _expected_windows(work_dir, today=today, lookback_days=lookback_days)
    need = {w for w in expected if w in complete and not is_mail_done(work_dir, *w)}
    # 同上：最新完整区间的邮件缺口也要补发
    latest = latest_complete_period(work_dir)
    if latest is not None and not is_mail_done(work_dir, *latest):
        need.add(latest)
    return sorted(need)


# ---------------------------------------------------------------------------
# 读盘 pipeline（仅发信 / outcome 字段用）
# ---------------------------------------------------------------------------
def load_pipeline_from_disk(
    work_dir: str,
    *,
    date_range: tuple[str, str] | None = None,
) -> dict[str, Any]:
    """读取某业务区间（未指定取最新完整区间）的原始表清单。

    不抛异常：返回 ``ok=False`` + ``missing`` 供调用方判失败；未找到任何完整区间时
    仍抛 ``FileNotFoundError``（与 FZ-84 读盘口径一致）。
    """
    if date_range:
        start, end = str(date_range[0])[:10], str(date_range[1])[:10]
    else:
        latest = latest_complete_period(work_dir)
        if latest is None:
            raise FileNotFoundError(
                "未找到 12 张原始表齐全的区间目录 {start}_{end}/（请先 run_report）"
            )
        start, end = latest
    results: dict[str, dict[str, Any]] = {}
    missing: list[str] = []
    for spec in REPORTS:
        path = existing_report_path(work_dir, start, end, spec)
        if path:
            results[spec.key] = {
                "module": spec.key,
                "title": spec.title,
                "filename": os.path.basename(path),
                "path": path,
            }
        else:
            missing.append(spec.key)
    return {
        "ok": not missing,
        "start": start,
        "end": end,
        "results": results,
        "missing": missing,
        "errors": {},
        "work_dir": work_dir,
        "period_dir": period_work_dir(work_dir, start, end),
    }


def mail_attachment_paths(
    pipeline: dict[str, Any], group: str | int
) -> list[str]:
    """从读盘 pipeline 里按邮件组顺序取附件路径；不齐返回 []。"""
    from sudi_rpa.scenarios.fz_97._reports import MAIL_GROUPS_BY_KEY

    g = MAIL_GROUPS_BY_KEY[str(group)]
    results = pipeline.get("results") or {}
    paths: list[str] = []
    for key in g.report_keys:
        item = results.get(key)
        if not item:
            return []
        path = str(item.get("path") or "")
        if not path or not os.path.isfile(path):
            return []
        paths.append(path)
    return paths
