# -*- coding: utf-8 -*-
"""84-FZ 本地落盘：区间完整判定、补数规划、读盘 pipeline。"""
from __future__ import annotations

import datetime as dt
import json
import os
from typing import Any

from sudi_rpa.scenarios.fz_84._workorder import (
    calc_window,
    implied_run_date,
    period_work_dir,
)
from sudi_rpa.scenarios.fz_84._const import (
    BACKFILL_LOOKBACK_DAYS,
    FERRY_DONE_FILENAME,
    PERIOD_DIR_RE,
    REPORT_KIND_RE,
    REPORT_XLSX_RE,
)


def report_mod_for_file(fn: str, *, start: str = "", end: str = "") -> str | None:
    """文件名 → 模块 A/B；带日期的文件须与期望区间一致。"""
    m_dated = REPORT_XLSX_RE.match(fn)
    if m_dated:
        if start and end and (
            m_dated.group("start") != start or m_dated.group("end") != end
        ):
            return None
        return "A" if m_dated.group("kind") == "退换货" else "B"
    m = REPORT_KIND_RE.search(fn)
    if not m:
        return None
    return "A" if m.group("kind") == "退换货" else "B"


def mods_in_dir(folder: str, *, start: str = "", end: str = "") -> set[str]:
    mods: set[str] = set()
    if not os.path.isdir(folder):
        return mods
    for fn in os.listdir(folder):
        mod = report_mod_for_file(fn, start=start, end=end)
        if mod:
            mods.add(mod)
    return mods


def period_complete(period_root: str, start: str, end: str) -> bool:
    return {"A", "B"} <= mods_in_dir(period_root, start=start, end=end)


def ferry_done_path(work_dir: str, start: str, end: str) -> str:
    return os.path.join(period_work_dir(work_dir, start, end), FERRY_DONE_FILENAME)


def is_ferry_done(work_dir: str, start: str, end: str) -> bool:
    return os.path.isfile(ferry_done_path(work_dir, start, end))


def mark_ferry_done(
    work_dir: str,
    start: str,
    end: str,
    *,
    subjects: list[str] | None = None,
) -> str:
    """摆渡成功后写入区间目录标记，供同日后续调度跳过。"""
    root = period_work_dir(work_dir, start, end)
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


def is_report_complete(work_dir: str, start: str, end: str) -> bool:
    """区间制表是否齐（区间目录或旧平铺）。"""
    root = period_work_dir(work_dir, start, end)
    if period_complete(root, start, end):
        return True
    return (start, end) in legacy_complete_periods(work_dir)


def legacy_complete_periods(work_dir: str) -> set[tuple[str, str]]:
    """旧平铺 work_dir/通报结果：同一 (start,end) 下 A+B 成对。"""
    complete: set[tuple[str, str]] = set()
    legacy = os.path.join(work_dir, "通报结果")
    if not os.path.isdir(legacy):
        return complete
    mods_for: dict[tuple[str, str], set[str]] = {}
    for fn in os.listdir(legacy):
        m = REPORT_XLSX_RE.match(fn)
        if not m:
            continue
        key = (m.group("start"), m.group("end"))
        mods_for.setdefault(key, set()).add(
            "A" if m.group("kind") == "退换货" else "B"
        )
    for key, mods in mods_for.items():
        if {"A", "B"} <= mods:
            complete.add(key)
    return complete


def complete_periods_on_disk(work_dir: str) -> set[tuple[str, str]]:
    """已完整业务区间；以 `{start}_{end}` 目录名为准（兼容旧平铺）。"""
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
        if period_complete(path, key[0], key[1]):
            complete.add(key)
    complete |= legacy_complete_periods(work_dir)
    return complete


def _expected_windows(
    work_dir: str,
    *,
    today: dt.date,
    lookback_days: int,
) -> list[tuple[str, str]]:
    """回溯窗内应存在的业务区间（按运行日滚 calc_window）。"""
    lookback_start = today - dt.timedelta(days=lookback_days)
    complete = complete_periods_on_disk(work_dir)
    current = calc_window(today)
    if not complete:
        return [current]
    earliest_run = min(implied_run_date(s, e) for s, e in complete)
    first_anchor = max(lookback_start, earliest_run)
    expected: list[tuple[str, str]] = []
    seen: set[tuple[str, str]] = set()
    anchor = first_anchor
    while anchor <= today:
        window = calc_window(anchor)
        if window not in seen:
            seen.add(window)
            expected.append(window)
        anchor += dt.timedelta(days=1)
    if current not in seen:
        expected.append(current)
    return expected


def plan_auto_backfill_periods(
    work_dir: str,
    *,
    today: dt.date | None = None,
    lookback_days: int = BACKFILL_LOOKBACK_DAYS,
) -> list[tuple[str, str]]:
    """未手工指定日期：规划仍缺**制表**的业务区间（同日多次调度：已齐则空）。"""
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
    """内网（制表+摆渡）：缺表或表齐但未摆渡成功的区间。

    同日 8/9/10 点调度：8 点制表+摆渡都成功后，9/10 点得到空列表。
    若 8 点仅制表成功、摆渡失败，后续只重试摆渡（由调用方按盘状态分支）。
    """
    today = today or dt.date.today()
    complete = complete_periods_on_disk(work_dir)
    expected = _expected_windows(work_dir, today=today, lookback_days=lookback_days)
    need: set[tuple[str, str]] = set()
    for start, end in expected:
        if (start, end) not in complete:
            need.add((start, end))
            continue
        if not is_ferry_done(work_dir, start, end):
            need.add((start, end))
    return sorted(need)


def _mod_result_from_xlsx(
    xlsx_path: str, *, start: str, end: str, mod: str
) -> dict[str, Any]:
    txt_path = os.path.splitext(xlsx_path)[0] + "-通报文字.txt"
    report_text = ""
    if os.path.isfile(txt_path):
        with open(txt_path, "r", encoding="utf-8") as handle:
            report_text = handle.read()
    return {
        "module": mod,
        "start": start,
        "end": end,
        "xlsx_path": xlsx_path,
        "text_path": txt_path if os.path.isfile(txt_path) else "",
        "report_text": report_text,
    }


def load_period_reports(period_root: str, start: str, end: str) -> dict[str, dict]:
    results: dict[str, dict] = {}
    if not os.path.isdir(period_root):
        return results
    for fn in os.listdir(period_root):
        mod = report_mod_for_file(fn, start=start, end=end)
        if not mod:
            continue
        results[mod] = _mod_result_from_xlsx(
            os.path.join(period_root, fn), start=start, end=end, mod=mod
        )
    return results


def legacy_load_period(work_dir: str, start: str, end: str) -> dict[str, dict]:
    out_dir = os.path.join(work_dir, "通报结果")
    results: dict[str, dict] = {}
    if not os.path.isdir(out_dir):
        return results
    for fn in os.listdir(out_dir):
        m = REPORT_XLSX_RE.match(fn)
        if not m or m.group("start") != start or m.group("end") != end:
            continue
        mod = "A" if m.group("kind") == "退换货" else "B"
        results[mod] = _mod_result_from_xlsx(
            os.path.join(out_dir, fn), start=start, end=end, mod=mod
        )
    return results


def pipeline_from_period(
    work_dir: str,
    start: str,
    end: str,
    results: dict[str, dict],
    period_dir: str,
) -> dict[str, Any]:
    if {"A", "B"} - set(results.keys()):
        raise FileNotFoundError(
            "区间 %s~%s 通报不完整（需 A+B），已有=%s" % (start, end, sorted(results))
        )
    return {
        "ok": True,
        "start": start,
        "end": end,
        "results": results,
        "errors": {},
        "work_dir": work_dir,
        "period_dir": period_dir,
    }


def load_pipeline_from_disk(
    work_dir: str,
    *,
    date_range: tuple[str, str] | None = None,
) -> dict[str, Any]:
    """指定 date_range 读该区间；否则取业务上最新完整区间（按 end/start，非 mtime）。"""
    if date_range:
        start, end = date_range[0][:10], date_range[1][:10]
        period_root = period_work_dir(work_dir, start, end)
        results = load_period_reports(period_root, start, end)
        if {"A", "B"} <= set(results.keys()):
            return pipeline_from_period(work_dir, start, end, results, period_root)
        results = legacy_load_period(work_dir, start, end)
        return pipeline_from_period(work_dir, start, end, results, "")

    # candidates: (end, start, period_root_or_empty)
    candidates: list[tuple[str, str, str]] = []
    if os.path.isdir(work_dir):
        for name in os.listdir(work_dir):
            path = os.path.join(work_dir, name)
            m = PERIOD_DIR_RE.match(name) if os.path.isdir(path) else None
            if not m:
                continue
            start, end = m.group("start"), m.group("end")
            if not period_complete(path, start, end):
                continue
            candidates.append((end, start, path))

    known = {(s, e) for e, s, _p in candidates}
    for start, end in legacy_complete_periods(work_dir):
        if (start, end) in known:
            continue
        candidates.append((end, start, ""))

    if not candidates:
        raise FileNotFoundError(
            "未找到完整业务区间目录 {start}_{end}/ 或旧平铺成对通报（请先 run_report）"
        )

    end, start, period_root = max(candidates, key=lambda r: (r[0], r[1]))
    if period_root:
        results = load_period_reports(period_root, start, end)
        return pipeline_from_period(work_dir, start, end, results, period_root)
    results = legacy_load_period(work_dir, start, end)
    return pipeline_from_period(work_dir, start, end, results, "")
