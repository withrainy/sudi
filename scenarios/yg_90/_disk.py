# -*- coding: utf-8 -*-
"""YG-90 落盘与数据日规划：按数据日保存三张原始表 / 加工表 / 通报文字。"""
from __future__ import annotations

import datetime as dt
import os
import re
from typing import TYPE_CHECKING

from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.scenarios.yg_90._const import (
    BACKFILL_LOOKBACK_DAYS,
    ENTRY_NAMES,
    ENTRY_OFFSET_DAYS,
    LEGACY_REPORT_TITLES,
    NOTICE_FILE_NAME,
    PROCESSED_EXT,
    RAW_EXT,
    REPORT_TITLE,
    TABLE_NAME_TEMPLATE,
    TABLE_SUFFIXES,
    WEEKDAY_CN,
    WEEKDAY_TUESDAY,
    normalize_entry,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.yg_90._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def data_date_for_run(run_day: dt.date, *, entry: str) -> str:
    """运行日 → 数据日（t1 = 运行日 - 1，t2 = 运行日 - 2）。"""
    canonical = normalize_entry(entry)
    if not canonical:
        raise ValueError("未知入口：%r" % (entry,))
    return (run_day - dt.timedelta(days=ENTRY_OFFSET_DAYS[canonical])).strftime(
        "%Y-%m-%d"
    )


def latest_tuesday_on_or_before(day: dt.date) -> dt.date:
    """含当天：若 day 为周二则返回 day，否则回退到最近周二。"""
    delta = (day.weekday() - WEEKDAY_TUESDAY) % 7
    return day - dt.timedelta(days=delta)


def is_target_data_date(data_date: str, entry: str) -> bool:
    """该数据日是否对应周二调度：data_date + 偏移 必须是周二。"""
    canonical = normalize_entry(entry)
    if not canonical:
        return False
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    run_day = day + dt.timedelta(days=ENTRY_OFFSET_DAYS[canonical])
    return run_day.weekday() == WEEKDAY_TUESDAY


def require_target_data_date(data_date: str, entry: str) -> str:
    """手工「数据日期」必须是对应周二调度的目标日（t1 周一 / t2 周日）。"""
    canonical = normalize_entry(entry)
    if not canonical:
        raise ValueError("YG-90 未知入口：%r" % (entry,))
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    if not is_target_data_date(day.isoformat(), canonical):
        expected = (WEEKDAY_TUESDAY - ENTRY_OFFSET_DAYS[canonical]) % 7
        raise ValueError(
            "YG-90 %s「数据日期」必须填周%s（周二运行的前%d日），收到 %s（周%s）"
            % (
                "T-1" if canonical == "t1" else "T-2",
                WEEKDAY_CN[expected],
                ENTRY_OFFSET_DAYS[canonical],
                day.isoformat(),
                WEEKDAY_CN[day.weekday()],
            )
        )
    return day.strftime("%Y-%m-%d")


def target_data_date(run_day: dt.date | None, *, entry: str) -> str:
    """按周二调度取运行日及以前最近一次应跑的数据日。"""
    canonical = normalize_entry(entry)
    if not canonical:
        raise ValueError("未知入口：%r" % (entry,))
    run_tuesday = latest_tuesday_on_or_before(run_day or dt.date.today())
    return (
        run_tuesday - dt.timedelta(days=ENTRY_OFFSET_DAYS[canonical])
    ).strftime("%Y-%m-%d")


def previous_date(data_date: str) -> str:
    """数据日的前一天（环比基准日）。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    return (day - dt.timedelta(days=1)).strftime("%Y-%m-%d")


def yyyymmdd(data_date: str) -> str:
    """'2026-12-13' → '20261213'（文件名用）。"""
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text).strftime("%Y%m%d")
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def scene_day_dir(work_dir: str, entry: str, data_date: str) -> str:
    """``{work_dir}/{entry}/{数据日}/``；t1/t2 分目录隔离幂等标记。"""
    canonical = normalize_entry(entry) or (entry or "").strip().lower()
    return os.path.join(work_dir, canonical, (data_date or "").strip()[:10])


def table_file_name(
    entry: str,
    data_date: str,
    suffix: str,
    *,
    ext: str = RAW_EXT,
    title: str = REPORT_TITLE,
) -> str:
    """``分环节逾限率投递（t-2）20261213_按省份.xls``（需求表名）。"""
    canonical = normalize_entry(entry)
    if not canonical:
        raise ValueError("未知入口：%r" % (entry,))
    label = "t-%s" % canonical[1:]
    return TABLE_NAME_TEMPLATE % (
        title,
        label,
        yyyymmdd(data_date),
        suffix,
        ext,
    )


def table_path(
    folder: str,
    entry: str,
    data_date: str,
    suffix: str,
    *,
    ext: str = RAW_EXT,
    title: str = REPORT_TITLE,
) -> str:
    """某数据日目录下的原始表或加工表路径。"""
    return os.path.join(folder, table_file_name(entry, data_date, suffix, ext=ext, title=title))


def processed_table_path(
    folder: str, entry: str, data_date: str, suffix: str
) -> str:
    """加工后的带「超24小时特快逾限率」列的 xlsx 路径。"""
    return table_path(folder, entry, data_date, suffix, ext=PROCESSED_EXT)


def notice_path(folder: str) -> str:
    """某数据日目录下的通报文字路径。"""
    return os.path.join(folder, NOTICE_FILE_NAME)


def query_window(data_date: str) -> tuple[str, str]:
    """T-1 / T-2 查询的起始日期与结束日期均为数据日当天。"""
    text = (data_date or "").strip()[:10]
    day = dt.date.fromisoformat(text)
    normalized = day.strftime("%Y-%m-%d")
    return normalized, normalized


def is_ready(work_dir: str, entry: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
    flag = os.path.join(scene_day_dir(work_dir, entry, data_date), "ready.flag")
    return os.path.isfile(flag)


def tables_complete(folder: str, entry: str, data_date: str) -> bool:
    """三张原始表都已落盘且内容有效（登录页 HTML 不算有效）。"""
    return all(
        is_valid_download_file(table_path(folder, entry, data_date, suffix))
        for suffix in TABLE_SUFFIXES
    )


def processed_tables_complete(folder: str, entry: str, data_date: str) -> bool:
    """三张加工后的 xlsx 都已落盘且有效。"""
    return all(
        is_valid_download_file(processed_table_path(folder, entry, data_date, suffix))
        for suffix in TABLE_SUFFIXES
    )


def list_ready_dates(work_dir: str, entry: str) -> set[str]:
    """``work_dir/{entry}`` 下已有 ``ready.flag`` 的数据日。"""
    root = os.path.join((work_dir or "").strip(), normalize_entry(entry) or entry)
    if not os.path.isdir(root):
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
            text = require_target_data_date(day, config.entry)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out

    latest_text = target_data_date(today or dt.date.today(), entry=config.entry)
    latest = dt.date.fromisoformat(latest_text)
    ready = list_ready_dates(config.work_dir, config.entry)

    if not ready:
        return [latest_text]

    earliest = min(dt.date.fromisoformat(d) for d in ready)
    lookback_start = latest - dt.timedelta(days=BACKFILL_LOOKBACK_DAYS - 1)
    first = max(lookback_start, earliest)

    out: list[str] = []
    day = first
    while day <= latest:
        text = day.strftime("%Y-%m-%d")
        if is_target_data_date(text, config.entry) and text not in ready:
            out.append(text)
        day += dt.timedelta(days=1)
    return out


def baseline_folder(work_dir: str, entry: str, data_date: str) -> str:
    """环比基准省表的缓存目录（当前数据日目录下的 _baseline）。"""
    return os.path.join(scene_day_dir(work_dir, entry, data_date), "_baseline")


def baseline_province_path(work_dir: str, entry: str, data_date: str) -> str:
    """当前数据日缓存的「前一日按省份表」路径。"""
    prev = previous_date(data_date)
    return table_path(
        baseline_folder(work_dir, entry, data_date),
        entry,
        prev,
        "省份",
    )


def find_previous_province_table(
    work_dir: str, entry: str, data_date: str
) -> str | None:
    """查找前一日按省份表（优先已加工 xlsx，其次原始 xls）。

    同时兼容两个入口目录、日期直放目录以及当前目录的 _baseline 缓存，便于
    T-2 先跑完后 T-1 直接读前一日全国值做环比。
    """
    prev = previous_date(data_date)
    stamp = yyyymmdd(prev)
    directories = [
        baseline_folder(work_dir, entry, data_date),
        scene_day_dir(work_dir, entry, prev),
    ]
    for other in ENTRY_NAMES:
        path = scene_day_dir(work_dir, other, prev)
        if path not in directories:
            directories.append(path)
    legacy = os.path.join((work_dir or "").strip(), prev)
    if legacy not in directories:
        directories.append(legacy)

    candidates: list[str] = []
    for folder in directories:
        if not os.path.isdir(folder):
            continue
        for name in os.listdir(folder):
            lower = name.lower()
            if not lower.endswith((".xlsx", ".xls")):
                continue
            if "按省份" not in name or stamp not in name:
                continue
            # 只接受需求命名或样例命名，避免误用其它文件。
            if not any(
                name.startswith(title)
                for title in (REPORT_TITLE,) + tuple(LEGACY_REPORT_TITLES)
            ):
                continue
            path = os.path.join(folder, name)
            if is_valid_download_file(path):
                candidates.append(path)
    if not candidates:
        return None
    candidates.sort(
        key=lambda path: (
            0 if path.lower().endswith(PROCESSED_EXT) else 1,
            path,
        )
    )
    return candidates[0]
