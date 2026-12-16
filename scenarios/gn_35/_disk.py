# -*- coding: utf-8 -*-
"""GN-35 落盘、查询窗口与数据日规划。

数据日 = 昨日（运行日 − 1）；结果文件名的 yyyyMMdd 为数据日次日（当天日期）。
六张原始表按需求 3.1.2 数据表 1~6 命名；表7 合并表1/3/5。
"""
from __future__ import annotations

import datetime as dt
import os
import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.scenarios.gn_35._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    MERGED_FILE_NAME,
    MERGED_TABLE_KEYS,
    RAW_FILE_PREFIX,
    RAW_FILE_SUFFIX,
    RESULT_FILE_TEMPLATE,
    TABLE_DAILY_CUR,
    TABLE_DAILY_PREV,
    TABLE_MONTH_CUR,
    TABLE_MONTH_PREV,
    TABLE_YEAR_CUR,
    TABLE_YEAR_PREV,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_35._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


@dataclass(frozen=True)
class ReportQuery:
    """一张原始表的查询窗口与落盘文件名。"""

    key: str
    start_date: str
    end_date: str
    file_name: str


def data_date_for_run(
    run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS
) -> str:
    """运行日 → 数据日（昨日，yyyy-MM-dd）。"""
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def _to_date(data_date: str) -> dt.date:
    text = (data_date or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError("数据日格式应为 yyyy-MM-dd，收到 %r" % data_date) from exc


def yyyymmdd(data_date: str) -> str:
    """'2026-12-15' → '20261215'（文件名用）。"""
    return _to_date(data_date).strftime("%Y%m%d")


def yyyymm(data_date: str) -> str:
    """'2026-12-15' → '202612'（年累计文件名用）。"""
    return _to_date(data_date).strftime("%Y%m")


def previous_year_date(day: dt.date) -> dt.date:
    """去年同日；2 月 29 日回退到去年 2 月 28 日。"""
    try:
        return day.replace(year=day.year - 1)
    except ValueError:
        return day.replace(year=day.year - 1, day=28)


def _raw_name(span: str, start: dt.date, end: dt.date) -> str:
    if span == "day":
        middle = start.strftime("%Y%m%d")
    elif span == "month":
        middle = "%s~%s" % (start.strftime("%Y%m%d"), end.strftime("%Y%m%d"))
    elif span == "year":
        middle = "%s~%s" % (start.strftime("%Y%m"), end.strftime("%Y%m"))
    else:
        raise ValueError("GN-35 未知查询跨度：%r" % (span,))
    return "%s%s%s" % (RAW_FILE_PREFIX, middle, RAW_FILE_SUFFIX)


def report_queries(data_date: str) -> tuple[ReportQuery, ...]:
    """按数据日生成六张原始表的查询窗口（1 月无「1 月~上月」年累计，自动省略）。"""
    day = _to_date(data_date)
    prev_day = previous_year_date(day)

    month_start = day.replace(day=1)
    prev_month_start = prev_day.replace(day=1)

    queries: list[ReportQuery] = [
        ReportQuery(
            TABLE_DAILY_CUR,
            day.strftime("%Y-%m-%d"),
            day.strftime("%Y-%m-%d"),
            _raw_name("day", day, day),
        ),
        ReportQuery(
            TABLE_DAILY_PREV,
            prev_day.strftime("%Y-%m-%d"),
            prev_day.strftime("%Y-%m-%d"),
            _raw_name("day", prev_day, prev_day),
        ),
        ReportQuery(
            TABLE_MONTH_CUR,
            month_start.strftime("%Y-%m-%d"),
            day.strftime("%Y-%m-%d"),
            _raw_name("month", month_start, day),
        ),
        ReportQuery(
            TABLE_MONTH_PREV,
            prev_month_start.strftime("%Y-%m-%d"),
            prev_day.strftime("%Y-%m-%d"),
            _raw_name("month", prev_month_start, prev_day),
        ),
    ]
    # 当年 1 月~上月：1 月没有上月（同年度），年累计只用表3；同比表6同理。
    if day.month > 1:
        year_start = dt.date(day.year, 1, 1)
        year_end = month_start - dt.timedelta(days=1)
        prev_year_start = dt.date(prev_day.year, 1, 1)
        prev_year_end = prev_month_start - dt.timedelta(days=1)
        queries.extend(
            [
                ReportQuery(
                    TABLE_YEAR_CUR,
                    year_start.strftime("%Y-%m-%d"),
                    year_end.strftime("%Y-%m-%d"),
                    _raw_name("year", year_start, year_end),
                ),
                ReportQuery(
                    TABLE_YEAR_PREV,
                    prev_year_start.strftime("%Y-%m-%d"),
                    prev_year_end.strftime("%Y-%m-%d"),
                    _raw_name("year", prev_year_start, prev_year_end),
                ),
            ]
        )
    return tuple(queries)


def query_map(data_date: str) -> dict[str, ReportQuery]:
    return {query.key: query for query in report_queries(data_date)}


def scene_day_dir(work_dir: str, data_date: str) -> str:
    """``{work_dir}/{数据日}/``（work_dir 已含 GN-35）。"""
    return os.path.join(work_dir, (data_date or "").strip()[:10])


def query_path(folder: str, query: ReportQuery) -> str:
    return os.path.join(folder, query.file_name)


def table_path(folder: str, data_date: str, key: str) -> str:
    """某数据日目录下指定原始表路径；1 月缺年表时抛 ValueError。"""
    query = query_map(data_date).get(key)
    if query is None:
        raise ValueError("GN-35 数据日 %s 无原始表 %s" % (data_date, key))
    return query_path(folder, query)


def merged_path(folder: str) -> str:
    """表7：表1/3/5 合并文件。"""
    return os.path.join(folder, MERGED_FILE_NAME)


def run_date_for_data_date(data_date: str) -> str:
    """数据日次日 = 运行日（结果文件名里的「当天日期」）。"""
    return (_to_date(data_date) + dt.timedelta(days=1)).strftime("%Y-%m-%d")


def result_file_name(data_date: str) -> str:
    """结果文件：机构量收分析表{运行日yyyyMMdd}.xlsx。"""
    return RESULT_FILE_TEMPLATE.format(D=yyyymmdd(run_date_for_data_date(data_date)))


def result_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
    return os.path.isfile(
        os.path.join(scene_day_dir(work_dir, data_date), "ready.flag")
    )


def tables_complete(folder: str, data_date: str) -> bool:
    """数据日所需原始表都已落盘且内容有效（登录页 HTML 不算有效）。"""
    return all(
        is_valid_download_file(query_path(folder, query))
        for query in report_queries(data_date)
    )


def merged_tables_present(folder: str, data_date: str) -> bool:
    """表7 合并所需的表1/3/5 原始表都已落盘且有效。"""
    queries = query_map(data_date)
    return all(
        key in queries and is_valid_download_file(query_path(folder, queries[key]))
        for key in MERGED_TABLE_KEYS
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

    - 盘上**完全没有** ready：只跑当前应跑日（昨日）一次，不扫满近窗；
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
            _to_date(day)  # 校验日期格式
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
