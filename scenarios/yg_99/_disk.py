# -*- coding: utf-8 -*-
"""YG-99 落盘、日期窗口规划、文件命名、原始表校验与清理。

数据日 D（yyyy-MM-dd）是统计日 t-1（运行日 - 1 天），也是文件名里的 yyyyMMdd：

* 表1（省维度 t-1）、表3（地市维度）、表4（机构维度）查询日期 = D；
* 表2（省维度 t-2）查询日期 = D - 1；
* 结果文件名、四张原始表文件名均带 D。

手工指定「数据日期」= 目标统计日；留空时自动补近 10 日缺口；
盘上完全没有 ready 时只跑最新应跑日，不扫空窗口；手工指定即强制重做。
"""
from __future__ import annotations

import datetime as dt
import os
import re
import shutil
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.yg_99._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    NOTICE_FILE_NAME,
    RESULT_FILE_TEMPLATE,
    TABLE_FILE_TEMPLATES,
    TABLE_KINDS,
    TABLE_QUERY_OFFSET_DAYS,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.yg_99._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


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
            "YG-99 数据日期格式应为 yyyy-MM-dd，收到 %r" % (day_text,)
        ) from exc
    return day.isoformat()


def data_date_value(data_date: str) -> dt.date:
    return dt.date.fromisoformat(normalize_data_date(data_date))


def data_date_for_run(
    run_day: dt.date, *, offset: int = DEFAULT_OFFSET_DAYS
) -> str:
    """运行日 → 数据日（统计日 t-1，默认运行日 - 1）。"""
    return (run_day - dt.timedelta(days=offset)).strftime("%Y-%m-%d")


def yyyymmdd(data_date: str) -> str:
    """'2026-12-23' → '20261223'（文件名用）。"""
    return data_date_value(data_date).strftime("%Y%m%d")


def previous_date(data_date: str) -> str:
    """数据日的前一天（t-2 查询日 / 环比基准日）。"""
    return (data_date_value(data_date) - dt.timedelta(days=1)).isoformat()


def table_query_date(data_date: str, kind: str) -> str:
    """某张原始表的查询日期（表2 为 t-2，其余为 t-1=data_date）。"""
    if kind not in TABLE_QUERY_OFFSET_DAYS:
        raise ValueError("YG-99 未知原始表：%r" % (kind,))
    day = data_date_value(data_date)
    return (
        day - dt.timedelta(days=TABLE_QUERY_OFFSET_DAYS[kind])
    ).isoformat()


# ---------------------------------------------------------------------------
# 落盘路径
# ---------------------------------------------------------------------------

def table_file_name(data_date: str, kind: str) -> str:
    template = TABLE_FILE_TEMPLATES.get(kind)
    if template is None:
        raise ValueError("YG-99 未知原始表：%r" % (kind,))
    return template.format(D=yyyymmdd(data_date))


def table_path(folder: str, data_date: str, kind: str) -> str:
    """某数据日目录下的原始表路径。"""
    return os.path.join(folder, table_file_name(data_date, kind))


def result_file_name(data_date: str) -> str:
    """结果文件：违规投交包裹柜自提点邮件统计_yyyyMMdd.xlsx。"""
    return RESULT_FILE_TEMPLATE.format(D=yyyymmdd(data_date))


def result_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(data_date))


def notice_path(folder: str) -> str:
    """某数据日目录下的通报文字（邮件正文）路径。"""
    return os.path.join(folder, NOTICE_FILE_NAME)


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, normalize_data_date(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    """数据日全流程完成（ready.flag）。"""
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

def plan_data_dates(
    config: "IntranetConfig", *, today: dt.date | None = None
) -> list[str]:
    """手工指定数据日期（强制重做）则排序去重；留空按近窗补缺。

    - 盘上完全没有 ready：只跑当前应跑数据日（运行日 - 1）一次，不扫满近窗；
    - 已有历史 ready：从 ``max(近窗起点, 最早就绪日)`` 扫到当前应跑日，只补缺口；
    - 已齐返回空列表。
    """
    manual = [
        str(d).strip()[:10]
        for d in (config.data_dates or ())
        if str(d).strip()
    ]
    if manual:
        out: set[str] = set()
        for day in manual:
            if len(day) < 10:
                continue
            out.add(normalize_data_date(day))
        return sorted(out)

    latest = (today or dt.date.today()) - dt.timedelta(
        days=DEFAULT_OFFSET_DAYS
    )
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
        if text not in ready:
            out.append(text)
        day += dt.timedelta(days=1)
    return out


# ---------------------------------------------------------------------------
# 原始表完整性 / 清理
# ---------------------------------------------------------------------------

def missing_tables(folder: str, data_date: str) -> list[str]:
    """返回缺失或内容无效的原始表键（会影响断点续跑判断）。"""
    from sudi_rpa.scenarios.yg_99._report import validate_raw_table

    missing: list[str] = []
    for kind in TABLE_KINDS:
        reasons = validate_raw_table(
            table_path(folder, data_date, kind), kind, data_date
        )
        if reasons:
            missing.append(kind)
    return missing


def tables_complete(folder: str, data_date: str) -> bool:
    return not missing_tables(folder, data_date)


def remove_file_quietly(path: str) -> None:
    try:
        if path and os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def remove_raw_table(folder: str, kind: str, data_date: str) -> None:
    """删除一张原始表及临时/失败文件（重试或强制重做前清理）。"""
    if not folder:
        return
    dest = table_path(folder, data_date, kind)
    for candidate in (
        dest,
        dest + ".part",
        dest + ".tmp",
        dest + ".invalid.xlsx",
        dest + ".invalid.xls",
    ):
        remove_file_quietly(candidate)


def clear_scene_outputs(folder: str, data_date: str) -> None:
    """手工指定数据日期重做：清原始表、结果文件、通报文字、幂等标记与发信记录。"""
    if not folder or not os.path.isdir(folder):
        return
    for kind in TABLE_KINDS:
        remove_raw_table(folder, kind, data_date)
    result = result_path(folder, data_date)
    for candidate in (
        result,
        result + ".part",
        result + ".tmp",
        result + ".invalid.xlsx",
        notice_path(folder),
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
