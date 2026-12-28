# -*- coding: utf-8 -*-
"""GJ-13 周期规划与落盘路径。

业务周 = 周六～周五；落盘键 / 手工「数据日期」= 该周**周六**。
周报以上一周的周报为底稿逐期累积，中间不能断：留空时从最近一期的下一周
依次补到当前应跑周，因此这里不套用日更场景的 10 日近窗。
"""
from __future__ import annotations

import datetime as dt
import glob
import os
import re
import shutil
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gj_13._const import (
    N21_DEMAND,
    N21_FILE_KEYWORD,
    N21_SCENE_DIR,
    SEED_WEEK_START,
    TEMPLATE_NAME,
    WEEKDAY_SATURDAY,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gj_13._config import IntranetConfig

_DAY_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_WEEKDAY_CN = "一二三四五六日"
_WEEK = dt.timedelta(days=7)


def week_bounds(week_start: str) -> tuple[dt.date, dt.date]:
    """校验周六并返回（周六, 周五）。"""
    day = dt.date.fromisoformat((week_start or "").strip()[:10])
    if day.weekday() != WEEKDAY_SATURDAY:
        raise ValueError(
            "GJ-13 周报「数据日期」必须填目标周的周六（周起始），收到 %s（周%s）"
            % (day.isoformat(), _WEEKDAY_CN[day.weekday()])
        )
    return day, day + dt.timedelta(days=6)


def target_week_start(run_day: dt.date | None = None) -> str:
    """当前应跑周：上一个自然周的周五及其前 6 天（旧应用 -2w6 ～ -1w5）。"""
    day = run_day or dt.date.today()
    monday = day - dt.timedelta(days=day.weekday())
    return (monday - dt.timedelta(days=9)).isoformat()


def week_dir(work_dir: str, week_start: str) -> str:
    return os.path.join(work_dir, week_start)


def is_ready(work_dir: str, week_start: str) -> bool:
    return os.path.isfile(os.path.join(week_dir(work_dir, week_start), "ready.flag"))


def list_ready_weeks(work_dir: str) -> set[str]:
    if not work_dir or not os.path.isdir(work_dir):
        return set()
    return {n for n in os.listdir(work_dir)
            if _DAY_DIR_RE.match(n) and is_ready(work_dir, n)}


def plan_weeks(config: "IntranetConfig", run_day: dt.date | None = None) -> list[str]:
    if config.data_dates:
        return sorted({week_bounds(d)[0].isoformat() for d in config.data_dates})
    target = target_week_start(run_day)
    done = [w for w in list_ready_weeks(config.work_dir) | {SEED_WEEK_START} if w <= target]
    if not done:
        return []
    cursor = dt.date.fromisoformat(max(done)) + _WEEK
    out: list[str] = []
    while cursor.isoformat() <= target:
        out.append(cursor.isoformat())
        cursor += _WEEK
    return out


def period_text(week_start: str) -> str:
    start, end = week_bounds(week_start)
    return "%s-%s" % (start.strftime("%m%d"), end.strftime("%m%d"))


def detail_path(folder: str, week_start: str) -> str:
    return os.path.join(folder, "出口全程时限邮件明细%s.csv" % period_text(week_start))


def detail_zip_path(folder: str, week_start: str) -> str:
    return os.path.join(folder, "出口全程时限邮件明细%s.zip" % period_text(week_start))


def report_path(folder: str, week_start: str) -> str:
    """文件名日期 = 该周结束后的周一，与旧应用周一运行时的命名一致。"""
    monday = week_bounds(week_start)[1] + dt.timedelta(days=3)
    return os.path.join(folder, "重点线路国际邮件指标周报%s.xlsx" % monday.isoformat())


def template_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", TEMPLATE_NAME)


def resolve_base_report(work_dir: str, week_start: str) -> str:
    """上一周周报：先找盘上结果，正好是底稿的下一周时用随包底稿。"""
    previous = (week_bounds(week_start)[0] - _WEEK).isoformat()
    path = report_path(week_dir(work_dir, previous), previous)
    if os.path.isfile(path):
        return path
    if previous == SEED_WEEK_START and os.path.isfile(template_path()):
        return template_path()
    raise FileNotFoundError(
        "缺少上一周（%s）的周报，无法累积；请先跑出或放入：%s" % (period_text(previous), path))


def resolve_n21_report(work_dir: str, n21_root: str, week_start: str) -> str:
    """场景十本周周报：同一基础文件夹下的 GJ-12 结果优先，其次旧应用目录。

    旧应用目录：{root}/{场景目录}/{yyyy-MM}/{周五}/*周报*.xlsx。
    """
    end = week_bounds(week_start)[1]
    folder = os.path.join(os.path.dirname(work_dir), N21_DEMAND, week_start)
    legacy = os.path.join(n21_root, N21_SCENE_DIR, end.strftime("%Y-%m"), end.isoformat())
    # GJ-12 的 processed.flag 在周报写完后才有，没有则可能是重做中的旧文件
    folders = [legacy]
    if os.path.isfile(os.path.join(folder, "processed.flag")):
        folders.insert(0, folder)
    for path in folders:
        found = [p for p in glob.glob(os.path.join(glob.escape(path), "*%s*.xlsx" % N21_FILE_KEYWORD))
                 if not os.path.basename(p).startswith("~$")]
        if found:
            return max(found, key=os.path.getmtime)
    raise FileNotFoundError(
        "未找到场景十本周周报，请先跑 GJ-12：%s 或 %s 下的 *%s*.xlsx"
        % (folder, legacy, N21_FILE_KEYWORD))


def clear_week_outputs(work_dir: str, week_start: str) -> None:
    """手工指定日期 = 强制重做：清掉该周的标记和源文件，成表留待覆盖。"""
    folder = week_dir(work_dir, week_start)
    for path in (
        os.path.join(folder, "downloaded.flag"),
        os.path.join(folder, "processed.flag"),
        os.path.join(folder, "ready.flag"),
        detail_path(folder, week_start),
        detail_zip_path(folder, week_start),
    ):
        if os.path.isfile(path):
            os.remove(path)
    shutil.rmtree(os.path.join(folder, ".mail_sent"), ignore_errors=True)
