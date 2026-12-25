# -*- coding: utf-8 -*-
"""SC-21 落盘、报告月规划、22/13 任务清单、文件形态校验与 ZIP 打包。"""
from __future__ import annotations

import calendar
import datetime as dt
import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from typing import TYPE_CHECKING

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.sc_21._const import (
    ARCHIVE_FILE_TEMPLATE,
    C002_STATES,
    C006_VARIANTS,
    REPORTLET_C001,
    REPORTLET_C002,
    REPORTLET_C005,
    REPORTLET_C006,
    REPORTLET_C014,
    WEEKLY_ARCHIVE_FILE_TEMPLATE,
    WEEKLY_MONTHLY_ARCHIVE_FILE_TEMPLATE,
    WEEKLY_REPORTLET_ACT_PROV,
    WEEKLY_REPORTLET_COMPETE,
    WEEKLY_REPORTLET_INCOME_D,
    WEEKLY_REPORTLET_STOCK,
    WEEKLY_REPORTLET_TARGET,
    WEEKLY_REPORTLET_TEAM_SUM,
    WEEKLY_VIEWLET_ACT_NAT_ENCODED,
    WEEKLY_VIEWLET_TEAM_DTL_ENCODED,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.sc_21._config import IntranetConfig

EXCEL_EXTS = (".xlsx", ".xls", ".xlsm")
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_ZIP_MAGICS = (b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")
_BOM = b"\xef\xbb\xbf"
_HTML_TABLE_MARK = b"<table"
_FR_ERROR_MARKS = ("oops", "出错", "largedataexporter", "exception", "错误代码")
_EXT_COMPAT = {
    ".xls": ("xls", "html-xls"),
    ".xlsx": ("xlsx",),
    ".xlsm": ("xlsx",),
}


@dataclass(frozen=True)
class TableSpec:
    """单张待导出任务定义（月报 22/13 张或周报 8 张）。"""

    key: str
    index: int
    kind: str  # 月报: c002/c006/c014/c005/c001/warning；周报: w_*
    name: str
    filename: str
    round_name: str  # "单月" | "区间" | "每周"
    reportlet: str = ""
    viewlet_encoded: str = ""
    op: str = ""
    start_month: str = ""  # YYYY-MM（月报）或 YYYY-MM-dd（周报）
    end_month: str = ""  # YYYY-MM（月报）或 YYYY-MM-dd（周报）
    compare_start: str = ""  # YYYY-MM 或 YYYY-MM-dd
    compare_end: str = ""  # YYYY-MM 或 YYYY-MM-dd
    # 变体参数
    stock_increase: str = ""
    is_statis_time: str = ""
    spec_type_id: str = ""
    lost_cust_type: str = ""


# ================= 日期与月份计算 =================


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
            "SC-21 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "SC-21 月报「数据日期」必须填目标报告月的1号，收到 %s"
            % day.isoformat()
        )
    return day.strftime("%Y-%m-%d")


def shift_month(month_start: dt.date, offset: int) -> dt.date:
    total = month_start.year * 12 + (month_start.month - 1) + offset
    return dt.date(total // 12, total % 12 + 1, 1)


def month_last_day(ym: str) -> str:
    """'2026-11' -> '2026-11-30'。"""
    year_s, month_s = str(ym).strip().split("-")[:2]
    year, month = int(year_s), int(month_s)
    last = calendar.monthrange(year, month)[1]
    return "%04d-%02d-%02d" % (year, month, last)


def prev_month_str(ym: str) -> str:
    """'2026-11' -> '2026-10'；'2026-01' -> '2025-12'。"""
    year_s, month_s = str(ym).strip().split("-")[:2]
    prev = shift_month(dt.date(int(year_s), int(month_s), 1), -1)
    return prev.strftime("%Y-%m")


def report_month_bounds(data_date: str) -> tuple[str, str]:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    last = calendar.monthrange(start.year, start.month)[1]
    end = dt.date(start.year, start.month, last)
    return start.strftime("%Y-%m-%d"), end.strftime("%Y-%m-%d")


def report_month_param(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y-%m")


def report_month_compact(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def report_period_label(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%04d年%d月" % (start.year, start.month)


def resolve_periods(data_date: str) -> dict[str, object]:
    """根据报告月 1 号生成单月轮与区间轮（1 月无区间轮）及去年同期对比期。"""
    end_date = dt.date.fromisoformat(require_report_month_start(data_date))
    start_date = dt.date(end_date.year, 1, 1)
    with_range = start_date != end_date
    cmp_end = shift_month(end_date, -12)
    cmp_start = shift_month(start_date, -12)
    single = end_date.strftime("%Y-%m")
    return {
        "single": single,
        "range": (start_date.strftime("%Y-%m"), single) if with_range else None,
        "compare_single": cmp_end.strftime("%Y-%m"),
        "compare_range": (
            cmp_start.strftime("%Y-%m"),
            cmp_end.strftime("%Y-%m"),
        ),
        "label": end_date.strftime("%Y%m"),
        "with_range": with_range,
        "year": end_date.year,
        "month": end_date.month,
    }


def _compact(ym: str) -> str:
    return str(ym).replace("-", "")


def build_table_specs(data_date: str) -> tuple[TableSpec, ...]:
    """生成该报告月的全部待导出表清单（预警简报排第 1，便于登录后直连同源 API）。

    非 1 月共 22 张（1 预警 + 6 客户收入 + 12 流失客户 + 1 重点关注 + 1 挽回 + 1 流失）；
    1 月无区间轮共 13 张（1 预警 + 3 + 6 + 1 + 1 + 1）。
    """
    periods = resolve_periods(data_date)
    single = str(periods["single"])
    cmp_single = str(periods["compare_single"])
    label = str(periods["label"])

    specs: list[TableSpec] = []

    def add(**kwargs) -> None:
        idx = len(specs) + 1
        specs.append(TableSpec(index=idx, **kwargs))

    # 1. 预警简报（排首位：刚登录 CRM 时就在主域页面，cookie 与 USER_INFO 均就绪）
    add(
        key="warning",
        kind="warning",
        name="预警简报",
        filename="预警简报_%s.xlsx" % label,
        round_name="单月",
        start_month=single,
        end_month=single,
    )

    rounds: list[tuple[str, str, str, str, str]] = [
        ("单月", single, single, cmp_single, cmp_single),
    ]
    if periods["with_range"] and periods["range"]:
        r_start, r_end = periods["range"]  # type: ignore[misc]
        c_start, c_end = periods["compare_range"]  # type: ignore[misc]
        rounds.append(("区间", str(r_start), str(r_end), str(c_start), str(c_end)))

    # 2. 002 客户收入分析（月） + 006 流失客户分析（月）
    for round_name, start, end, cmp_s, cmp_e in rounds:
        span = "%s_%s" % (_compact(start), _compact(end))
        for state_label, stock_code, statis_time in C002_STATES:
            add(
                key="c002_%s_%s" % (round_name, state_label),
                kind="c002",
                name="客户收入分析（月）",
                filename="客户收入分析（月）-%s_%s.xlsx" % (state_label, span),
                round_name=round_name,
                reportlet=REPORTLET_C002,
                start_month=start,
                end_month=end,
                compare_start=cmp_s,
                compare_end=cmp_e,
                stock_increase=stock_code,
                is_statis_time=statis_time,
            )
        for var_label, spec_code, lost_code in C006_VARIANTS:
            add(
                key="c006_%s_%s" % (round_name, var_label),
                kind="c006",
                name="流失客户分析（月）",
                filename="流失客户分析（月）-%s_%s.xlsx" % (var_label, span),
                round_name=round_name,
                reportlet=REPORTLET_C006,
                start_month=start,
                end_month=end,
                compare_start=cmp_s,
                compare_end=cmp_e,
                spec_type_id=spec_code,
                lost_cust_type=lost_code,
            )

    # 3. 014 重点关注客户情况月表-业财
    add(
        key="c014",
        kind="c014",
        name="重点关注客户情况月表-业财",
        filename="重点关注客户情况月表-业财_%s.xlsx" % label,
        round_name="单月",
        reportlet=REPORTLET_C014,
        start_month=single,
        end_month=single,
    )

    # 4. 005 流失挽回客户跟进情况统计报表（月）
    add(
        key="c005",
        kind="c005",
        name="流失挽回客户跟进情况统计报表（月）",
        filename="流失挽回客户跟进情况统计报表（月）_%s.xlsx" % label,
        round_name="单月",
        reportlet=REPORTLET_C005,
        op="view",
        start_month=single,
        end_month=single,
    )

    # 5. 001 流失客户跟进情况统计报表（月）
    add(
        key="c001",
        kind="c001",
        name="流失客户跟进情况统计报表（月）",
        filename="流失客户跟进情况统计报表（月）_%s.xlsx" % label,
        round_name="单月",
        reportlet=REPORTLET_C001,
        op="view",
        start_month=single,
        end_month=single,
    )

    return tuple(specs)


# ================= 目录与内容形态校验 =================


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, require_report_month_start(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def _stem(name: str) -> str:
    return os.path.splitext(os.path.basename(str(name)))[0]


def _has_html_table(data: bytes) -> bool:
    if _HTML_TABLE_MARK in data[:300000].lower():
        return True
    if len(data) <= 300000:
        return False
    step, lookahead = 65536, len(_HTML_TABLE_MARK) - 1
    for offset in range(300000, len(data), step):
        if _HTML_TABLE_MARK in data[offset : offset + step + lookahead].lower():
            return True
    return False


def _looks_like_fr_error(data: bytes) -> bool:
    head = data[:8192].lower()
    for mark in _FR_ERROR_MARKS:
        if mark.encode("utf-8") in head or mark.encode("gbk", "ignore") in head:
            return True
    return False


def _html_title(data: bytes) -> str:
    match = re.search(rb"<title[^>]*>(.*?)</title>", data[:16384], re.I | re.S)
    if not match:
        return ""
    try:
        return re.sub(r"\s+", " ", match.group(1).decode("utf-8", "ignore")).strip()[:40]
    except Exception:  # noqa: BLE001
        return ""


def describe_bytes(data: bytes) -> str:
    if data.startswith(_OLE2_MAGIC):
        kind = "OLE2/xls"
    elif any(data.startswith(m) for m in _ZIP_MAGICS):
        kind = "ZIP/xlsx"
    else:
        probe = data[3:] if data.startswith(_BOM) else data
        head = probe.lstrip().lower()
        if head.startswith((b"<!doctype", b"<html")) or _HTML_TABLE_MARK in probe[:300000].lower():
            kind = "HTML-xls" if _has_html_table(probe) else "HTML页面"
        elif head.startswith((b"{", b"[")):
            kind = "JSON/文本"
        else:
            kind = "未知内容"
    preview = data[:160].decode("utf-8-sig", errors="replace")
    preview = "".join(c if c.isprintable() else "." for c in " ".join(preview.split()))[:100]
    title = _html_title(data)
    extra = " title=%r" % title if title else ""
    return "type=%s bytes=%d%s preview=%r" % (kind, len(data), extra, preview)


def sniff_table_bytes(data: bytes, label: str = "") -> dict[str, str]:
    """识别导出字节形态：真 xlsx / 真 xls / HTML 伪 xls；拦截登录页与帆软出错页。"""
    if not data:
        raise ValueError("导出内容为空：%s" % label)
    if data.startswith(_OLE2_MAGIC):
        return {"kind": "xls", "ext": ".xls", "detail": "OLE2/BIFF8"}
    if any(data.startswith(m) for m in _ZIP_MAGICS):
        return {"kind": "xlsx", "ext": ".xlsx", "detail": "ZIP/OOXML"}

    probe = data[3:] if data.startswith(_BOM) else data
    head = probe.lstrip().lower()[:64]
    is_html = head.startswith((b"<!doctype", b"<html", b"<?xml")) or (
        _HTML_TABLE_MARK in probe[:300000].lower()
    )
    if not is_html:
        raise ValueError("导出内容不是有效表格：%s；%s" % (label, describe_bytes(data)))

    low = probe[:300000].lower()
    if b'type="password"' in low or b"type='password'" in low:
        raise ValueError("导出返回登录页（登录态失效）：%s；%s" % (label, describe_bytes(data)))
    if _looks_like_fr_error(data):
        raise ValueError("导出返回帆软出错页：%s；%s" % (label, describe_bytes(data)))
    if not _has_html_table(probe):
        raise ValueError("导出返回 HTML 但无 <table>：%s；%s" % (label, describe_bytes(data)))
    return {"kind": "html-xls", "ext": ".xls", "detail": "HTML表格（伪XLS）"}


def resolve_target_path(target: str, sniff: dict[str, str]) -> tuple[str, str]:
    """根据目标扩展名与实际字节形态决定最终落盘路径，避免 Excel 弹窗告警。"""
    wanted = os.path.splitext(target)[1].lower()
    if wanted in _EXT_COMPAT and sniff["kind"] in _EXT_COMPAT[wanted]:
        return target, ""
    base = os.path.splitext(target)[0]
    final = base + sniff["ext"]
    note = "内容实为 %s（%s），扩展名由 %s 改为 %s" % (
        sniff["kind"],
        sniff["detail"],
        wanted or "(无)",
        sniff["ext"],
    )
    return final, note


def is_valid_table_file(path: str) -> bool:
    if not path or not os.path.isfile(path):
        return False
    size = os.path.getsize(path)
    if size < 64:
        return False
    try:
        with open(path, "rb") as stream:
            data = stream.read(1 << 20)
        sniff = sniff_table_bytes(data, path)
        if sniff["kind"] == "xlsx":
            with zipfile.ZipFile(path, "r") as archive:
                if archive.testzip() is not None:
                    return False
                names = set(archive.namelist())
                if not any(n.startswith("xl/") for n in names):
                    return False
    except (OSError, ValueError, zipfile.BadZipFile):
        return False
    return True


def existing_valid_table(folder: str, spec: TableSpec) -> str:
    """按文件名主干查找已有有效文件（兼容 .xlsx / .xls / .xlsm）。"""
    stem = _stem(spec.filename)
    for ext in EXCEL_EXTS:
        candidate = os.path.join(folder, stem + ext)
        if is_valid_table_file(candidate):
            return candidate
    return ""


def missing_tables(folder: str, data_date: str) -> list[TableSpec]:
    specs = build_table_specs(data_date)
    return [spec for spec in specs if not existing_valid_table(folder, spec)]


def tables_complete(folder: str, data_date: str) -> bool:
    return not missing_tables(folder, data_date)


def resolved_table_paths(folder: str, data_date: str) -> list[str]:
    """按任务顺序返回已落盘的有效文件路径（必须全部存在）。"""
    specs = build_table_specs(data_date)
    out: list[str] = []
    missing: list[str] = []
    for spec in specs:
        found = existing_valid_table(folder, spec)
        if not found:
            missing.append(spec.filename)
        else:
            out.append(found)
    if missing:
        raise ValueError(
            "SC-21 缺少 %d/%d 张有效表：%s"
            % (len(missing), len(specs), "、".join(missing))
        )
    return out


# ================= ZIP 打包 =================


def archive_file_name(data_date: str) -> str:
    return ARCHIVE_FILE_TEMPLATE.format(yyyymm=report_month_compact(data_date))


def archive_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, archive_file_name(data_date))


def _archive_is_valid(path: str, expected_names: list[str]) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        with zipfile.ZipFile(path, "r") as archive:
            return (
                archive.namelist() == expected_names
                and archive.testzip() is None
            )
    except (OSError, zipfile.BadZipFile):
        return False


def build_mail_archive(
    source_paths: list[str], folder: str, data_date: str
) -> str:
    if not source_paths:
        raise ValueError("SC-21 缺少可打包的表文件")
    names = [os.path.basename(path) for path in source_paths]
    if len(set(names)) != len(names):
        raise ValueError("SC-21 表文件名重复，无法安全打包")
    target = archive_path(folder, data_date)
    if _archive_is_valid(target, names):
        try:
            target_mtime = os.path.getmtime(target)
            fresh = all(
                os.path.getmtime(path) <= target_mtime
                for path in source_paths
            )
        except OSError:
            fresh = False
        if fresh:
            slog.info("SC-21 ZIP 已存在且有效，复用：%s", target)
            return target
    os.makedirs(folder, exist_ok=True)
    fd, staged = tempfile.mkstemp(prefix=".sc21_", suffix=".zip", dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(
            staged,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
            allowZip64=True,
        ) as archive:
            for path, name in zip(source_paths, names):
                if not os.path.isfile(path):
                    raise FileNotFoundError("SC-21 表文件不存在：%s" % path)
                archive.write(path, arcname=name)
        if not _archive_is_valid(staged, names):
            raise ValueError("SC-21 ZIP 校验失败，不落盘")
        os.replace(staged, target)
    except Exception:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    slog.info(
        "SC-21 ZIP 打包完成：%d 张表 path=%s bytes=%d",
        len(source_paths),
        target,
        os.path.getsize(target),
    )
    return target


# ================= 清理与规划 =================


def clear_scene_outputs(folder: str, data_date: str) -> None:
    """手工指定报告月重做：清表文件、ZIP、幂等标记与发信记录。"""
    if not folder or not os.path.isdir(folder):
        return
    expected_stems = {_stem(s.filename) for s in build_table_specs(data_date)}
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if os.path.isdir(path):
            if name == ".mail_sent":
                shutil.rmtree(path, ignore_errors=True)
            continue
        ext = os.path.splitext(name)[1].lower()
        should_remove = (
            (_stem(name) in expected_stems and ext in EXCEL_EXTS)
            or ext in (".zip", ".part")
            or name in ("ready.flag", "processed.flag", "downloaded.flag")
        )
        if should_remove:
            try:
                os.remove(path)
            except OSError:
                pass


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
    latest_text = report_month_start_for_run(today).strftime("%Y-%m-%d")
    if is_ready(config.work_dir, latest_text):
        return []
    return [latest_text]


# ================= 周报（SC-21-周报）与周报月度（SC-21-周报-月度） =================


def last_week_sunday(run_day: dt.date | None = None) -> dt.date:
    """返回相对运行日的「上一周的周日」（无论周一~周日运行均指向最近一个已过去的周日）。"""
    day = run_day or dt.date.today()
    return day - dt.timedelta(days=day.weekday() + 1)


def require_weekly_date(day_text: str) -> str:
    text = (day_text or "").strip()[:10]
    try:
        day = dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(
            "SC-21 周报「数据日期」格式应为 yyyy-MM-dd，收到 %r" % day_text
        ) from exc
    return day.strftime("%Y-%m-%d")


def weekly_income_range(data_date: str) -> tuple[str, str]:
    """按周运行时第 8 张客户收入分析（日）区间：统计日往前推 6 天～统计日（周日 → 周一～周日）。"""
    end_day = dt.date.fromisoformat(require_weekly_date(data_date))
    start_day = end_day - dt.timedelta(days=6)
    return start_day.strftime("%Y-%m-%d"), end_day.strftime("%Y-%m-%d")


def same_day_last_year(day_text: str) -> str:
    """去年同日（处理 2 月 29 日 → 2 月 28 日）。"""
    day = dt.date.fromisoformat(require_weekly_date(day_text))
    target_year = day.year - 1
    max_day = calendar.monthrange(target_year, day.month)[1]
    return dt.date(target_year, day.month, min(day.day, max_day)).strftime("%Y-%m-%d")


def weekly_day_compact(data_date: str) -> str:
    return dt.date.fromisoformat(require_weekly_date(data_date)).strftime("%Y%m%d")


def weekly_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, "weekly", require_weekly_date(data_date))


def is_weekly_ready(work_dir: str, data_date: str) -> bool:
    folder = weekly_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def weekly_monthly_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(
        work_dir, "weekly_monthly", require_report_month_start(data_date)
    )


def is_weekly_monthly_ready(work_dir: str, data_date: str) -> bool:
    folder = weekly_monthly_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def build_weekly_table_specs_for_range(
    stat_date: str,
    income_start: str,
    income_end: str,
    *,
    round_name: str = "每周",
) -> tuple[TableSpec, ...]:
    """按给定的快照统计日（前 7 张表）和客户收入分析区间（第 8 张表）生成 8 张表清单。"""
    stat_str = require_weekly_date(stat_date)
    stat_day = dt.date.fromisoformat(stat_str)
    inc_start = require_weekly_date(income_start)
    inc_end = require_weekly_date(income_end)
    day_compact = stat_day.strftime("%Y%m%d")
    inc_start_compact = dt.date.fromisoformat(inc_start).strftime("%Y%m%d")
    inc_end_compact = dt.date.fromisoformat(inc_end).strftime("%Y%m%d")
    cmp_start = same_day_last_year(inc_start)
    cmp_end = same_day_last_year(inc_end)
    year_first = dt.date(stat_day.year, 1, 1).strftime("%Y-%m-%d")

    specs: list[TableSpec] = []

    def add(**kwargs) -> None:
        specs.append(TableSpec(index=len(specs) + 1, round_name=round_name, **kwargs))

    add(
        key="w_act_prov",
        kind="w_act_prov",
        name="多活动报表-省份",
        filename="多活动报表-统计省份表格_%s.xlsx" % day_compact,
        reportlet=WEEKLY_REPORTLET_ACT_PROV,
        start_month=year_first,
        end_month=stat_str,
    )
    add(
        key="w_act_nat",
        kind="w_act_nat",
        name="多活动报表-全国明细",
        filename="多活动报表-统计全国明细表格_%s.xlsx" % day_compact,
        viewlet_encoded=WEEKLY_VIEWLET_ACT_NAT_ENCODED,
        start_month=year_first,
        end_month=stat_str,
    )
    add(
        key="w_target",
        kind="w_target",
        name="寄递营销目标完成进度监控表",
        filename="寄递营销目标完成进度监控表_%s.xlsx" % day_compact,
        reportlet=WEEKLY_REPORTLET_TARGET,
        start_month=stat_str,
        end_month=stat_str,
    )
    add(
        key="w_team_sum",
        kind="w_team_sum",
        name="各省营销人员队伍建设及业绩完成情况表-汇总表",
        filename="各省营销人员队伍建设及业绩完成情况表-汇总表_%s.xlsx" % day_compact,
        reportlet=WEEKLY_REPORTLET_TEAM_SUM,
        start_month=stat_str,
        end_month=stat_str,
    )
    add(
        key="w_team_dtl",
        kind="w_team_dtl",
        name="各省营销人员队伍建设及业绩完成情况表-明细表",
        filename="各省营销人员队伍建设及业绩完成情况表-明细表_%s.xlsx" % day_compact,
        viewlet_encoded=WEEKLY_VIEWLET_TEAM_DTL_ENCODED,
        start_month=stat_str,
        end_month=stat_str,
    )
    add(
        key="w_stock",
        kind="w_stock",
        name="存量提升成效监控报表",
        filename="存量提升成效监控报表_%s.xlsx" % day_compact,
        reportlet=WEEKLY_REPORTLET_STOCK,
        start_month=stat_str,
        end_month=stat_str,
    )
    add(
        key="w_compete",
        kind="w_compete",
        name="竞品策反成效监控报表",
        filename="竞品策反成效监控报表_%s.xlsx" % day_compact,
        reportlet=WEEKLY_REPORTLET_COMPETE,
        start_month=stat_str,
        end_month=stat_str,
    )
    add(
        key="w_income_d",
        kind="w_income_d",
        name="客户收入分析（日）",
        filename="客户收入分析_%s-%s.xlsx" % (inc_start_compact, inc_end_compact),
        reportlet=WEEKLY_REPORTLET_INCOME_D,
        start_month=inc_start,
        end_month=inc_end,
        compare_start=cmp_start,
        compare_end=cmp_end,
    )
    return tuple(specs)


def build_weekly_table_specs(data_date: str) -> tuple[TableSpec, ...]:
    """生成周报（SC-21-周报）的 8 张表：前 7 张取统计日（上周日），第 8 张取近 7 日（上周一～上周日）。"""
    inc_start, inc_end = weekly_income_range(data_date)
    return build_weekly_table_specs_for_range(
        inc_end, inc_start, inc_end, round_name="每周"
    )


def build_weekly_monthly_table_specs(data_date: str) -> tuple[TableSpec, ...]:
    """生成周报月度（SC-21-周报-月度）的 8 张表：前 7 张取目标月月末，第 8 张取目标月1号～月末。"""
    month_start, month_end = report_month_bounds(data_date)
    return build_weekly_table_specs_for_range(
        month_end, month_start, month_end, round_name="周报月度"
    )


def _missing_for_specs(folder: str, specs: tuple[TableSpec, ...]) -> list[TableSpec]:
    return [spec for spec in specs if not existing_valid_table(folder, spec)]


def _resolved_for_specs(
    folder: str, specs: tuple[TableSpec, ...], label: str
) -> list[str]:
    out: list[str] = []
    missing: list[str] = []
    for spec in specs:
        found = existing_valid_table(folder, spec)
        if not found:
            missing.append(spec.filename)
        else:
            out.append(found)
    if missing:
        raise ValueError(
            "%s缺少 %d/%d 张有效表：%s"
            % (label, len(missing), len(specs), "、".join(missing))
        )
    return out


def _build_zip_archive(
    source_paths: list[str],
    target: str,
    folder: str,
    *,
    label: str,
    prefix: str,
) -> str:
    if not source_paths:
        raise ValueError("%s缺少可打包的表文件" % label)
    names = [os.path.basename(path) for path in source_paths]
    if len(set(names)) != len(names):
        raise ValueError("%s表文件名重复，无法安全打包" % label)
    if _archive_is_valid(target, names):
        try:
            target_mtime = os.path.getmtime(target)
            fresh = all(
                os.path.getmtime(path) <= target_mtime
                for path in source_paths
            )
        except OSError:
            fresh = False
        if fresh:
            slog.info("%s ZIP 已存在且有效，复用：%s", label, target)
            return target
    os.makedirs(folder, exist_ok=True)
    fd, staged = tempfile.mkstemp(prefix=prefix, suffix=".zip", dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(
            staged,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
            allowZip64=True,
        ) as archive:
            for path, name in zip(source_paths, names):
                if not os.path.isfile(path):
                    raise FileNotFoundError("%s表文件不存在：%s" % (label, path))
                archive.write(path, arcname=name)
        if not _archive_is_valid(staged, names):
            raise ValueError("%s ZIP 校验失败，不落盘" % label)
        os.replace(staged, target)
    except Exception:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    slog.info(
        "%s ZIP 打包完成：%d 张表 path=%s bytes=%d",
        label,
        len(source_paths),
        target,
        os.path.getsize(target),
    )
    return target


def _clear_outputs_for_specs(folder: str, specs: tuple[TableSpec, ...]) -> None:
    if not folder or not os.path.isdir(folder):
        return
    expected_stems = {_stem(s.filename) for s in specs}
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if os.path.isdir(path):
            if name == ".mail_sent":
                shutil.rmtree(path, ignore_errors=True)
            continue
        ext = os.path.splitext(name)[1].lower()
        should_remove = (
            (_stem(name) in expected_stems and ext in EXCEL_EXTS)
            or ext in (".zip", ".part")
            or name in ("ready.flag", "processed.flag", "downloaded.flag")
        )
        if should_remove:
            try:
                os.remove(path)
            except OSError:
                pass


def weekly_missing_tables(folder: str, data_date: str) -> list[TableSpec]:
    return _missing_for_specs(folder, build_weekly_table_specs(data_date))


def weekly_tables_complete(folder: str, data_date: str) -> bool:
    return not weekly_missing_tables(folder, data_date)


def weekly_resolved_table_paths(folder: str, data_date: str) -> list[str]:
    return _resolved_for_specs(
        folder, build_weekly_table_specs(data_date), "SC-21 周报"
    )


def weekly_archive_file_name(data_date: str) -> str:
    return WEEKLY_ARCHIVE_FILE_TEMPLATE.format(
        yyyymmdd=weekly_day_compact(data_date)
    )


def weekly_archive_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, weekly_archive_file_name(data_date))


def build_weekly_mail_archive(
    source_paths: list[str], folder: str, data_date: str
) -> str:
    return _build_zip_archive(
        source_paths,
        weekly_archive_path(folder, data_date),
        folder,
        label="SC-21 周报",
        prefix=".sc21w_",
    )


def clear_weekly_outputs(folder: str, data_date: str) -> None:
    """手工指定周报统计日重做：清表文件、ZIP、幂等标记与发信记录。"""
    _clear_outputs_for_specs(folder, build_weekly_table_specs(data_date))


def plan_weekly_data_dates(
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
        seen: set[str] = set()
        out: list[str] = []
        for day in manual:
            if len(day) < 10:
                continue
            text = require_weekly_date(day)
            if text in seen:
                continue
            seen.add(text)
            out.append(text)
        return out
    target_text = last_week_sunday(today).strftime("%Y-%m-%d")
    if is_weekly_ready(config.work_dir, target_text):
        return []
    return [target_text]


def weekly_monthly_missing_tables(folder: str, data_date: str) -> list[TableSpec]:
    return _missing_for_specs(folder, build_weekly_monthly_table_specs(data_date))


def weekly_monthly_tables_complete(folder: str, data_date: str) -> bool:
    return not weekly_monthly_missing_tables(folder, data_date)


def weekly_monthly_resolved_table_paths(folder: str, data_date: str) -> list[str]:
    return _resolved_for_specs(
        folder, build_weekly_monthly_table_specs(data_date), "SC-21 周报月度"
    )


def weekly_monthly_archive_file_name(data_date: str) -> str:
    return WEEKLY_MONTHLY_ARCHIVE_FILE_TEMPLATE.format(
        yyyymm=report_month_compact(data_date)
    )


def weekly_monthly_archive_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, weekly_monthly_archive_file_name(data_date))


def build_weekly_monthly_mail_archive(
    source_paths: list[str], folder: str, data_date: str
) -> str:
    return _build_zip_archive(
        source_paths,
        weekly_monthly_archive_path(folder, data_date),
        folder,
        label="SC-21 周报月度",
        prefix=".sc21wm_",
    )


def clear_weekly_monthly_outputs(folder: str, data_date: str) -> None:
    """手工指定周报月度报告月重做：清表文件、ZIP、幂等标记与发信记录。"""
    _clear_outputs_for_specs(folder, build_weekly_monthly_table_specs(data_date))


def plan_weekly_monthly_data_dates(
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
    latest_text = report_month_start_for_run(today).strftime("%Y-%m-%d")
    if is_weekly_monthly_ready(config.work_dir, latest_text):
        return []
    return [latest_text]
