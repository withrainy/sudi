# -*- coding: utf-8 -*-
"""GN-93 落盘、报告月规划、原始表校验与结果文件命名。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
from dataclasses import dataclass
from typing import TYPE_CHECKING

from sudi_rpa.scenarios.gn_93._const import (
    COPY_SHEET_TEMPLATES,
    INDUSTRY_LEVEL1_BOTH,
    INDUSTRY_LEVEL1_DS,
    INDUSTRY_LEVEL1_SQ,
    INDUSTRY_LEVEL2_DS_ALL,
    INDUSTRY_LEVEL2_SQ_ALL,
    RAW_FILE_TEMPLATE,
    RESULT_FILE_TEMPLATE,
    SHEET_DS_LEVEL1_CUMULATIVE,
    SHEET_DS_LEVEL1_MONTH,
    SHEET_DS_LEVEL2_CUMULATIVE,
    SHEET_DS_LEVEL2_MONTH,
    SHEET_HEADQUARTER_CUMULATIVE,
    SHEET_HEADQUARTER_MONTH,
    SHEET_SQ_LEVEL1_CUMULATIVE,
    SHEET_SQ_LEVEL1_MONTH,
    SHEET_SQ_LEVEL2_CUMULATIVE,
    SHEET_SQ_LEVEL2_MONTH,
    TABLE_BY_KEY,
    TABLE_COUNT,
    TABLE_KEYS,
    TABLE_SPECS,
    TOTAL_LEVEL_HEADQUARTER,
    TOTAL_LEVEL_PROVINCE,
    TableSpec,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_93._config import IntranetConfig


def report_month_start_for_run(run_day: dt.date | None = None) -> dt.date:
    """运行日对应的默认报告月：上一自然月的 1 号。"""
    day = run_day or dt.date.today()
    last = day.replace(day=1) - dt.timedelta(days=1)
    return dt.date(last.year, last.month, 1)


def require_report_month_start(day_text: str) -> str:
    """校验并归一化报告月 1 号（yyyy-MM-01）。"""
    text = (day_text or "").strip()[:10]
    try:
        day = dt.date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(
            "GN-93 月报「数据日期」格式应为 yyyy-MM-dd，收到 %r"
            % day_text
        ) from exc
    if day.day != 1:
        raise ValueError(
            "GN-93 月报「数据日期」必须填目标报告月的1号，收到 %s"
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
    """查询条件月份，形如 2026-11。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y-%m")


def report_month_compact(data_date: str) -> str:
    """年月紧凑格式，形如 202611。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.strftime("%Y%m")


def report_month_number(data_date: str) -> int:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return start.month


def report_period_label(data_date: str) -> str:
    """邮件/文件名展示口径，形如 2026年11月。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%04d年%d月" % (start.year, start.month)


def month_sheet_suffix(data_date: str) -> str:
    """sheet 名模板里的当月数字，形如 11（模板自带「月」）。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "%d" % start.month


def cumulative_sheet_suffix(data_date: str) -> str:
    """sheet 名模板里的年累计数字，形如 1-11（模板自带「月」）。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return "1-%d" % start.month


def statistic_period_strings(
    data_date: str, *, cumulative: bool
) -> tuple[str, str, str, str]:
    """(统计起, 统计止, 对比起, 对比止)，格式 yyyy-MM。"""
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    curr = "%04d-%02d" % (start.year, start.month)
    prev = "%04d-%02d" % (start.year - 1, start.month)
    if not cumulative:
        return curr, curr, prev, prev
    return (
        "%04d-01" % start.year,
        curr,
        "%04d-01" % (start.year - 1),
        prev,
    )


@dataclass(frozen=True)
class TableQuery:
    """一张原始表的完整查询口径（日期 + 机构层级 + 行业）。"""

    key: str
    index: int
    file_name: str
    cumulative: bool
    stats_start: str
    stats_end: str
    compare_start: str
    compare_end: str
    total_level: str
    industry1: str
    industry2: str


def table_file_name(table_key: str) -> str:
    spec = TABLE_BY_KEY.get(table_key)
    if spec is None:
        raise ValueError("GN-93 未知原始表：%r" % (table_key,))
    return RAW_FILE_TEMPLATE.format(index=spec.index)


def table_path(folder: str, table_key: str) -> str:
    return os.path.join(folder, table_file_name(table_key))


def table_paths(folder: str) -> list[str]:
    return [table_path(folder, key) for key in TABLE_KEYS]


def table_queries(data_date: str) -> tuple[TableQuery, ...]:
    queries: list[TableQuery] = []
    for spec in TABLE_SPECS:
        stats_start, stats_end, compare_start, compare_end = (
            statistic_period_strings(data_date, cumulative=spec.cumulative)
        )
        if spec.industry2_all:
            if spec.industry == INDUSTRY_LEVEL1_SQ:
                industry2 = INDUSTRY_LEVEL2_SQ_ALL
            elif spec.industry == INDUSTRY_LEVEL1_DS:
                industry2 = INDUSTRY_LEVEL2_DS_ALL
            else:
                industry2 = ""
        else:
            industry2 = ""
        total_level = (
            TOTAL_LEVEL_HEADQUARTER
            if spec.level == "总部"
            else TOTAL_LEVEL_PROVINCE
        )
        queries.append(
            TableQuery(
                key=spec.key,
                index=spec.index,
                file_name=table_file_name(spec.key),
                cumulative=spec.cumulative,
                stats_start=stats_start,
                stats_end=stats_end,
                compare_start=compare_start,
                compare_end=compare_end,
                total_level=total_level,
                industry1=spec.industry,
                industry2=industry2,
            )
        )
    return tuple(queries)


def table_query_map(data_date: str) -> dict[str, TableQuery]:
    return {query.key: query for query in table_queries(data_date)}


def expected_header_text(query: TableQuery) -> str:
    """报表页面/原始表 E1 表头里的月份口径（空白归一化后匹配）。"""
    return "统计月份： %s~%s；对比月份：%s~%s" % (
        query.stats_start,
        query.stats_end,
        query.compare_start,
        query.compare_end,
    )


def result_file_name(data_date: str) -> str:
    start = dt.date.fromisoformat(require_report_month_start(data_date))
    return RESULT_FILE_TEMPLATE.format(year=start.year, month=start.month)


def result_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, result_file_name(data_date))


def result_sheet_names(data_date: str) -> list[str]:
    """结果 workbook 的 10 张 sheet 名称（固定顺序）。"""
    month = month_sheet_suffix(data_date)
    cumulative = cumulative_sheet_suffix(data_date)
    templates = (
        SHEET_HEADQUARTER_MONTH,
        SHEET_HEADQUARTER_CUMULATIVE,
        SHEET_SQ_LEVEL1_MONTH,
        SHEET_DS_LEVEL1_MONTH,
        SHEET_SQ_LEVEL1_CUMULATIVE,
        SHEET_DS_LEVEL1_CUMULATIVE,
        SHEET_SQ_LEVEL2_MONTH,
        SHEET_SQ_LEVEL2_CUMULATIVE,
        SHEET_DS_LEVEL2_MONTH,
        SHEET_DS_LEVEL2_CUMULATIVE,
    )
    return [
        template.format(month=month, cumulative=cumulative)
        for template in templates
    ]


def scene_day_dir(work_dir: str, data_date: str) -> str:
    return os.path.join(work_dir, require_report_month_start(data_date))


def is_ready(work_dir: str, data_date: str) -> bool:
    folder = scene_day_dir(work_dir, data_date)
    return os.path.isfile(os.path.join(folder, "ready.flag"))


def _normalize_text(value) -> str:
    return "".join(str(value or "").split())


def _row_cell(row, index: int):
    if row is None or index < 0 or index >= len(row):
        return None
    return row[index]


def validate_table_xlsx(
    path: str, table_key: str, data_date: str = ""
) -> list[str]:
    """校验原始表文件，返回失败原因列表（空列表=校验通过）。

    注意：导出中的临时文件后缀是 ``.xlsx.part``，openpyxl 按路径名校验
    扩展名时会拒绝；这里统一用二进制文件句柄打开，避免误判。
    """
    reasons: list[str] = []
    spec: TableSpec | None = TABLE_BY_KEY.get(table_key)
    if spec is None:
        return ["未知原始表：%r" % (table_key,)]
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        return ["无法读取文件大小：%s" % exc]
    if size < 512:
        return ["文件过小（%d 字节）" % size]
    try:
        from openpyxl import load_workbook

        with open(path, "rb") as handle:
            # 不用只读模式：FineReport 导出的 xlsx 可能出现 dimension=A1 但
            # sheetData 里实际有完整数据行；只读模式会按 dimension 截断成 1 行。
            wb = load_workbook(handle, read_only=False, data_only=True)
            try:
                if not wb.sheetnames:
                    return ["xlsx 没有 worksheet"]
                ws = wb[wb.sheetnames[0]]
                max_row = int(ws.max_row or 0)
                max_col = int(ws.max_column or 0)
                expected_cols = 25 if spec.industry2_all else 24
                if max_col < expected_cols:
                    reasons.append(
                        "列数不足：实际 %d，期望至少 %d"
                        % (max_col, expected_cols)
                    )
                if max_row < 6:
                    reasons.append("行数不足：实际 %d" % max_row)
                rows = list(
                    ws.iter_rows(
                        min_row=1,
                        max_row=min(max_row, 12),
                        values_only=True,
                    )
                )
            finally:
                wb.close()
    except Exception as exc:  # noqa: BLE001
        return ["无法解析为有效 xlsx：%s" % exc]
    if len(rows) < 4:
        reasons.append("缺少表头行（仅 %d 行）" % len(rows))
        return reasons
    head0 = _normalize_text(_row_cell(rows[0], 0))
    row2 = [
        _normalize_text(_row_cell(rows[1], idx)) for idx in range(5)
    ]
    row4 = [
        _normalize_text(value)
        for value in (rows[3] or ())
    ]
    if "行业客户分析" not in head0:
        reasons.append("标题不符：A1=%r" % _row_cell(rows[0], 0))
    if row2[0] != "序号":
        reasons.append("表头 A2 应为序号，实际 %r" % row2[0])
    expected_code_header = (
        "总部区划编码" if spec.level == "总部" else "省份区划编码"
    )
    expected_name_header = (
        "总部区划名称" if spec.level == "总部" else "省份区划名称"
    )
    if row2[1] != expected_code_header:
        reasons.append(
            "机构编码表头不符：期望 %s，实际 %r"
            % (expected_code_header, row2[1])
        )
    if row2[2] != expected_name_header:
        reasons.append(
            "机构名称表头不符：期望 %s，实际 %r"
            % (expected_name_header, row2[2])
        )
    if row2[3] != "一级行业":
        reasons.append("D2 应为一级行业，实际 %r" % row2[3])
    expected_e_header = "二级行业" if spec.industry2_all else "统计期"
    if row2[4] != expected_e_header:
        reasons.append(
            "E2 表头不符：期望 %s，实际 %r"
            % (expected_e_header, row2[4])
        )
    if not any("客户数" in cell for cell in row4):
        reasons.append("第4行缺少客户数表头")
    if not any(
        "重量" in cell and "kg" in cell.lower() for cell in row4
    ):
        reasons.append("第4行缺少重量(kg)表头")
    if data_date:
        query = table_query_map(data_date).get(table_key)
        if query is None:
            reasons.append("无法生成日期口径：%s" % data_date)
        else:
            title = _normalize_text(_row_cell(rows[0], 4))
            expected = _normalize_text(expected_header_text(query))
            if expected not in title:
                reasons.append(
                    "日期口径不符：期望包含 %s，实际 E1=%r"
                    % (expected_header_text(query), _row_cell(rows[0], 4))
                )
    # 一级行业口径校验（表1/2 同时含商企、电商；其余单行业）
    industry_text = "".join(
        _normalize_text(_row_cell(row, 3)) for row in rows[4:]
    )
    if spec.industry == INDUSTRY_LEVEL1_BOTH:
        for expected_name in ("商企类", "电商类"):
            if expected_name not in industry_text:
                reasons.append(
                    "一级行业缺少 %s（实际前几行=%r）"
                    % (expected_name, industry_text[:80])
                )
    else:
        expected_name = (
            "商企类"
            if spec.industry == INDUSTRY_LEVEL1_SQ
            else "电商类"
        )
        if expected_name not in industry_text:
            reasons.append(
                "一级行业缺少 %s（实际前几行=%r）"
                % (expected_name, industry_text[:80])
            )
    return reasons


def is_valid_table_xlsx(
    path: str, table_key: str, data_date: str = ""
) -> bool:
    """校验原始表文件：是有效 xlsx，且表头/机构层级/行业/日期口径匹配。"""
    return not validate_table_xlsx(path, table_key, data_date)


def missing_tables(folder: str, data_date: str) -> list[TableSpec]:
    missing: list[TableSpec] = []
    for spec in TABLE_SPECS:
        path = table_path(folder, spec.key)
        if is_valid_table_xlsx(path, spec.key, data_date):
            continue
        missing.append(spec)
    return missing


def tables_complete(folder: str, data_date: str) -> bool:
    if len(TABLE_SPECS) != TABLE_COUNT:
        return False
    return not missing_tables(folder, data_date)


def clear_scene_outputs(folder: str, data_date: str) -> None:
    """手工指定报告月重做：清原始表、结果文件、幂等标记与发信记录。"""
    if not folder or not os.path.isdir(folder):
        return
    targets = list(table_paths(folder)) + [result_path(folder, data_date)]
    for path in targets:
        for candidate in (
            path,
            path + ".part",
            path + ".tmp",
            path + ".invalid.xlsx",
        ):
            if not os.path.isfile(candidate):
                continue
            try:
                os.remove(candidate)
            except OSError:
                pass
    for name in os.listdir(folder):
        if name.endswith((".part", ".tmp")):
            path = os.path.join(folder, name)
            if os.path.isfile(path):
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
        shutil.rmtree(mail_dir, ignore_errors=True)


def copy_sheet_specs(data_date: str) -> dict[str, str]:
    """table_key -> 结果 sheet 名（直接复制的 8 张表）。"""
    month = month_sheet_suffix(data_date)
    cumulative = cumulative_sheet_suffix(data_date)
    return {
        key: template.format(month=month, cumulative=cumulative)
        for key, template in COPY_SHEET_TEMPLATES.items()
    }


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
