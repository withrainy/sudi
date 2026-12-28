# -*- coding: utf-8 -*-
"""GJ-13 周报：以上一周周报为底稿追加一期。

「分析试图」右侧的辅助表会被不断增长的周数据列顶到，``_layout_aux`` 负责让位：
- 周数据列快碰到辅助表时，把辅助表整体右移 ``AUX_SHIFT`` 列；
- 环节柱图的「90分位天数」小表移到辅助表右侧，周期列表可以一直向下追加；
- 周期列表按周数据列重建，保证趋势图区间连续、不缺周。
"""
from __future__ import annotations

import os
import re
import shutil
import sys
from copy import copy
from typing import Any, Mapping

import openpyxl
from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef, StrRef
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import column_index_from_string, get_column_letter as letter
from openpyxl.worksheet.dimensions import ColumnDimension

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gj_13._detail import METRICS, NO_DATA, TOTAL

SHEET_VIEW = "分析试图"  # 客户模板原名如此
SHEET_FILTER = "筛选条件"
SHEET_P90 = "90分位结果-辅助公式"
SHEET_DEPT = "部门考核指标"

TITLE_ROW = 12
FIRST_WEEK_COL = 8          # H
AUX_FIRST_ROW = 14          # 周期列表首行
AUX_SHIFT = 60
AUX_WIDTH = 8               # 辅助表原占 8 列（DC:DJ）
STAGE_TITLE = "90分位天数"
STAGE_ROWS = 9              # 标题 + 8 个环节
STAGE_TOP = 13
STAGE_COL_OFFSET = 3
P90_FIRST, P90_LAST = 2, 50
P90_COLS = 12               # A:L
WEEK_WIDTH = 14.375

# 场景十周报 N21 的口径
_BANDS = ("数量(T ≤ 4)", "数量(4< T ≤10)", "数量(10< T ≤12)", "数量(12< T ≤15)", "数量(15< T ≤18)")
_DAY_18 = ("美国", "加拿大", "澳大利亚")
_DAY_15 = ("英国", "法国", "德国", "意大利", "西班牙")
_DAY_9 = "日本"

_WEEK_RE = re.compile(r"^(?:(\d{4})\.)?(\d{1,2})\.(\d)周")
_PERIOD_RE = re.compile(r"(\d{4})-(\d{4})")


def next_week_label(title: str) -> str:
    """沿用旧规则：每月固定 4 周，满 4 进月、满 12 月进年。"""
    match = _WEEK_RE.match(str(title or "").strip())
    if not match:
        raise ValueError("无法识别周次标题：%r" % title)
    year, month, week = match.group(1), int(match.group(2)), int(match.group(3)) + 1
    if week > 4:
        week, month = 1, month + 1
        if month > 12:
            month = 1
            year = str(int(year) + 1) if year else None
    return "%s%d.%d周" % (year + "." if year else "", month, week)


def _com_recalculate(path: str) -> None:
    """用 WPS/Excel 刷新透视表、重算公式并保存（仅 Windows）。"""
    if sys.platform != "win32":
        raise RuntimeError("表格重算仅支持 Windows")
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    app = None
    errors = []
    for prog_id in ("Ket.Application", "Excel.Application"):
        try:
            app = win32com.client.DispatchEx(prog_id)
            break
        except Exception as exc:
            errors.append("%s: %s" % (prog_id, exc))
    if app is None:
        raise RuntimeError("无法启动 WPS/Excel：%s" % "；".join(errors))
    book = None
    try:
        app.DisplayAlerts = False
        book = app.Workbooks.Open(os.path.abspath(path))
        book.RefreshAll()
        app.Calculate()
        book.Save()
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


def read_n21(path: str) -> float:
    """按场景十周报里的明细重算 N21：程序写出的公式没有缓存值，直接读是空的。

    美加澳 18 天、英法德意西 15 天、日本 9 天内妥投量之和 ÷ 三组业务量之和。
    """
    book = openpyxl.load_workbook(path, data_only=True)
    try:
        values = book.active.iter_rows(max_row=14, values_only=True)
        header = next(values)
        rows = {r[1]: dict(zip(header, r)) for r in values if r[1]}
    finally:
        book.close()
    try:
        reached = sum(float(rows[c][b]) for c in _DAY_18 for b in _BANDS)
        reached += sum(float(rows[c][b]) for c in _DAY_15 for b in _BANDS[:4])
        reached += float(rows[_DAY_9]["业务量"]) - float(rows[_DAY_9]["延误量.1"])
        volume = sum(float(rows[c]["业务量"]) for c in _DAY_18 + _DAY_15 + (_DAY_9,))
        ratio = reached / volume
    except (KeyError, TypeError, ValueError, ZeroDivisionError) as exc:
        raise ValueError("场景十周报数据不完整，算不出 N21（%r）：%s" % (exc, path)) from exc
    if not 0 < ratio <= 1:
        raise ValueError("场景十 N21 超出 0～100%%（%s）：%s" % (ratio, path))
    return ratio


def _set_chart_ref(series: Any, value_ref: str, category_ref: str) -> None:
    # 新建引用而不是改 .f，避免把旧的缓存点带进新图
    series.val = NumDataSource(numRef=NumRef(f=value_ref))
    series.cat = AxDataSource(strRef=StrRef(f=category_ref))


def _update_dept(ws: Any, period: str, previous_period: str, n21: float) -> str:
    last = max(c.column for c in ws[2] if c.value not in (None, ""))
    title = str(ws.cell(2, last).value)
    found = _PERIOD_RE.search(title)
    if not found or found.group(0) != previous_period:
        raise ValueError("底稿最后一期是 %r，不是上一周 %s，拒绝追加" % (title, previous_period))
    label = next_week_label(title)
    new = last + 1
    for row, value in ((2, "%s\n（%s）" % (label, period)), (3, 0.85), (4, n21)):
        ws.cell(row, new, value)._style = copy(ws.cell(row, last)._style)
    chart = ws._charts[0]
    first = re.search(r"\$([A-Z]+)\$", chart.series[0].val.numRef.f).group(1)

    def span(row: int) -> str:
        return "%s!$%s$%d:$%s$%d" % (SHEET_DEPT, first, row, letter(new), row)

    for series, row in zip(chart.series, (3, 4)):
        _set_chart_ref(series, span(row), span(2))
    return label


def _update_p90(ws: Any, stats: Mapping[str, Mapping[str, Any]], previous_period: str) -> None:
    headers = [ws.cell(1, c).value for c in range(2, P90_COLS + 1)]
    if tuple(headers) != METRICS:
        raise ValueError("「%s」表头与预期不符：%s" % (SHEET_P90, headers))
    last = ws.max_row
    while last > P90_LAST and ws.cell(last, 1).value in (None, ""):
        last -= 1
    if ws.cell(last, P90_COLS + 1).value == previous_period:
        raise ValueError("底稿累计区已有 %s，拒绝重复追加" % previous_period)
    styles = [copy(ws.cell(last, c)._style) for c in range(1, P90_COLS + 2)]
    for offset, row in enumerate(range(P90_FIRST, P90_LAST + 1), 1):
        values = [ws.cell(row, c).value for c in range(1, P90_COLS + 1)] + [previous_period]
        for col, value in enumerate(values, 1):
            ws.cell(last + offset, col, value)._style = copy(styles[col - 1])
        current = stats.get(str(values[0]).strip(), {})
        for col, metric in enumerate(METRICS, 2):
            ws.cell(row, col).value = current.get(metric, NO_DATA)


def _update_filter(ws: Any, total: Mapping[str, Any]) -> None:
    """透视表打开时会自动刷新；这里先写好显示值，不刷新时引用它的公式也正确。"""
    if str(ws["B2"].value).strip() != TOTAL:
        raise ValueError("底稿「筛选条件」当前选的是 %r，应为 %s" % (ws["B2"].value, TOTAL))
    for index, metric in enumerate(METRICS, 1):
        if ws.cell(4, index).value != metric:
            raise ValueError("「筛选条件」第 4 行表头与预期不符：%r" % ws.cell(4, index).value)
        ws.cell(4 + index, index).value = total[metric]
    ws._pivots[0].cache.refreshOnLoad = True


def _find_cell(ws: Any, text: str) -> Any:
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == text:
                return cell
    raise ValueError("「%s」里找不到 %s" % (ws.title, text))


def _take(ws: Any, row: int, col: int) -> tuple[Any, Any]:
    """取走单元格的值和样式，原位清空。"""
    cell = ws.cell(row, col)
    result = (cell.value, copy(cell._style))
    cell.value = None
    cell.style = "Normal"
    return result


def _chart_start_label(ws: Any, chart: Any) -> str:
    col, row = re.search(r"\$([A-Z]+)\$(\d+)", chart.series[0].cat.strRef.f).groups()
    return ws.cell(int(row), column_index_from_string(col)).value


def _shift_widths(ws: Any, old: int, new: int) -> None:
    dims = ws.column_dimensions
    widths = {}
    for dim in list(dims.values()):
        for col in range(max(dim.min, old), min(dim.max, old + AUX_WIDTH - 1) + 1):
            widths[col] = dim.width
    for key in [k for k, d in dims.items() if d.min >= old - 1]:
        del dims[key]
    dims[letter(old - 1)] = ColumnDimension(
        ws, index=letter(old - 1), min=old - 1, max=new - 1, width=WEEK_WIDTH, customWidth=True)
    for col, width in widths.items():
        dims[letter(col + new - old)].width = width


def _shift_aux(ws: Any, old: int, new: int) -> None:
    delta = new - old
    merged = [m for m in list(ws.merged_cells.ranges) if m.min_col >= old]
    spans = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in merged]
    for item in merged:
        ws.unmerge_cells(str(item))
    # 周期列表由 _rebuild_periods 重写，这里只搬表头区和列表首行（样式）
    for row in range(1, AUX_FIRST_ROW + 1):
        for col in range(old, old + AUX_WIDTH):
            value, style = _take(ws, row, col)
            ws.cell(row, col + delta, value)._style = style
    for row in range(AUX_FIRST_ROW + 1, ws.max_row + 1):
        for col in (old, old + 1):
            _take(ws, row, col)
    for r1, c1, r2, c2 in spans:
        ws.merge_cells(start_row=r1, end_row=r2, start_column=c1 + delta, end_column=c2 + delta)
    _shift_widths(ws, old, new)


def _move_stage_formats(ws: Any, stage_row: int, stage_col: int, name: str) -> None:
    """环节名称上的条件格式跟着小表走。"""
    kept = ConditionalFormattingList()
    for item in ws.conditional_formatting:
        target = str(item.sqref)
        cells = list(item.sqref.ranges)
        if all(r.min_col == stage_col and r.min_row >= stage_row for r in cells):
            delta = STAGE_TOP - stage_row
            target = " ".join("%s%d:%s%d" % (name, r.min_row + delta, name, r.max_row + delta)
                              for r in cells)
        for rule in item.rules:
            kept.add(target, rule)
    ws.conditional_formatting = kept


def _layout_aux(ws: Any, last_week_col: int) -> tuple[int, str]:
    """给辅助表让位，返回（辅助表首列, 趋势图起始周次）。"""
    trend, stage_chart = ws._charts[0], ws._charts[1]
    start_label = _chart_start_label(ws, trend)
    old = _find_cell(ws, "辅助表").column
    stage = _find_cell(ws, STAGE_TITLE)
    stage_row, stage_col = stage.row, stage.column
    # 新列写在 last+1，与辅助表之间至少留一个空列
    new = old + AUX_SHIFT if last_week_col + 2 >= old else old

    stage_cells = [[_take(ws, stage_row + r, stage_col + c) for c in (0, 1)]
                   for r in range(STAGE_ROWS)]
    if new != old:
        _shift_aux(ws, old, new)

    key = letter(new + 1)
    ws.cell(12, new + 1).value = "=OFFSET($D$12,%s10,0)" % key
    ws.cell(13, new + 1).value = "=%s12" % key
    ws["D17"].value = '=" ❍ "&%s13&"情况分布"' % key

    left = new + STAGE_COL_OFFSET
    for r, pair in enumerate(stage_cells):
        for c, (value, style) in enumerate(pair):
            ws.cell(STAGE_TOP + r, left + c, value)._style = style
    name, value_col = letter(left), letter(left + 1)
    for row, series in enumerate(stage_chart.series, STAGE_TOP + 1):
        _set_chart_ref(series, "%s!$%s$%d" % (SHEET_VIEW, value_col, row),
                       "%s!$%s$%d" % (SHEET_VIEW, value_col, STAGE_TOP))
        series.tx.strRef = StrRef(f="%s!$%s$%d" % (SHEET_VIEW, name, row))
    _move_stage_formats(ws, stage_row, stage_col, name)
    return new, start_label


def _rebuild_periods(ws: Any, aux: int, last_week_col: int, start_label: str) -> None:
    styles = [copy(ws.cell(AUX_FIRST_ROW, aux + c)._style) for c in (0, 1)]
    for row in range(AUX_FIRST_ROW, ws.max_row + 1):
        for col in (aux, aux + 1):
            ws.cell(row, col).value = None
    key, name, end = letter(aux + 1), letter(aux), letter(last_week_col)
    start_row = None
    row = AUX_FIRST_ROW
    for col in range(FIRST_WEEK_COL, last_week_col + 1):
        title = ws.cell(TITLE_ROW, col).value
        if title == start_label:
            start_row = row
        ws.cell(row, aux, title)._style = copy(styles[0])
        ws.cell(row, aux + 1,
                "=VLOOKUP($%s$12,$D$7:$%s$16,MATCH($%s%d,$D$12:$%s$12,0),0)"
                % (key, end, name, row, end))._style = copy(styles[1])
        row += 1
    if start_row is None:
        raise ValueError("趋势图起始周次 %r 不在周数据列中" % start_label)
    _set_chart_ref(
        ws._charts[0].series[0],
        "%s!$%s$%d:$%s$%d" % (SHEET_VIEW, key, start_row, key, row - 1),
        "%s!$%s$%d:$%s$%d" % (SHEET_VIEW, name, start_row, name, row - 1))


def _update_view(ws: Any, total: Mapping[str, Any], dept_label: str) -> str:
    last = FIRST_WEEK_COL - 1
    while _WEEK_RE.match(str(ws.cell(TITLE_ROW, last + 1).value or "")):
        last += 1
    label = next_week_label(ws.cell(TITLE_ROW, last).value)
    if label.split(".", 1)[1] != dept_label:
        raise ValueError("两张表的周次对不上：%s / %s" % (label, dept_label))
    aux, start_label = _layout_aux(ws, last)
    new = last + 1
    values = [label] + [total[m] for m in METRICS[:4]]
    for row, value in enumerate(values, TITLE_ROW):
        ws.cell(row, new, value)._style = copy(ws.cell(row, last)._style)
    _rebuild_periods(ws, aux, new, start_label)
    return label


def _refresh_in_place(path: str, total: Mapping[str, Any]) -> bool:
    """在副本上重算，核对透视表结果一致后才替换；失败保留原文件。"""
    temp = os.path.join(os.path.dirname(path), "_recalc.xlsx")
    shutil.copyfile(path, temp)
    try:
        _com_recalculate(temp)
        book = openpyxl.load_workbook(temp, data_only=True)
        ws = book[SHEET_FILTER]
        actual = [ws.cell(4 + i, i).value for i in range(1, len(METRICS) + 1)]
        book.close()
        expected = [total[m] for m in METRICS]
        if any(not isinstance(a, (int, float)) or abs(a - b) > 1e-6
               for a, b in zip(actual, expected)):
            raise ValueError("透视表刷新后与计算结果不一致：%s / %s" % (actual, expected))
        os.replace(temp, path)
        return True
    except Exception as exc:
        slog.warning("GJ-13 表格重算未完成，保留未重算版本（打开时会自动计算）：%s", exc)
        return False
    finally:
        if os.path.isfile(temp):
            os.remove(temp)


def build_report(base_path: str, output_path: str, stats: Mapping[str, Mapping[str, Any]],
                 n21: float, period: str, previous_period: str) -> dict[str, Any]:
    total = stats[TOTAL]
    empty = [m for m in METRICS if not isinstance(total[m], (int, float))]
    if empty:
        raise ValueError("汇总指标没有数据：%s" % empty)
    book = openpyxl.load_workbook(base_path)
    dept_label = _update_dept(book[SHEET_DEPT], period, previous_period, n21)
    _update_p90(book[SHEET_P90], stats, previous_period)
    _update_filter(book[SHEET_FILTER], total)
    label = _update_view(book[SHEET_VIEW], total, dept_label)
    book.calculation.fullCalcOnLoad = True
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    book.save(output_path)
    return {"label": label, "recalculated": _refresh_in_place(output_path, total)}
