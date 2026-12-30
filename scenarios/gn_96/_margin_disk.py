# -*- coding: utf-8 -*-
"""GN-96-2 落盘目录、文件名、原始表校验与幂等。"""
from __future__ import annotations

import os
import re
import shutil
from typing import TYPE_CHECKING, Any

from sudi_rpa.scenarios.gn_96._disk import (
    is_ready,
    output_root_for_base,
    plan_data_dates,
    report_month_bounds,
    report_month_compact,
    report_month_param,
    report_month_start_for_run,
    report_period_label,
    require_report_month_start,
    state_dir,
)
from sudi_rpa.scenarios.gn_96._margin_const import (
    MARGIN_DIR_NAME,
    MARGIN_FILE_TEMPLATE,
    MARGIN_TABLE_COUNT,
    MARGIN_TABLE_SPECS,
    MarginTableSpec,
)

if TYPE_CHECKING:
    from sudi_rpa.scenarios.gn_96._margin_config import MarginConfig

# 重新导出日期/状态工具，保持与 GN96-1 一致的调用方式
__all__ = [
    "clear_scene_outputs",
    "is_ready",
    "is_valid_table_xlsx",
    "margin_root_for_base",
    "margin_month_dir",
    "missing_tables",
    "plan_data_dates",
    "report_month_bounds",
    "report_month_compact",
    "report_month_param",
    "report_month_start_for_run",
    "report_period_label",
    "require_report_month_start",
    "state_dir",
    "table_alias",
    "table_file_name",
    "table_path",
    "table_paths",
    "tables_complete",
    "validate_table_xlsx",
]


def margin_root_for_base(base: str) -> str:
    """需求落盘目录：``{基础文件夹路径}/RPA/CRM客户明细表/边际贡献客户明细报表``。"""
    return os.path.join(output_root_for_base(base), MARGIN_DIR_NAME)


def table_alias(spec: MarginTableSpec, data_date: str) -> str:
    """离线下载弹窗里指定的文件名（不含 .xlsx 扩展名）。

    例：``边际贡献客户明细报表_单项业务_国内特快专递_202611``。
    平台会在此基础上追加 ``_{userId}_{yyyyMMddHHmmss}.xlsx``。
    """
    return MARGIN_FILE_TEMPLATE.format(
        file_label=spec.file_label,
        yyyymm=report_month_compact(data_date, spec.year_offset),
    )[:-5]


def table_file_name(spec: MarginTableSpec, data_date: str) -> str:
    return table_alias(spec, data_date) + ".xlsx"


def _margin_dir(work_dir: str) -> str:
    return str(work_dir or "").strip()


def margin_month_dir(work_dir: str, data_date: str) -> str:
    """按报告月隔离的业务文件目录：``{work_dir}/{yyyy-MM}``。"""
    return os.path.join(
        _margin_dir(work_dir), report_month_param(data_date)
    )


def table_path(work_dir: str, spec: MarginTableSpec, data_date: str) -> str:
    return os.path.join(
        margin_month_dir(work_dir, data_date),
        table_file_name(spec, data_date),
    )


def table_paths(work_dir: str, data_date: str) -> list[str]:
    return [
        table_path(work_dir, spec, data_date)
        for spec in MARGIN_TABLE_SPECS
    ]


# ---------------------------------------------------------------------------
# 下载结果校验（xlsx）
# ---------------------------------------------------------------------------

def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _norm(value: Any) -> str:
    return re.sub(r"\s+", "", _text(value))


def validate_table_xlsx(
    path: str, spec: MarginTableSpec, data_date: str = ""
) -> list[str]:
    """校验离线下载的原始表：xlsx 可读 + 参数页筛选口径 + 数据页关键表头。

    平台原样导出的工作簿含 ``数据1``（明细）与 ``参数``（查询口径）两个 sheet。
    ``参数`` 页可精确校验机构/产品种类/起止月份，避免下到错误口径的表。
    """
    reasons: list[str] = []
    if spec is None:
        return ["未知原始表：None"]
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        return ["无法读取文件大小：%s" % exc]
    if size < 256:
        return ["文件过小（%d 字节）" % size]

    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001
        return ["无法解析为有效 xlsx：%s" % exc]
    try:
        names = list(wb.sheetnames)
        if "参数" not in names:
            reasons.append("缺少「参数」sheet：%s" % names)
        if "数据1" not in names:
            reasons.append("缺少「数据1」sheet：%s" % names)
        if "参数" in names:
            ws = wb["参数"]
            if hasattr(ws, "reset_dimensions"):
                ws.reset_dimensions()
            rows: list[tuple[Any, ...]] = []
            for index, row in enumerate(ws.iter_rows(values_only=True)):
                rows.append(tuple(row))
                if index >= 3:
                    break
            if len(rows) < 4:
                reasons.append("「参数」sheet 行数不足：%d" % len(rows))
            else:
                if _norm(rows[0][0]) != "机构" or _norm(
                    rows[0][1] if len(rows[0]) > 1 else ""
                ) != _norm("中国"):
                    reasons.append(
                        "机构口径不符：%r" % (rows[0][:2],)
                    )
                if _norm(rows[1][0]) != "产品种类" or _norm(
                    rows[1][1] if len(rows[1]) > 1 else ""
                ) != _norm(spec.product_name):
                    reasons.append(
                        "产品种类不符：期望 %s，实际 %r"
                        % (spec.product_name, rows[1][:2])
                    )
                if data_date:
                    expected_month = report_month_compact(
                        data_date, spec.year_offset
                    )
                    if _norm(rows[2][0]) != "起始时间" or _norm(
                        rows[2][1] if len(rows[2]) > 1 else ""
                    ) != expected_month:
                        reasons.append(
                            "起始时间不符：期望 %s，实际 %r"
                            % (expected_month, rows[2][:2])
                        )
                    if _norm(rows[3][0]) != "结束时间" or _norm(
                        rows[3][1] if len(rows[3]) > 1 else ""
                    ) != expected_month:
                        reasons.append(
                            "结束时间不符：期望 %s，实际 %r"
                            % (expected_month, rows[3][:2])
                        )
        if "数据1" in names:
            ws_data = wb["数据1"]
            if hasattr(ws_data, "reset_dimensions"):
                ws_data.reset_dimensions()
            headers: set[str] = set()
            for index, row in enumerate(
                ws_data.iter_rows(
                    min_row=1, max_row=3, values_only=True
                )
            ):
                for value in row:
                    text = _norm(value)
                    if text:
                        headers.add(text)
                if index >= 2:
                    break
            for token in (
                "客户名称",
                "客户代码",
                "业务收入(不含税)",
                "边际贡献额",
            ):
                if _norm(token) not in headers:
                    reasons.append("数据页缺少关键表头：%s" % token)
    except Exception as exc:  # noqa: BLE001
        reasons.append("读取 xlsx 内容失败：%s" % exc)
    finally:
        try:
            wb.close()
        except Exception:  # noqa: BLE001
            pass

    if data_date:
        try:
            require_report_month_start(data_date)
        except ValueError as exc:
            reasons.append(str(exc))
    return reasons


def is_valid_table_xlsx(
    path: str, spec: MarginTableSpec, data_date: str = ""
) -> bool:
    return not validate_table_xlsx(path, spec, data_date)


def missing_tables(
    work_dir: str, data_date: str
) -> list[MarginTableSpec]:
    missing: list[MarginTableSpec] = []
    for spec in MARGIN_TABLE_SPECS:
        path = table_path(work_dir, spec, data_date)
        if is_valid_table_xlsx(path, spec, data_date):
            continue
        missing.append(spec)
    return missing


def tables_complete(work_dir: str, data_date: str) -> bool:
    if len(MARGIN_TABLE_SPECS) != MARGIN_TABLE_COUNT:
        return False
    return not missing_tables(work_dir, data_date)


# ---------------------------------------------------------------------------
# 幂等 / 手工重做
# ---------------------------------------------------------------------------

def clear_scene_outputs(work_dir: str, data_date: str) -> None:
    """手工指定报告月重做：清该报告月 12 张表、状态标记与发信记录。"""
    for path in table_paths(work_dir, data_date):
        for candidate in (
            path,
            path + ".part",
            path + ".part.xlsx",
            path + ".tmp",
        ):
            if not os.path.isfile(candidate):
                continue
            try:
                os.remove(candidate)
            except OSError:
                pass
    month_folder = margin_month_dir(work_dir, data_date)
    try:
        if os.path.isdir(month_folder) and not os.listdir(month_folder):
            os.rmdir(month_folder)
    except OSError:
        pass
    folder = state_dir(work_dir, data_date)
    if os.path.isdir(folder):
        for name in ("ready.flag", "processed.flag", "downloaded.flag"):
            path = os.path.join(folder, name)
            if os.path.isfile(path):
                try:
                    os.remove(path)
                except OSError:
                    pass
        mail_dir = os.path.join(folder, ".mail_sent")
        if os.path.isdir(mail_dir):
            shutil.rmtree(mail_dir, ignore_errors=True)


def margin_plan_data_dates(
    config: "MarginConfig", *, today=None
) -> list[str]:
    return plan_data_dates(config, today=today)
