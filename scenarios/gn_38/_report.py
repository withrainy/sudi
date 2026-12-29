# -*- coding: utf-8 -*-
"""GN-38 表5：把表1~表4合并为一个多 sheet 工作簿。

sheet 名取原文件名（去扩展名），内容按原表逐格复制（值 + 样式 + 合并区 +
列宽/行高），不改动数据口径。
"""
from __future__ import annotations

import os
import re
from copy import copy
from typing import Mapping, Sequence

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_38._const import TABLE_SPECS


def _safe_sheet_title(value: str) -> str:
    text = re.sub(r"[\\/*?:\[\]]", "", str(value or "").strip())
    return (text or "Sheet")[:31]


def _copy_worksheet(src_ws, dst_ws) -> None:
    from openpyxl.cell.cell import MergedCell

    for row in src_ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            target = dst_ws.cell(row=cell.row, column=cell.column)
            target.value = cell.value
            if cell.has_style:
                target.font = copy(cell.font)
                target.fill = copy(cell.fill)
                target.border = copy(cell.border)
                target.alignment = copy(cell.alignment)
                target.protection = copy(cell.protection)
                target.number_format = cell.number_format
    for merged in src_ws.merged_cells.ranges:
        try:
            dst_ws.merge_cells(str(merged))
        except Exception:  # noqa: BLE001
            continue
    for key, dim in src_ws.column_dimensions.items():
        try:
            target_dim = dst_ws.column_dimensions[key]
            target_dim.width = dim.width
            target_dim.hidden = dim.hidden
            target_dim.bestFit = dim.bestFit
            target_dim.customWidth = dim.customWidth
        except Exception:  # noqa: BLE001
            continue
    for key, dim in src_ws.row_dimensions.items():
        try:
            target_dim = dst_ws.row_dimensions[key]
            target_dim.height = dim.height
            target_dim.hidden = dim.hidden
        except Exception:  # noqa: BLE001
            continue
    try:
        dst_ws.freeze_panes = src_ws.freeze_panes
    except Exception:  # noqa: BLE001
        pass
    try:
        dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
    except Exception:  # noqa: BLE001
        pass


def build_merged_workbook(
    raw_paths: Mapping[str, str] | Sequence[str],
    output_path: str,
) -> dict[str, object]:
    """合并四张原始表为一张工作簿，返回 sheet 名与输出路径。"""
    from openpyxl import Workbook, load_workbook

    if isinstance(raw_paths, Mapping):
        paths = [
            str(raw_paths.get(spec.key) or "") for spec in TABLE_SPECS
        ]
    else:
        paths = [str(item or "") for item in raw_paths]
    if len(paths) != len(TABLE_SPECS):
        raise ValueError(
            "GN-38 表5 需要 %d 张原始表，实际 %d 张"
            % (len(TABLE_SPECS), len(paths))
        )
    for spec, path in zip(TABLE_SPECS, paths):
        if not path or not os.path.isfile(path):
            raise FileNotFoundError(
                "GN-38 表5 缺少原始表 %s：%s" % (spec.label, path)
            )

    wb = Workbook()
    wb.remove(wb.active)
    sheet_names: list[str] = []
    used: set[str] = set()
    for path in paths:
        stem = os.path.splitext(os.path.basename(path))[0]
        title = _safe_sheet_title(stem)
        base_title = title
        suffix = 2
        while title in used:
            title = _safe_sheet_title("%s_%d" % (base_title[:28], suffix))
            suffix += 1
        used.add(title)
        source = load_workbook(path, data_only=False)
        try:
            sheets = source.worksheets
            if not sheets:
                raise ValueError("原始表没有 worksheet：%s" % path)
            if len(sheets) > 1:
                slog.info(
                    "GN-38 原始表有 %d 个 sheet，取第一个：%s",
                    len(sheets),
                    path,
                )
            dst_ws = wb.create_sheet(title=title)
            _copy_worksheet(sheets[0], dst_ws)
        finally:
            source.close()
        sheet_names.append(title)

    parent = os.path.dirname(output_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    staged = output_path + ".part"
    try:
        wb.save(staged)
        wb.close()
        os.replace(staged, output_path)
    except Exception:
        try:
            wb.close()
        except Exception:  # noqa: BLE001
            pass
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    slog.info(
        "GN-38 表5 合并文件已生成：%s sheets=%s",
        output_path,
        sheet_names,
    )
    return {"output_path": output_path, "sheet_names": sheet_names}
