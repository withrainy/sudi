# -*- coding: utf-8 -*-
"""GN-100 结果 Excel 数据区域转 PNG（外网飞书发送用）。

参考本地脚本 ``TextToPng_NoRemark.py``：
  WPS/Excel COM 打开结果表 → 选中数据区域 Copy 到剪贴板 →
  从剪贴板 CF_DIB 读取图片 → 保存 PNG。

数据区域与模板标题合并范围一致：
  特快表 C4:V38、快包表 C4:Q38（不含隐藏的 B/W:Z 列与右侧注意事项）。
"""
from __future__ import annotations

import io
import os
import time

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_100._const import (
    LAST_DAY_ROW,
    TITLE_CELL,
)

_SHEET_PROGIDS = (
    "ket.Application",   # WPS 表格（录制脚本使用）
    "KET.Application",
    "Excel.Application",
    "et.Application",
    "ET.Application",
)


def result_sheet_and_range(xlsx_path: str) -> tuple[str, str]:
    """按模板标题合并范围确定数据区域：特快 C4:V38、快包 C4:Q38。"""
    wb = load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb.active or wb.worksheets[0]
        if ws is None:
            raise ValueError("结果表无工作表：%s" % xlsx_path)
        sheet_name = ws.title
        title = str(ws[TITLE_CELL].value or "")
        end_col = 0
        for merged in ws.merged_cells.ranges:
            if merged.min_row == 4 and merged.min_col == 3:
                end_col = merged.max_col
                break
        if not end_col:
            end_col = 17 if "快包" in title else 22
        cell_range = "C4:%s%d" % (
            get_column_letter(end_col),
            LAST_DAY_ROW,
        )
        return sheet_name, cell_range
    finally:
        wb.close()


def _clear_clipboard() -> None:
    try:
        import win32clipboard  # type: ignore

        win32clipboard.OpenClipboard()
        try:
            win32clipboard.EmptyClipboard()
        finally:
            win32clipboard.CloseClipboard()
    except Exception:
        pass


def _save_clipboard_image(png_path: str, *, timeout: float = 10.0) -> str:
    """从剪贴板 CF_DIB 取图并保存 PNG，等待剪贴板写入完成。"""
    try:
        import win32clipboard  # type: ignore
        from PIL import Image  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "缺少 win32clipboard/Pillow，无法读取剪贴板图片：%s" % exc
        ) from exc
    deadline = time.time() + max(float(timeout), 0.1)
    last_err = ""
    while time.time() < deadline:
        opened = False
        try:
            win32clipboard.OpenClipboard()
            opened = True
            if win32clipboard.IsClipboardFormatAvailable(
                win32clipboard.CF_DIB
            ):
                dib = win32clipboard.GetClipboardData(win32clipboard.CF_DIB)
                image = Image.open(io.BytesIO(dib))
                os.makedirs(os.path.dirname(png_path) or ".", exist_ok=True)
                image.save(png_path, format="PNG")
                return png_path
        except Exception as exc:  # noqa: BLE001
            last_err = str(exc)
        finally:
            if opened:
                try:
                    win32clipboard.CloseClipboard()
                except Exception:
                    pass
        time.sleep(0.2)
    if last_err:
        raise RuntimeError(
            "读取剪贴板图片失败（%s），最后错误：%s" % (png_path, last_err)
        )
    raise RuntimeError("剪贴板中没有图片，未生成：%s" % png_path)


def _dispatch_sheet_app():
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "缺少 win32com/pythoncom，无法调用 WPS/Excel 导出图片：%s" % exc
        ) from exc
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    errors = []
    for prog_id in _SHEET_PROGIDS:
        for factory_name in ("Dispatch", "DispatchEx"):
            factory = getattr(win32com.client, factory_name, None)
            if factory is None:
                continue
            try:
                app = factory(prog_id)
                slog.info("GN-100 已启动表格 COM：%s via %s", prog_id, factory_name)
                return app
            except Exception as exc:  # noqa: BLE001
                errors.append("%s/%s -> %s" % (prog_id, factory_name, exc))
    raise RuntimeError(
        "无法启动 WPS/Excel 表格 COM：%s" % " | ".join(errors[:8])
    )


def xlsx_data_area_to_png(
    xlsx_path: str,
    *,
    png_path: str = "",
    sheet_name: str = "",
    cell_range: str = "",
) -> str:
    """结果 Excel 数据区域 → PNG，返回 PNG 路径。"""
    if not xlsx_path or not os.path.isfile(xlsx_path):
        raise FileNotFoundError("GN-100 结果 Excel 不存在：%s" % xlsx_path)
    if not sheet_name or not cell_range:
        detected_sheet, detected_range = result_sheet_and_range(xlsx_path)
        sheet_name = sheet_name or detected_sheet
        cell_range = cell_range or detected_range
    target = (png_path or "").strip() or (
        os.path.splitext(xlsx_path)[0] + ".png"
    )
    app = _dispatch_sheet_app()
    try:
        try:
            app.Visible = False
        except Exception:
            pass
        try:
            app.DisplayAlerts = False
        except Exception:
            pass
        workbook = app.Workbooks.Open(os.path.abspath(xlsx_path))
        try:
            worksheet = workbook.Worksheets(sheet_name)
            cell_range_obj = worksheet.Range(cell_range)
            _clear_clipboard()
            cell_range_obj.Select()
            cell_range_obj.Copy()
            _save_clipboard_image(target)
        finally:
            try:
                workbook.Close(False)
            except Exception:
                pass
    finally:
        try:
            app.Quit()
        except Exception:
            pass
    if not os.path.isfile(target) or os.path.getsize(target) <= 0:
        raise RuntimeError("GN-100 数据区域转图片失败：%s" % target)
    slog.info(
        "GN-100 数据区域转图片成功：%s sheet=%s range=%s",
        target,
        sheet_name,
        cell_range,
    )
    return target
