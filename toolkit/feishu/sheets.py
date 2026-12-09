# -*- coding: utf-8 -*-
"""飞书电子表格（Sheets）。

对应老代码 ``飞书表格数据获取.py``。除了补齐翻页与错误处理，还把原来依赖 pandas 的
``read_excel_data`` 换成了纯标准库实现（:meth:`FeishuSheets.to_dicts` /
:meth:`FeishuSheets.to_column_map`），这样整个工具包不强制依赖 pandas。
"""
from __future__ import annotations

import logging
import urllib.parse
from typing import Any, Dict, Iterable, List, Optional, Sequence

from ..exc import ConfigError
from .auth import FeishuAuth

__all__ = ["FeishuSheets", "clean_header"]

log = logging.getLogger(__name__)


def clean_header(value: Any, strip_suffix: Sequence[str] = ("（", "(")) -> str:
    """表头清洗：去掉括号及其后的说明，例如「申诉量（件）」->「申诉量」。"""
    text = "" if value is None else str(value)
    text = text.strip()
    for marker in strip_suffix:
        if marker and marker in text:
            text = text.split(marker, 1)[0]
    return text.strip()


class FeishuSheets:
    """电子表格读写。``spreadsheet_token`` 省略时用 ``FeishuConfig.doc_id``。"""

    def __init__(self, config, auth: Optional[FeishuAuth] = None, http=None):
        self.config = config
        self.auth = auth or FeishuAuth(config, http=http)
        self.http = self.auth.http

    # ------------------------------------------------------------------
    def _doc(self, spreadsheet_token: Optional[str]) -> str:
        token = spreadsheet_token or self.config.doc_id
        if not token:
            raise ConfigError("未指定 spreadsheet_token，且 FeishuConfig.doc_id 为空")
        return token

    @staticmethod
    def build_range(sheet_id: str, cell_range: str = "") -> str:
        """拼出 ``sheetId!A1:C2`` 形式的范围；``cell_range`` 为空时只要整表。"""
        if not sheet_id:
            raise ConfigError("build_range 需要 sheet_id")
        return f"{sheet_id}!{cell_range}" if cell_range else sheet_id

    # ------------------------------------------------------------------
    def sheet_list(self, spreadsheet_token: Optional[str] = None) -> List[Dict[str, Any]]:
        """列出工作表（v3 接口，一次返回全部）。"""
        token = self._doc(spreadsheet_token)
        payload = self.auth.call(
            "GET", f"/sheets/v3/spreadsheets/{token}/sheets/query"
        )
        return (payload.get("data") or {}).get("sheets") or []

    def first_sheet_id(self, spreadsheet_token: Optional[str] = None) -> str:
        sheets = self.sheet_list(spreadsheet_token)
        if not sheets:
            raise ConfigError("电子表格里没有任何工作表")
        return sheets[0].get("sheet_id") or ""

    # ------------------------------------------------------------------
    def values_get(
        self,
        sheet_id: str,
        cell_range: str = "",
        spreadsheet_token: Optional[str] = None,
    ) -> List[List[Any]]:
        """读一段区域；返回二维数组（``ToString`` 渲染，日期为格式化字符串）。"""
        token = self._doc(spreadsheet_token)
        full_range = self.build_range(sheet_id, cell_range)
        path = f"/sheets/v2/spreadsheets/{token}/values/{urllib.parse.quote(full_range, safe='!:')}"
        payload = self.auth.call(
            "GET",
            path,
            params={"valueRenderOption": "ToString", "dateTimeRenderOption": "FormattedString"},
        )
        value_range = (payload.get("data") or {}).get("valueRange") or {}
        return value_range.get("values") or []

    def values_set(
        self,
        sheet_id: str,
        cell_range: str,
        values: List[List[Any]],
        spreadsheet_token: Optional[str] = None,
    ) -> bool:
        """覆盖写入。"""
        token = self._doc(spreadsheet_token)
        payload = self.auth.call(
            "PUT",
            f"/sheets/v2/spreadsheets/{token}/values",
            json_body={
                "valueRange": {
                    "range": self.build_range(sheet_id, cell_range),
                    "values": values,
                }
            },
        )
        log.info("电子表格写入 %s 行 -> %s", len(values), cell_range)
        return payload.get("code") == 0

    def values_prepend(
        self,
        sheet_id: str,
        cell_range: str,
        values: List[List[Any]],
        spreadsheet_token: Optional[str] = None,
    ) -> bool:
        """在指定区域「前面」插入数据，原有数据下移。"""
        token = self._doc(spreadsheet_token)
        payload = self.auth.call(
            "POST",
            f"/sheets/v2/spreadsheets/{token}/values_prepend",
            json_body={
                "valueRange": {
                    "range": self.build_range(sheet_id, cell_range),
                    "values": values,
                }
            },
        )
        log.info("电子表格前置插入 %s 行 -> %s", len(values), cell_range)
        return payload.get("code") == 0

    def values_append(
        self,
        sheet_id: str,
        cell_range: str,
        values: List[List[Any]],
        spreadsheet_token: Optional[str] = None,
    ) -> bool:
        """追加到区域末尾，自动找空行。"""
        token = self._doc(spreadsheet_token)
        payload = self.auth.call(
            "POST",
            f"/sheets/v2/spreadsheets/{token}/values_append",
            json_body={
                "valueRange": {
                    "range": self.build_range(sheet_id, cell_range),
                    "values": values,
                }
            },
        )
        log.info("电子表格追加 %s 行 -> %s", len(values), cell_range)
        return payload.get("code") == 0

    # ------------------------------------------------------------------
    def read_table(
        self,
        sheet_id: str = "",
        cell_range: str = "",
        spreadsheet_token: Optional[str] = None,
    ) -> List[List[Any]]:
        """读整表或区域，``sheet_id`` 省略时取第一个工作表。"""
        sid = sheet_id or self.first_sheet_id(spreadsheet_token)
        return self.values_get(sid, cell_range, spreadsheet_token)

    def to_dicts(
        self,
        rows: List[List[Any]],
        header_row: int = 0,
        data_start_row: Optional[int] = None,
        strip_brackets: bool = True,
    ) -> List[Dict[str, Any]]:
        """把二维数组转成「每行一个 dict」。

        :param header_row: 表头所在行下标（0 起）。
        :param data_start_row: 数据起始行下标，默认 ``header_row + 1``。
        """
        if not rows:
            return []
        headers = [
            clean_header(cell) if strip_brackets else str(cell or "").strip()
            for cell in rows[header_row]
        ]
        start = data_start_row if data_start_row is not None else header_row + 1
        records = []
        for row in rows[start:]:
            if not any(str(cell).strip() for cell in row if cell is not None):
                continue
            record = {}
            for index, header in enumerate(headers):
                if not header:
                    continue
                record[header] = row[index] if index < len(row) else None
            records.append(record)
        return records

    def to_column_map(
        self,
        rows: List[List[Any]],
        header_row: int = 1,
        key_column: str = "省份",
        strip_brackets: bool = True,
    ) -> Dict[str, Dict[str, Any]]:
        """生成老 ``res_json.json`` 的结构：``{列名: {主键值: 单元格值}}``。

        老实现是「第 2 行当表头 + 以省份列做 key」，这里参数化后可以复用到别的表。
        """
        if not rows or len(rows) <= header_row:
            return {}
        headers = [
            clean_header(cell) if strip_brackets else str(cell or "").strip()
            for cell in rows[header_row]
        ]
        if key_column not in headers:
            raise ConfigError(f"表头里没有主键列「{key_column}」，现有表头：{headers}")
        key_index = headers.index(key_column)
        result: Dict[str, Dict[str, Any]] = {}
        for row in rows[header_row + 1 :]:
            if key_index >= len(row):
                continue
            key = str(row[key_index] or "").strip()
            if not key:
                continue
            for index, header in enumerate(headers):
                if not header or index == key_index:
                    continue
                result.setdefault(header, {})[key] = row[index] if index < len(row) else None
        return result
