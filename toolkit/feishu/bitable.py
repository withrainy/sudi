# -*- coding: utf-8 -*-
"""飞书多维表格（Bitable）。

对应老代码 ``飞书接口操作.py``，修掉了两个会**悄悄写错数据**的问题：

1. ``get_records`` 原来只有 ``page_size=200`` 且不翻页 —— 表超过 200 行后，
   已存在的记录会被当成新记录 ``batch_create``，产生重复行。这里全部接口都走
   ``page_token`` 翻页，直到 ``has_more == false``。
2. 主键取值原来写死 ``fields[primary][0]["text"]`` —— 主键单元格为空时 ``IndexError``，
   主键是数字/公式/多选时取不到。这里用 :func:`cell_text` 统一归一化成字符串。

对外主入口是 :meth:`FeishuBitable.upsert`：按主键「有则更新、无则新增」。
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, Iterator, List, Optional, Sequence

from ..exc import ConfigError
from .auth import FeishuAuth

__all__ = ["FeishuBitable", "UpsertResult", "cell_text", "FIELD_TYPE_TEXT"]

log = logging.getLogger(__name__)

#: 飞书多维表格字段类型：1=多行文本
FIELD_TYPE_TEXT = 1

DEFAULT_PAGE_SIZE = 100
MAX_BATCH_SIZE = 500


def cell_text(value: Any) -> str:
    """把多维表格的单元格值归一化成字符串，用于拼主键。

    兼容：字符串、数字、布尔、``[{"text": "x", "type": "text"}]``（文本/公式/引用）、
    ``[{"name": "x"}]``（多选/人员）、``{"text": "x"}``、``None``。
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, str):
        return value
    if isinstance(value, (int,)):
        return str(value)
    if isinstance(value, float):
        # 飞书数字字段常返回 1.0，主键比对要还原成 "1"
        if value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, dict):
        for key in ("text", "name", "value", "link"):
            if key in value:
                return cell_text(value[key])
        return ""
    if isinstance(value, (list, tuple)):
        parts = [cell_text(item) for item in value]
        return "".join(part for part in parts if part)
    return str(value)


@dataclass
class UpsertResult:
    """``upsert`` 的结果统计。"""

    total: int = 0
    created: List[str] = field(default_factory=list)
    updated: List[str] = field(default_factory=list)
    failed: List[Dict[str, Any]] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    @property
    def created_count(self) -> int:
        return len(self.created)

    @property
    def updated_count(self) -> int:
        return len(self.updated)

    @property
    def failed_count(self) -> int:
        return len(self.failed)

    @property
    def ok(self) -> bool:
        return not self.failed

    def summary(self) -> str:
        return (
            f"共 {self.total} 条：新增 {self.created_count}、更新 {self.updated_count}、"
            f"失败 {self.failed_count}"
        )

    def __str__(self) -> str:  # pragma: no cover - 便于日志打印
        return self.summary()


class FeishuBitable:
    """多维表格读写。``app_token`` / ``table_id`` 省略时用配置里的默认值。"""

    def __init__(self, config, auth: Optional[FeishuAuth] = None, http=None):
        self.config = config
        self.auth = auth or FeishuAuth(config, http=http)
        self.http = self.auth.http

    # ------------------------------------------------------------------
    def _app(self, app_token: Optional[str]) -> str:
        token = app_token or self.config.doc_id
        if not token:
            raise ConfigError("未指定 app_token，且 FeishuConfig.doc_id 为空")
        return token

    def _table(self, table_id: Optional[str]) -> str:
        table = table_id or self.config.sheet_id
        if not table:
            raise ConfigError("未指定 table_id，且 FeishuConfig.sheet_id 为空")
        return table

    # ---------------- 数据表 ----------------
    def iter_tables(self, app_token: Optional[str] = None, page_size: int = DEFAULT_PAGE_SIZE):
        token = self._app(app_token)
        page_token = ""
        while True:
            params: Dict[str, Any] = {"page_size": page_size}
            if page_token:
                params["page_token"] = page_token
            payload = self.auth.call(
                "GET", f"/bitable/v1/apps/{token}/tables", params=params
            )
            data = payload.get("data") or {}
            for item in data.get("items") or []:
                yield item
            page_token = data.get("page_token") or ""
            if not data.get("has_more") or not page_token:
                return

    def tables(self, app_token: Optional[str] = None) -> List[Dict[str, Any]]:
        return list(self.iter_tables(app_token))

    def create_table(
        self,
        name: str,
        app_token: Optional[str] = None,
        default_view_name: str = "",
        fields: Optional[Sequence[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        token = self._app(app_token)
        table: Dict[str, Any] = {"name": name}
        if default_view_name:
            table["default_view_name"] = default_view_name
        if fields:
            table["fields"] = list(fields)
        payload = self.auth.call(
            "POST", f"/bitable/v1/apps/{token}/tables", json_body={"table": table}
        )
        return payload.get("data") or {}

    def create_app(
        self,
        name: str,
        folder_token: str = "",
    ) -> Dict[str, Any]:
        """在云空间新建一个多维表格，返回 ``app_token`` / ``default_table_id`` 等。"""
        body: Dict[str, Any] = {"name": name}
        folder = folder_token or self.config.folder_token
        if folder:
            body["folder_token"] = folder
        payload = self.auth.call("POST", "/bitable/v1/apps", json_body=body)
        app = (payload.get("data") or {}).get("app") or {}
        log.info("已新建多维表格：%s -> %s", name, app.get("app_token"))
        return app

    # ---------------- 字段 ----------------
    def iter_fields(
        self,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        page_size: int = DEFAULT_PAGE_SIZE,
    ):
        token = self._app(app_token)
        table = self._table(table_id)
        page_token = ""
        while True:
            params: Dict[str, Any] = {"page_size": page_size}
            if page_token:
                params["page_token"] = page_token
            payload = self.auth.call(
                "GET", f"/bitable/v1/apps/{token}/tables/{table}/fields", params=params
            )
            data = payload.get("data") or {}
            for item in data.get("items") or []:
                yield item
            page_token = data.get("page_token") or ""
            if not data.get("has_more") or not page_token:
                return

    def fields(self, app_token: Optional[str] = None, table_id: Optional[str] = None):
        return list(self.iter_fields(app_token, table_id))

    def field_names(self, app_token: Optional[str] = None, table_id: Optional[str] = None):
        return [item.get("field_name") for item in self.fields(app_token, table_id)]

    def add_field(
        self,
        field_name: str,
        field_type: int = FIELD_TYPE_TEXT,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        property_: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        token = self._app(app_token)
        table = self._table(table_id)
        body: Dict[str, Any] = {"field_name": field_name, "type": field_type}
        if property_:
            body["property"] = property_
        payload = self.auth.call(
            "POST", f"/bitable/v1/apps/{token}/tables/{table}/fields", json_body=body
        )
        log.info("多维表格新增字段：%s", field_name)
        return payload.get("data") or {}

    def ensure_fields(
        self,
        names: Iterable[str],
        field_type: int = FIELD_TYPE_TEXT,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
    ) -> List[str]:
        """确保这些字段存在，返回本次新建的字段名列表。"""
        existing = set(self.field_names(app_token, table_id))
        created = []
        for name in names:
            if name in existing:
                continue
            self.add_field(name, field_type, app_token, table_id)
            existing.add(name)
            created.append(name)
        return created

    # ---------------- 记录 ----------------
    def iter_records(
        self,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        page_size: int = DEFAULT_PAGE_SIZE,
        view_id: str = "",
        max_records: Optional[int] = None,
    ) -> Iterator[Dict[str, Any]]:
        """逐页迭代全部记录（自动翻页）。"""
        token = self._app(app_token)
        table = self._table(table_id)
        page_token = ""
        count = 0
        while True:
            params: Dict[str, Any] = {"page_size": page_size}
            if page_token:
                params["page_token"] = page_token
            if view_id:
                params["view_id"] = view_id
            payload = self.auth.call(
                "GET",
                f"/bitable/v1/apps/{token}/tables/{table}/records",
                params=params,
            )
            data = payload.get("data") or {}
            for item in data.get("items") or []:
                yield item
                count += 1
                if max_records is not None and count >= max_records:
                    return
            page_token = data.get("page_token") or ""
            if not data.get("has_more") or not page_token:
                return

    def records(self, app_token: Optional[str] = None, table_id: Optional[str] = None, **kwargs):
        return list(self.iter_records(app_token, table_id, **kwargs))

    def search_records(
        self,
        filter_: Optional[Dict[str, Any]] = None,
        field_names: Optional[Sequence[str]] = None,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        page_size: int = 200,
    ) -> List[Dict[str, Any]]:
        """带条件的记录查询（``filter_`` 按飞书 search 接口的结构传）。"""
        token = self._app(app_token)
        table = self._table(table_id)
        body: Dict[str, Any] = {}
        if filter_:
            body["filter"] = filter_
        if field_names:
            body["field_names"] = list(field_names)
        results: List[Dict[str, Any]] = []
        page_token = ""
        while True:
            params: Dict[str, Any] = {"page_size": page_size}
            if page_token:
                params["page_token"] = page_token
            payload = self.auth.call(
                "POST",
                f"/bitable/v1/apps/{token}/tables/{table}/records/search",
                params=params,
                json_body=body,
            )
            data = payload.get("data") or {}
            results.extend(data.get("items") or [])
            page_token = data.get("page_token") or ""
            if not data.get("has_more") or not page_token:
                return results

    def create_records(
        self,
        records: Sequence[Dict[str, Any]],
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        chunk_size: int = MAX_BATCH_SIZE,
    ) -> List[Dict[str, Any]]:
        """批量新增，自动按 ``chunk_size`` 分批。"""
        token = self._app(app_token)
        table = self._table(table_id)
        created: List[Dict[str, Any]] = []
        for chunk in _chunks(list(records), chunk_size):
            payload = self.auth.call(
                "POST",
                f"/bitable/v1/apps/{token}/tables/{table}/records/batch_create",
                json_body={"records": [{"fields": _fields_of(r)} for r in chunk]},
            )
            created.extend((payload.get("data") or {}).get("records") or [])
        return created

    def update_records(
        self,
        records: Sequence[Dict[str, Any]],
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        chunk_size: int = MAX_BATCH_SIZE,
    ) -> List[Dict[str, Any]]:
        """批量更新，``records`` 每项需含 ``record_id`` 与 ``fields``。"""
        token = self._app(app_token)
        table = self._table(table_id)
        updated: List[Dict[str, Any]] = []
        for chunk in _chunks(list(records), chunk_size):
            body = [
                {"record_id": item["record_id"], "fields": _fields_of(item)} for item in chunk
            ]
            payload = self.auth.call(
                "POST",
                f"/bitable/v1/apps/{token}/tables/{table}/records/batch_update",
                json_body={"records": body},
            )
            updated.extend((payload.get("data") or {}).get("records") or [])
        return updated

    def delete_records(
        self,
        record_ids: Sequence[str],
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        chunk_size: int = MAX_BATCH_SIZE,
    ) -> None:
        token = self._app(app_token)
        table = self._table(table_id)
        for chunk in _chunks(list(record_ids), chunk_size):
            self.auth.call(
                "POST",
                f"/bitable/v1/apps/{token}/tables/{table}/records/batch_delete",
                json_body={"records": chunk},
            )

    # ---------------- 核心：按主键 upsert ----------------
    def upsert(
        self,
        records: Sequence[Dict[str, Any]],
        primary_field: str,
        app_token: Optional[str] = None,
        table_id: Optional[str] = None,
        create_missing_fields: bool = True,
        field_type: int = FIELD_TYPE_TEXT,
        chunk_size: int = MAX_BATCH_SIZE,
    ) -> UpsertResult:
        """按 ``primary_field`` 做「有则更新、无则新增」。

        :param records: 记录列表；每项可以是 ``{"fields": {...}}`` 或直接是字段字典。
        :param primary_field: 主键字段名，必须在每条记录里出现且非空。
        :param create_missing_fields: 记录里出现但表里没有的字段，是否自动建（文本类型）。
        :returns: :class:`UpsertResult`
        """
        result = UpsertResult(total=len(records))
        if not records:
            return result
        if not primary_field:
            raise ConfigError("upsert 必须指定 primary_field（主键字段名）")

        token = self._app(app_token)
        table = self._table(table_id)

        # 1) 自动补字段
        all_names: List[str] = []
        for item in records:
            for name in _fields_of(item):
                if name not in all_names:
                    all_names.append(name)
        if primary_field not in all_names:
            raise ConfigError(f"记录里没有主键字段「{primary_field}」，无法 upsert")
        if create_missing_fields:
            added = self.ensure_fields(all_names, field_type, token, table)
            if added:
                log.info("多维表格自动新增字段：%s", "、".join(added))

        # 2) 拉全表主键映射（关键：这里会翻完所有页）
        index: Dict[str, str] = {}
        for row in self.iter_records(token, table):
            key = cell_text((row.get("fields") or {}).get(primary_field))
            if not key:
                continue
            record_id = row.get("record_id")
            if not record_id:
                continue
            if key in index:
                result.warnings.append(f"主键「{key}」在表中重复，取最后一条 {record_id}")
            index[key] = record_id
        log.info("多维表格现有 %s 条记录，主键索引 %s 个", len(index), len(index))

        # 3) 分类
        to_create: List[Dict[str, Any]] = []
        to_update: List[Dict[str, Any]] = []
        for position, item in enumerate(records):
            fields = _fields_of(item)
            key = cell_text(fields.get(primary_field))
            if not key:
                result.failed.append(
                    {"index": position, "reason": f"主键「{primary_field}」为空", "fields": fields}
                )
                continue
            record_id = index.get(key)
            if record_id:
                body = dict(fields)
                body.setdefault(primary_field, fields.get(primary_field))
                to_update.append({"record_id": record_id, "fields": body})
                result.updated.append(key)
            else:
                to_create.append({"fields": fields})
                result.created.append(key)

        # 4) 分批写回
        if to_create:
            try:
                self.create_records(to_create, token, table, chunk_size)
            except Exception as exc:
                log.error("新增记录失败：%s", exc)
                result.failed.extend(
                    {"index": -1, "reason": f"batch_create 失败：{exc}", "fields": item["fields"]}
                    for item in to_create
                )
                result.created = [
                    key
                    for key in result.created
                    if key not in {cell_text(i["fields"].get(primary_field)) for i in to_create}
                ]
        if to_update:
            try:
                self.update_records(to_update, token, table, chunk_size)
            except Exception as exc:
                log.error("更新记录失败：%s", exc)
                result.failed.extend(
                    {"index": -1, "reason": f"batch_update 失败：{exc}", "fields": item["fields"]}
                    for item in to_update
                )
                result.updated = [
                    key
                    for key in result.updated
                    if key not in {cell_text(i["fields"].get(primary_field)) for i in to_update}
                ]

        log.info("多维表格 upsert 完成：%s", result.summary())
        return result

    # ---------------- 文件 ----------------
    def list_files(self, folder_token: str = "", name: Optional[str] = None):
        """列出云空间文件夹下的文件（自动翻页）。"""
        from .drive import FeishuDrive

        return FeishuDrive(self.config, auth=self.auth, http=self.http).list_files(
            folder_token, name=name
        )


# ----------------------------------------------------------------------
def _fields_of(item: Dict[str, Any]) -> Dict[str, Any]:
    """兼容 ``{"fields": {...}}`` 与裸字段字典两种写法。"""
    if isinstance(item, dict) and isinstance(item.get("fields"), dict):
        return dict(item["fields"])
    return dict(item or {})


def _chunks(items: List[Any], size: int) -> Iterator[List[Any]]:
    size = max(1, int(size))
    for index in range(0, len(items), size):
        yield items[index : index + size]
