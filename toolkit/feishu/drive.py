# -*- coding: utf-8 -*-
"""飞书云文档：上传导入 / 导出下载 / 权限 / 本地记录表。

对应老代码 ``FeiShuSheetAPI.py``。改进点：

* 轮询等待改成**截止时间**控制（老代码固定 2s × 30 次），并区分「失败」与「超时」；
* 老代码把 ``job_status > 2`` 当失败，实际 ``2`` 就是失败码，这里 ``>= 2`` 即失败；
* 新增 :class:`DocumentRecordStore` 承接老代码里散落在 ``doc_records.json`` 的读写。
"""
from __future__ import annotations

import datetime
import json
import logging
import os
import time
from typing import Any, Dict, List, Optional

from ..exc import ConfigError
from .auth import FeishuAuth

__all__ = ["FeishuDrive", "DocumentRecordStore"]

log = logging.getLogger(__name__)

IMPORT_DONE = 0
IMPORT_PROCESSING = 1
IMPORT_FAILED = 2


class FeishuDrive:
    """云空间 / 云文档操作。"""

    def __init__(self, config, auth: Optional[FeishuAuth] = None, http=None):
        self.config = config
        self.auth = auth or FeishuAuth(config, http=http)
        self.http = self.auth.http

    # ------------------------------------------------------------------
    # 文件列表
    # ------------------------------------------------------------------
    def list_files(
        self,
        folder_token: str = "",
        name: Optional[str] = None,
        page_size: int = 200,
    ) -> List[Dict[str, Any]]:
        """列出文件夹下的文件；``name`` 非空时做精确名过滤。"""
        token = folder_token if folder_token is not None else self.config.folder_token
        results: List[Dict[str, Any]] = []
        page_token = ""
        while True:
            params: Dict[str, Any] = {
                "direction": "DESC",
                "order_by": "EditedTime",
                "page_size": page_size,
            }
            if token:
                params["folder_token"] = token
            if page_token:
                params["page_token"] = page_token
            payload = self.auth.call("GET", "/drive/v1/files", params=params)
            data = payload.get("data") or {}
            for item in data.get("files") or []:
                if name is None or item.get("name") == name:
                    results.append(item)
            page_token = data.get("next_page_token") or ""
            if not data.get("has_more") or not page_token:
                return results

    def find_file(self, name: str, folder_token: str = "") -> Optional[Dict[str, Any]]:
        files = self.list_files(folder_token, name=name)
        return files[0] if files else None

    # ------------------------------------------------------------------
    # 导入：本地 Excel -> 飞书在线表格
    # ------------------------------------------------------------------
    def upload_media(
        self,
        file_path: str,
        obj_type: str = "sheet",
        file_extension: str = "",
        parent_type: str = "ccm_import_open",
    ) -> str:
        """上传导入素材，返回 ``file_token``。"""
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"待上传文件不存在：{file_path}")
        extension = (file_extension or os.path.splitext(file_path)[1]).lstrip(".").lower()
        if not extension:
            raise ConfigError(f"无法识别文件扩展名：{file_path}")
        filename, content, content_type = self.http.read_file(file_path)
        payload = self.auth.call(
            "POST",
            "/drive/v1/medias/upload_all",
            data={
                "file_name": filename,
                "parent_type": parent_type,
                "parent_node": "",
                "size": str(len(content)),
                "extra": json.dumps(
                    {"obj_type": obj_type, "file_extension": extension}, ensure_ascii=False
                ),
            },
            files={"file": (filename, content, content_type)},
        )
        file_token = ((payload.get("data") or {}).get("file_token")) or ""
        if not file_token:
            raise RuntimeError(f"上传素材未返回 file_token：{payload}")
        log.info("导入素材已上传：%s -> %s", filename, file_token)
        return file_token

    def create_import_task(
        self,
        file_token: str,
        file_extension: str,
        import_type: str = "sheet",
        file_name: str = "",
        folder_token: str = "",
    ) -> str:
        body: Dict[str, Any] = {
            "file_extension": file_extension,
            "file_token": file_token,
            "type": import_type,
            "file_name": file_name,
            "point": {"mount_type": 1, "mount_key": folder_token or self.config.folder_token},
        }
        payload = self.auth.call("POST", "/drive/v1/import_tasks", json_body=body)
        ticket = ((payload.get("data") or {}).get("ticket")) or ""
        if not ticket:
            raise RuntimeError(f"创建导入任务未返回 ticket：{payload}")
        return ticket

    def get_import_result(self, ticket: str) -> Dict[str, Any]:
        payload = self.auth.call("GET", f"/drive/v1/import_tasks/{ticket}")
        return (payload.get("data") or {}).get("result") or {}

    def import_to_online(
        self,
        file_path: str,
        import_type: str = "sheet",
        file_name: str = "",
        folder_token: str = "",
        poll_interval: float = 1.0,
        timeout: float = 180.0,
    ) -> Dict[str, Any]:
        """把本地 Excel/CSV 导入成飞书在线文档，返回含 ``token`` / ``url`` 的结果。"""
        extension = os.path.splitext(file_path)[1].lstrip(".").lower()
        file_token = self.upload_media(file_path, import_type, extension)
        ticket = self.create_import_task(
            file_token,
            extension,
            import_type,
            file_name or os.path.basename(file_path),
            folder_token,
        )
        log.info("导入任务已创建：%s", ticket)
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            result = self.get_import_result(ticket)
            status = result.get("job_status")
            if status == IMPORT_DONE:
                log.info("导入完成：%s", result.get("url"))
                return result
            if isinstance(status, int) and status >= IMPORT_FAILED:
                raise RuntimeError(
                    f"导入失败：{result.get('job_error_msg') or result}"
                )
            time.sleep(poll_interval)
        raise TimeoutError(f"导入超时（{timeout}s），ticket={ticket}")

    # ------------------------------------------------------------------
    # 导出：飞书在线表格 -> 本地文件
    # ------------------------------------------------------------------
    def create_export_task(
        self,
        doc_token: str,
        doc_type: str = "sheet",
        file_extension: str = "xlsx",
        sub_id: str = "",
    ) -> str:
        body: Dict[str, Any] = {
            "file_extension": file_extension,
            "token": doc_token,
            "type": doc_type,
        }
        if sub_id:
            body["sub_id"] = sub_id
        payload = self.auth.call("POST", "/drive/v1/export_tasks", json_body=body)
        ticket = ((payload.get("data") or {}).get("ticket")) or ""
        if not ticket:
            raise RuntimeError(f"创建导出任务未返回 ticket：{payload}")
        return ticket

    def get_export_result(self, ticket: str, doc_token: str) -> Dict[str, Any]:
        payload = self.auth.call(
            "GET", f"/drive/v1/export_tasks/{ticket}", params={"token": doc_token}
        )
        return (payload.get("data") or {}).get("result") or {}

    def download_export(self, file_token: str, save_path: str) -> str:
        content = self.http.download(
            f"/drive/v1/export_tasks/file/{file_token}/download", token=self.auth.token()
        )
        parent = os.path.dirname(os.path.abspath(save_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(save_path, "wb") as handle:
            handle.write(content)
        log.info("导出文件已保存：%s", save_path)
        return save_path

    def export_to_local(
        self,
        doc_token: str,
        save_path: str,
        doc_type: str = "sheet",
        file_extension: str = "xlsx",
        sub_id: str = "",
        poll_interval: float = 1.0,
        timeout: float = 180.0,
    ) -> str:
        """把飞书在线文档导出成 Excel 并保存到本地，返回路径。"""
        ticket = self.create_export_task(doc_token, doc_type, file_extension, sub_id)
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            result = self.get_export_result(ticket, doc_token)
            status = result.get("job_status")
            if status == IMPORT_DONE:
                return self.download_export(result.get("file_token") or "", save_path)
            if isinstance(status, int) and status >= IMPORT_FAILED:
                raise RuntimeError(f"导出失败：{result.get('job_error_msg') or result}")
            time.sleep(poll_interval)
        raise TimeoutError(f"导出超时（{timeout}s），ticket={ticket}")

    # ------------------------------------------------------------------
    # 权限
    # ------------------------------------------------------------------
    def add_permission(
        self,
        doc_token: str,
        member_id: str,
        member_type: str = "openid",
        doc_type: str = "sheet",
        perm: str = "view",
        need_notification: bool = False,
    ) -> bool:
        """给云文档加协作者。``perm`` ∈ ``view`` / ``edit`` / ``full_access``。"""
        if perm not in ("view", "edit", "full_access"):
            raise ConfigError(f"perm 只能是 view/edit/full_access，当前 {perm!r}")
        self.auth.call(
            "POST",
            f"/drive/v1/permissions/{doc_token}/members",
            params={"type": doc_type, "need_notification": str(need_notification).lower()},
            json_body={"member_type": member_type, "member_id": member_id, "perm": perm},
        )
        log.info("已添加协作者 %s（%s）", member_id, perm)
        return True


# ----------------------------------------------------------------------
class DocumentRecordStore:
    """``doc_records.json`` 的读写封装。

    老代码把「本地文件 -> 飞书文档 token/链接 -> 导出后的新文件」记在一个 JSON 里，
    以 ``日期`` 去重覆盖。这里把路径和键名参数化，不再写死相对路径。
    """

    def __init__(self, path: str = "doc_records.json", key_field: str = "日期"):
        self.path = path
        self.key_field = key_field

    # ------------------------------------------------------------------
    def load(self) -> List[Dict[str, Any]]:
        if not os.path.exists(self.path):
            return []
        try:
            with open(self.path, "r", encoding="utf-8") as handle:
                data = json.load(handle)
            return data if isinstance(data, list) else []
        except (OSError, ValueError) as exc:
            log.warning("读取 %s 失败，按空表处理：%s", self.path, exc)
            return []

    def save(self, records: List[Dict[str, Any]]) -> None:
        parent = os.path.dirname(os.path.abspath(self.path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(self.path, "w", encoding="utf-8") as handle:
            json.dump(records, handle, ensure_ascii=False, indent=2)

    def get(self, key: str) -> Optional[Dict[str, Any]]:
        for item in self.load():
            if str(item.get(self.key_field)) == str(key):
                return item
        return None

    def put(self, record: Dict[str, Any]) -> Dict[str, Any]:
        """按 ``key_field`` 覆盖写入，并补一个 ``更新时间``。"""
        key = record.get(self.key_field)
        if key is None:
            raise ConfigError(f"记录缺少 {self.key_field} 字段：{record}")
        record = dict(record)
        record.setdefault("更新时间", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        records = self.load()
        for index, item in enumerate(records):
            if str(item.get(self.key_field)) == str(key):
                records[index] = record
                break
        else:
            records.append(record)
        self.save(records)
        return record

    def update(self, key: str, **changes: Any) -> Optional[Dict[str, Any]]:
        """局部更新一条记录。"""
        records = self.load()
        for index, item in enumerate(records):
            if str(item.get(self.key_field)) == str(key):
                merged = dict(item)
                merged.update(changes)
                merged["更新时间"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                records[index] = merged
                self.save(records)
                return merged
        return None
