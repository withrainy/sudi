# -*- coding: utf-8 -*-
"""飞书 IM：发文本、发图片、发文件、拉群消息、下载群文件。

对应老代码 ``消息通知.py`` 里的 ``feishu_*`` 一组函数，差异：

* 群消息列表**会自动翻页**（老代码硬编码 ``page_size=50`` 且不翻页，文件多了就找不到）；
* 长文本按段落**自动分片**，不会撞飞书消息体上限；
* 统一抛异常 + 日志，不再只 ``print``。
"""
from __future__ import annotations

import json
import logging
import os
from typing import Any, Dict, Iterator, List, Optional

from ..exc import ConfigError
from .auth import FeishuAuth

__all__ = ["FeishuIM", "split_text"]

log = logging.getLogger(__name__)

# 飞书文本消息 content 上限约 30KB，留足安全边界
DEFAULT_MAX_CHARS = 15000


def split_text(text: str, max_chars: int = DEFAULT_MAX_CHARS) -> List[str]:
    """按行把长文本切成不超过 ``max_chars`` 的若干段。"""
    if not text:
        return [""]
    if len(text) <= max_chars:
        return [text]

    chunks: List[str] = []
    buffer: List[str] = []
    size = 0
    for line in text.splitlines(keepends=True):
        while len(line) > max_chars:  # 单行超长，硬切
            if buffer:
                chunks.append("".join(buffer))
                buffer, size = [], 0
            chunks.append(line[:max_chars])
            line = line[max_chars:]
        if size + len(line) > max_chars and buffer:
            chunks.append("".join(buffer))
            buffer, size = [], 0
        buffer.append(line)
        size += len(line)
    if buffer:
        chunks.append("".join(buffer))
    return chunks


class FeishuIM:
    """飞书消息与文件操作。"""

    def __init__(self, config, auth: Optional[FeishuAuth] = None, http=None):
        self.config = config
        self.auth = auth or FeishuAuth(config, http=http)
        self.http = self.auth.http

    # ------------------------------------------------------------------
    def _receive_id(self, receive_id: Optional[str]) -> str:
        target = receive_id or self.config.chat_id
        if not target:
            raise ConfigError("未指定 receive_id，且 FeishuConfig.chat_id 为空")
        return target

    # ---------------- 发文本 ----------------
    def send_text(
        self,
        text: str,
        receive_id: Optional[str] = None,
        receive_id_type: str = "chat_id",
        chunk: bool = True,
        max_chars: int = DEFAULT_MAX_CHARS,
    ) -> List[Dict[str, Any]]:
        """发送纯文本；超长时自动拆成多条，返回每条消息的响应。"""
        target = self._receive_id(receive_id)
        parts = split_text(text, max_chars) if chunk else [text]
        results = []
        for index, part in enumerate(parts, start=1):
            if len(parts) > 1:
                part = f"（{index}/{len(parts)}）\n{part}"
            payload = self.auth.call(
                "POST",
                "/im/v1/messages",
                params={"receive_id_type": receive_id_type},
                json_body={
                    "receive_id": target,
                    "msg_type": "text",
                    "content": json.dumps({"text": part}, ensure_ascii=False),
                },
            )
            results.append(payload.get("data") or {})
            log.info("飞书文本已发送 -> %s（%s/%s）", target, index, len(parts))
        return results

    # ---------------- 发文件 ----------------
    def upload_file(self, file_path: str) -> str:
        """上传文件到飞书 IM，返回 ``file_key``。"""
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"待上传文件不存在：{file_path}")
        filename, content, content_type = self.http.read_file(file_path)
        payload = self.auth.call(
            "POST",
            "/im/v1/files",
            data={
                "file_type": "stream",
                "file_name": filename,
            },
            files={"file": (filename, content, content_type)},
        )
        file_key = ((payload.get("data") or {}).get("file_key")) or ""
        if not file_key:
            raise RuntimeError(f"飞书上传文件未返回 file_key：{payload}")
        log.info("飞书文件已上传：%s -> %s", filename, file_key)
        return file_key

    def send_file(
        self,
        file_path: str,
        receive_id: Optional[str] = None,
        receive_id_type: str = "chat_id",
        file_key: Optional[str] = None,
    ) -> Dict[str, Any]:
        """上传并发送文件。``file_key`` 可复用已上传的结果。"""
        target = self._receive_id(receive_id)
        key = file_key or self.upload_file(file_path)
        payload = self.auth.call(
            "POST",
            "/im/v1/messages",
            params={"receive_id_type": receive_id_type},
            json_body={
                "receive_id": target,
                "msg_type": "file",
                "content": json.dumps({"file_key": key}, ensure_ascii=False),
            },
        )
        log.info("飞书文件已发送 -> %s：%s", target, os.path.basename(file_path))
        return payload.get("data") or {}

    def send_files(
        self,
        file_paths: List[str],
        receive_id: Optional[str] = None,
        receive_id_type: str = "chat_id",
    ) -> List[Dict[str, Any]]:
        return [self.send_file(path, receive_id, receive_id_type) for path in file_paths]

    # ---------------- 发图片 ----------------
    def upload_image(self, image_path: str) -> str:
        """上传图片到飞书 IM，返回 ``image_key``。"""
        if not os.path.isfile(image_path):
            raise FileNotFoundError(f"待上传图片不存在：{image_path}")
        filename, content, content_type = self.http.read_file(image_path)
        payload = self.auth.call(
            "POST",
            "/im/v1/images",
            data={"image_type": "message"},
            files={"image": (filename, content, content_type)},
        )
        image_key = ((payload.get("data") or {}).get("image_key")) or ""
        if not image_key:
            raise RuntimeError(f"飞书上传图片未返回 image_key：{payload}")
        log.info("飞书图片已上传：%s -> %s", filename, image_key)
        return image_key

    def send_image(
        self,
        image_path: str,
        receive_id: Optional[str] = None,
        receive_id_type: str = "chat_id",
        image_key: Optional[str] = None,
    ) -> Dict[str, Any]:
        """上传并发送图片消息（聊天中直接显示图片，不是文件附件）。"""
        target = self._receive_id(receive_id)
        key = image_key or self.upload_image(image_path)
        payload = self.auth.call(
            "POST",
            "/im/v1/messages",
            params={"receive_id_type": receive_id_type},
            json_body={
                "receive_id": target,
                "msg_type": "image",
                "content": json.dumps({"image_key": key}, ensure_ascii=False),
            },
        )
        log.info("飞书图片已发送 -> %s：%s", target, os.path.basename(image_path))
        return payload.get("data") or {}

    def send_images(
        self,
        image_paths: List[str],
        receive_id: Optional[str] = None,
        receive_id_type: str = "chat_id",
    ) -> List[Dict[str, Any]]:
        return [self.send_image(path, receive_id, receive_id_type) for path in image_paths]

    # ---------------- 拉群消息 ----------------
    def iter_messages(
        self,
        chat_id: Optional[str] = None,
        only_file: bool = True,
        page_size: int = 50,
        max_pages: Optional[int] = None,
    ) -> Iterator[Dict[str, Any]]:
        """按时间倒序迭代群消息，自动翻页。"""
        target = self._receive_id(chat_id)
        page_token = ""
        pages = 0
        while True:
            params = {
                "container_id": target,
                "container_id_type": "chat",
                "page_size": max(1, min(int(page_size), 50)),
                "sort_type": "ByCreateTimeDesc",
            }
            if page_token:
                params["page_token"] = page_token
            payload = self.auth.call("GET", "/im/v1/messages", params=params)
            data = payload.get("data") or {}
            for item in data.get("items") or []:
                if only_file and item.get("msg_type") != "file":
                    continue
                yield item
            pages += 1
            page_token = data.get("page_token") or ""
            has_more = bool(data.get("has_more"))
            if not has_more or not page_token:
                return
            if max_pages is not None and pages >= max_pages:
                log.warning("已达到 max_pages=%s，停止翻页", max_pages)
                return

    def list_messages(
        self,
        chat_id: Optional[str] = None,
        only_file: bool = True,
        page_size: int = 50,
        max_pages: Optional[int] = None,
        limit: Optional[int] = None,
    ) -> List[Dict[str, Any]]:
        collected: List[Dict[str, Any]] = []
        for item in self.iter_messages(chat_id, only_file, page_size, max_pages):
            collected.append(item)
            if limit is not None and len(collected) >= limit:
                break
        return collected

    # ---------------- 下载群文件 ----------------
    def download_message_file(
        self,
        message_id: str,
        file_key: str,
        file_name: Optional[str] = None,
        save_dir: str = ".",
    ) -> str:
        """下载某条消息里的文件并落盘，返回本地路径。"""
        content = self.http.download(
            f"/im/v1/messages/{message_id}/resources/{file_key}",
            token=self.auth.token(),
            params={"type": "file"},
        )
        os.makedirs(save_dir or ".", exist_ok=True)
        name = _safe_filename(file_name or file_key)
        path = os.path.join(save_dir or ".", name)
        path = _unique_path(path)
        with open(path, "wb") as handle:
            handle.write(content)
        log.info("飞书文件已下载 -> %s", path)
        return path

    def find_and_download_file(
        self,
        file_name: str,
        chat_id: Optional[str] = None,
        save_dir: str = ".",
        exact: bool = True,
        max_pages: Optional[int] = None,
    ) -> Optional[str]:
        """在群里找指定文件名的文件并下载；找不到返回 ``None``。

        ``exact=False`` 时按「包含」匹配。
        """
        for message in self.iter_messages(chat_id, only_file=True, max_pages=max_pages):
            try:
                body = json.loads(message.get("body", {}).get("content") or "{}")
            except (TypeError, ValueError):
                continue
            candidate = body.get("file_name") or ""
            matched = candidate == file_name if exact else file_name in candidate
            if not matched:
                continue
            key = body.get("file_key")
            if not key:
                continue
            return self.download_message_file(
                message.get("message_id", ""), key, candidate, save_dir
            )
        log.warning("群里未找到文件：%s（exact=%s）", file_name, exact)
        return None


# ----------------------------------------------------------------------
def _safe_filename(name: str) -> str:
    """去掉路径分隔符与非法字符，防止写到目录外。"""
    name = os.path.basename(str(name or "")).strip()
    for illegal in '<>:"/\\|?*':
        name = name.replace(illegal, "_")
    name = name.strip(". ") or "unnamed"
    return name


def _unique_path(path: str) -> str:
    """同名文件自动加 ``_1``、``_2`` 后缀。"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    index = 1
    while True:
        candidate = f"{base}_{index}{ext}"
        if not os.path.exists(candidate):
            return candidate
        index += 1
