# -*- coding: utf-8 -*-
"""HTTP 传输层。

依赖与设计器运行时一致：只用 ``requests``（原项目 ``消息通知.py`` / ``飞书接口操作.py``
也都是 ``import requests``）+ 标准库。

对上提供 :class:`FeishuHTTP`：
- 统一超时、指数退避重试（429 / 5xx / 网络异常）并尊重 ``Retry-After``；
- 自动带 ``Authorization: Bearer``；
- 把飞书 ``{"code": 0, ...}`` 的约定收口成 :class:`~rpa_toolkit.exc.FeishuAPIError`；
- 二进制下载单独走 :meth:`FeishuHTTP.download`；
- ``session`` 可注入，便于离线单测。
"""
from __future__ import annotations

import logging
import mimetypes
import os
import random
import time
from typing import Any, Dict, Mapping, Optional, Tuple

try:  # 设计器运行时必定有 requests；裸环境仅用于离线单测
    import requests
except ImportError:  # pragma: no cover
    requests = None  # type: ignore[assignment]

from .exc import FeishuAPIError, HTTPError

__all__ = ["FeishuHTTP"]

log = logging.getLogger(__name__)

RETRY_STATUS = frozenset({429, 500, 502, 503, 504})


class FeishuHTTP:
    """飞书开放平台 HTTP 客户端（不含鉴权逻辑，token 由 ``FeishuAuth`` 提供）。"""

    def __init__(self, config, session=None):
        self.config = config
        self.base_url = config.base_url.rstrip("/")
        self.timeout = config.timeout
        self.max_retries = max(0, int(config.max_retries))
        self._session = session

    # ------------------------------------------------------------------
    @property
    def session(self):
        """惰性创建：只构造客户端不发请求时不需要 requests。"""
        if self._session is None:
            self._session = self._build_session()
        return self._session

    @session.setter
    def session(self, value):
        self._session = value

    @staticmethod
    def _build_session():
        if requests is None:
            raise RuntimeError(
                "当前环境没有 requests 模块。设计器运行时自带 requests；"
                "若在裸 Python 里跑，请先 pip install requests。"
            )
        session = requests.Session()
        session.headers.update({"Accept": "application/json"})
        return session

    def _url(self, path: str) -> str:
        if path.startswith("http://") or path.startswith("https://"):
            return path
        return f"{self.base_url}{path if path.startswith('/') else '/' + path}"

    @staticmethod
    def _sleep(attempt: int, retry_after: Optional[float] = None) -> None:
        if retry_after is not None and retry_after > 0:
            delay = min(retry_after, 30.0)
        else:
            delay = min(0.5 * (2 ** attempt), 8.0)
        time.sleep(delay + random.uniform(0, 0.2))  # 抖动，避免并发同步重试

    @staticmethod
    def _retry_after(response) -> Optional[float]:
        raw = (getattr(response, "headers", None) or {}).get("Retry-After")
        if not raw:
            return None
        try:
            return float(raw)
        except (TypeError, ValueError):
            return None

    # ------------------------------------------------------------------
    def request(
        self,
        method: str,
        path: str,
        *,
        token: Optional[str] = None,
        params: Optional[Mapping[str, Any]] = None,
        json_body: Any = None,
        data: Optional[Mapping[str, Any]] = None,
        files: Optional[Mapping[str, Tuple[str, bytes, str]]] = None,
        expect_json: bool = True,
    ):
        """发一个 API 请求；``code != 0`` 抛 :class:`FeishuAPIError`。"""
        url = self._url(path)
        headers: Dict[str, str] = {"Accept": "application/json"}
        if token:
            headers["Authorization"] = f"Bearer {token}"

        # requests 的 RequestException 继承自 IOError(=OSError)，统一在网络异常处兜底
        for attempt in range(self.max_retries + 1):
            try:
                response = self.session.request(
                    method.upper(),
                    url,
                    headers=headers,
                    params={k: v for k, v in (params or {}).items() if v is not None} or None,
                    json=json_body,
                    data=data,
                    files=files,
                    timeout=self.timeout,
                )
            except OSError as exc:
                if attempt >= self.max_retries:
                    raise HTTPError(
                        f"连接失败（已重试 {attempt} 次）：{method} {path}：{exc}", url=url
                    ) from exc
                log.warning("飞书请求网络异常，第 %s 次重试：%s %s（%s）", attempt + 1, method, path, exc)
                self._sleep(attempt)
                continue

            status = getattr(response, "status_code", 0)

            if status in RETRY_STATUS:
                if attempt >= self.max_retries:
                    raise HTTPError(
                        f"飞书接口返回 {status}（已重试 {attempt} 次）：{method} {path}",
                        status=status,
                        url=url,
                        body=getattr(response, "content", b""),
                    )
                log.warning("飞书接口 %s %s 返回 %s，第 %s 次重试", method, path, status, attempt + 1)
                self._sleep(attempt, self._retry_after(response))
                continue

            if not expect_json:
                if status >= 400:
                    raise HTTPError(
                        f"飞书接口返回 {status}：{method} {path}",
                        status=status,
                        url=url,
                        body=getattr(response, "content", b""),
                    )
                return getattr(response, "content", b"")

            try:
                payload = response.json()
            except Exception:
                raise HTTPError(
                    f"飞书接口返回非 JSON（HTTP {status}）：{method} {path}",
                    status=status,
                    url=url,
                    body=getattr(response, "content", b""),
                ) from None

            code = payload.get("code") if isinstance(payload, dict) else None
            if status >= 400 or (code is not None and code != 0):
                error = payload.get("error") if isinstance(payload.get("error"), dict) else {}
                raise FeishuAPIError(
                    f"飞书接口错误 [{code}] {payload.get('msg') or error.get('message') or ''}"
                    f"（{method} {path}）",
                    code=code,
                    msg=payload.get("msg"),
                    log_id=error.get("log_id") or payload.get("log_id"),
                    status=status,
                    path=path,
                )
            return payload

        raise HTTPError(f"飞书请求失败：{method} {path}", url=url)

    # ------------------------------------------------------------------
    def download(self, path: str, *, token: str, params: Optional[Mapping[str, Any]] = None) -> bytes:
        """下载二进制内容（消息文件、导出文件等）。"""
        return self.request("GET", path, token=token, params=params, expect_json=False)

    @staticmethod
    def guess_content_type(filename: str) -> str:
        return mimetypes.guess_type(filename)[0] or "application/octet-stream"

    @staticmethod
    def read_file(path: str) -> Tuple[str, bytes, str]:
        """读本地文件，返回 ``(文件名, 内容, content-type)``。"""
        with open(path, "rb") as handle:
            content = handle.read()
        return os.path.basename(path), content, FeishuHTTP.guess_content_type(path)
