# -*- coding: utf-8 -*-
"""飞书 tenant_access_token 管理。

老代码每次调用都重新取 token（一次流程里可能取 3~4 次），且取失败返回空串继续跑。
这里改成：

* **进程内缓存**，按 ``(base_url, app_id, app_secret)`` 隔离；
* 提前 120 秒刷新，避免边界过期；
* 线程安全（一把锁）；
* 失败直接抛异常，不会带着空 token 继续请求。
"""
from __future__ import annotations

import logging
import threading
import time
from typing import Dict, Optional, Tuple

from ..exc import FeishuAPIError
from ..http import FeishuHTTP

__all__ = ["FeishuAuth"]

log = logging.getLogger(__name__)

REFRESH_MARGIN_SECONDS = 120
DEFAULT_EXPIRE_SECONDS = 7200

# (base_url, app_id, app_secret) -> (token, expire_at_monotonic)
_TOKEN_CACHE: Dict[Tuple[str, str, str], Tuple[str, float]] = {}
_CACHE_LOCK = threading.Lock()


class FeishuAuth:
    """获取并缓存 tenant_access_token。"""

    def __init__(self, config, http: Optional[FeishuHTTP] = None):
        self.config = config
        self.http = http or FeishuHTTP(config)
        self._lock = threading.Lock()
        self._key = (config.base_url, config.app_id, config.app_secret)

    # ------------------------------------------------------------------
    def token(self, refresh: bool = False) -> str:
        """取 token；``refresh=True`` 强制刷新（遇到 99991663 时用）。"""
        if not self.config.app_id or not self.config.app_secret:
            from ..exc import ConfigError

            raise ConfigError("获取飞书 token 需要 app_id 与 app_secret")

        with _CACHE_LOCK:
            if not refresh:
                cached = _TOKEN_CACHE.get(self._key)
                if cached and cached[1] > time.monotonic():
                    return cached[0]

        with self._lock:
            # 双检：等锁期间别的线程可能已经刷好了
            with _CACHE_LOCK:
                cached = _TOKEN_CACHE.get(self._key)
                if not refresh and cached and cached[1] > time.monotonic():
                    return cached[0]

            token, expire = self._fetch()
            expire_at = time.monotonic() + max(expire - REFRESH_MARGIN_SECONDS, 30)
            with _CACHE_LOCK:
                _TOKEN_CACHE[self._key] = (token, expire_at)
            log.debug("飞书 token 已刷新，有效期 %s 秒", expire)
            return token

    def invalidate(self) -> None:
        """丢弃缓存（token 被服务端提前失效时调用）。"""
        with _CACHE_LOCK:
            _TOKEN_CACHE.pop(self._key, None)

    # ------------------------------------------------------------------
    def _fetch(self) -> Tuple[str, int]:
        payload = self.http.request(
            "POST",
            "/auth/v3/tenant_access_token/internal",
            json_body={"app_id": self.config.app_id, "app_secret": self.config.app_secret},
        )
        token = payload.get("tenant_access_token") or ""
        if not token:
            raise FeishuAPIError(
                "飞书未返回 tenant_access_token：" + str(payload.get("msg") or payload),
                code=payload.get("code"),
                msg=payload.get("msg"),
                path="/auth/v3/tenant_access_token/internal",
            )
        expire = payload.get("expire") or DEFAULT_EXPIRE_SECONDS
        try:
            expire = int(expire)
        except (TypeError, ValueError):
            expire = DEFAULT_EXPIRE_SECONDS
        return token, expire

    # ------------------------------------------------------------------
    def call(self, method: str, path: str, **kwargs):
        """带 token 调接口；遇到 token 失效自动刷新并重试一次。"""
        token = kwargs.pop("token", None) or self.token()
        try:
            return self.http.request(method, path, token=token, **kwargs)
        except FeishuAPIError as exc:
            if not exc.is_token_invalid:
                raise
            log.warning("飞书 token 失效（%s），刷新后重试一次", exc.code)
            self.invalidate()
            return self.http.request(method, path, token=self.token(refresh=True), **kwargs)
