# -*- coding: utf-8 -*-
"""离线测试替身：模拟 requests.Session，不产生任何真实网络请求。"""
from __future__ import annotations

import json


class FakeResponse:
    def __init__(self, status_code=200, payload=None, content=None, headers=None):
        self.status_code = status_code
        self._payload = payload
        if content is not None:
            self.content = content
        else:
            self.content = json.dumps(payload if payload is not None else {}).encode("utf-8")
        self.headers = headers or {}

    def json(self):
        if self._payload is None:
            raise ValueError("响应没有 JSON")
        return self._payload


class FakeSession:
    """把请求交给 ``handler(method, url, kwargs)``，并记录全部调用。"""

    def __init__(self, handler):
        self.handler = handler
        self.calls = []
        self.headers = {}

    def request(self, method, url, **kwargs):
        self.calls.append(
            {
                "method": method.upper(),
                "url": url,
                "params": kwargs.get("params"),
                "json": kwargs.get("json"),
                "data": kwargs.get("data"),
                "files": kwargs.get("files"),
            }
        )
        return self.handler(method.upper(), url, kwargs)

    # 便于断言 --------------------------------------------------------
    def paths(self):
        out = []
        for call in self.calls:
            url = call["url"]
            out.append(url.split("/open-apis", 1)[-1] if "/open-apis" in url else url)
        return out

    def find(self, method, path_part):
        return [
            call
            for call in self.calls
            if call["method"] == method.upper() and path_part in call["url"]
        ]


def ok(payload=None):
    """飞书成功响应。"""
    body = {"code": 0, "msg": "success"}
    if payload:
        body.update(payload)
    return FakeResponse(200, body)


def token_response(token="test-token"):
    return ok({"tenant_access_token": token, "expire": 7200})


def make_router(routes, fallback=None):
    """按 ``(method, path 片段)`` 路由到固定响应。"""

    def handler(method, url, kwargs):
        for route_method, route_path, responder in routes:
            if method == route_method and route_path in url:
                return responder(method, url, kwargs) if callable(responder) else responder
        if fallback is not None:
            return fallback(method, url, kwargs) if callable(fallback) else fallback
        raise AssertionError(f"未路由的请求：{method} {url}")

    return handler
