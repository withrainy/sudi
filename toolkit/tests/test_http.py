# -*- coding: utf-8 -*-
"""HTTP 层单测：重试、错误映射、二进制下载。"""
from __future__ import annotations

import unittest
from unittest import mock

from rpa_toolkit.config import FeishuConfig
from rpa_toolkit.exc import FeishuAPIError, HTTPError
from rpa_toolkit.http import FeishuHTTP
from rpa_toolkit.tests.fake import FakeResponse, FakeSession, ok


def config(max_retries=2):
    return FeishuConfig(
        app_id="cli_http_test", app_secret="s", max_retries=max_retries, timeout=5
    )


class TestRetry(unittest.TestCase):
    def test_retry_on_429_then_success(self):
        calls = {"n": 0}

        def handler(method, url, kwargs):
            calls["n"] += 1
            if calls["n"] < 2:
                return FakeResponse(429, {"code": 99991400, "msg": "too many request"})
            return ok({"data": {"ok": True}})

        http = FeishuHTTP(config(), session=FakeSession(handler))
        with mock.patch("time.sleep"):
            payload = http.request("GET", "/im/v1/messages", token="t")
        self.assertEqual(payload["code"], 0)
        self.assertEqual(calls["n"], 2)

    def test_retry_exhausted_raises(self):
        def handler(method, url, kwargs):
            return FakeResponse(503, None, content=b"unavailable")

        http = FeishuHTTP(config(max_retries=1), session=FakeSession(handler))
        with mock.patch("time.sleep"):
            with self.assertRaises(HTTPError) as ctx:
                http.request("GET", "/x", token="t")
        self.assertEqual(ctx.exception.status, 503)

    def test_network_error_retried(self):
        calls = {"n": 0}

        def handler(method, url, kwargs):
            calls["n"] += 1
            if calls["n"] == 1:
                raise ConnectionError("boom")
            return ok({})

        http = FeishuHTTP(config(), session=FakeSession(handler))
        with mock.patch("time.sleep"):
            http.request("GET", "/x", token="t")
        self.assertEqual(calls["n"], 2)

    def test_network_error_exhausted(self):
        def handler(method, url, kwargs):
            raise TimeoutError("slow")

        http = FeishuHTTP(config(max_retries=0), session=FakeSession(handler))
        with self.assertRaises(HTTPError):
            http.request("GET", "/x", token="t")


class TestErrorMapping(unittest.TestCase):
    def test_non_json_response(self):
        http = FeishuHTTP(
            config(max_retries=0),
            session=FakeSession(lambda m, u, k: FakeResponse(200, None, content=b"<html>")),
        )
        with self.assertRaises(HTTPError):
            http.request("GET", "/x", token="t")

    def test_business_code(self):
        http = FeishuHTTP(
            config(max_retries=0),
            session=FakeSession(lambda m, u, k: ok({"code": 99991663, "msg": "invalid token"})),
        )
        with self.assertRaises(FeishuAPIError) as ctx:
            http.request("GET", "/x", token="t")
        self.assertTrue(ctx.exception.is_token_invalid)

    def test_binary_download(self):
        session = FakeSession(lambda m, u, k: FakeResponse(200, None, content=b"\x89PNG"))
        http = FeishuHTTP(config(), session=session)
        self.assertEqual(http.download("/f", token="t"), b"\x89PNG")
        self.assertEqual(session.calls[0]["method"], "GET")

    def test_authorization_header_sent(self):
        seen = {}

        def handler(method, url, kwargs):
            seen.update(kwargs.get("headers") or {})
            return ok({})

        http = FeishuHTTP(config(), session=FakeSession(handler))
        http.request("GET", "/x", token="tok-1")
        self.assertEqual(seen.get("Authorization"), "Bearer tok-1")


if __name__ == "__main__":
    unittest.main()
