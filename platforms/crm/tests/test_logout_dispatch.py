# -*- coding: utf-8 -*-
from __future__ import annotations

import unittest
from unittest.mock import MagicMock, patch

from sudi_rpa.runner import _session_login_kinds, detect_login_kind_from_url, logout


class TestLogoutDispatch(unittest.TestCase):
    def test_session_login_kinds(self):
        kinds = _session_login_kinds(
            {"by_login_kind": {"xinyidai": True, "crm": False, "quality_platform": True}}
        )
        self.assertEqual(kinds, ["xinyidai", "quality_platform"])

    def test_logout_accepts_execute_step_result(self):
        called = []

        def fake_xy():
            called.append("xinyidai")
            return True

        def fake_crm():
            called.append("crm")
            return True

        def fake_quality():
            called.append("quality_platform")
            return True

        with patch("sudi_rpa.runner._logout_handler") as handler:
            handler.side_effect = lambda kind: {
                "xinyidai": fake_xy,
                "crm": fake_crm,
                "quality_platform": fake_quality,
            }.get(kind)
            result = logout(
                {
                    "logged_in": True,
                    "login_kinds": ["xinyidai", "crm", "quality_platform"],
                }
            )

        self.assertEqual(called, ["xinyidai", "crm", "quality_platform"])
        self.assertEqual(result["skipped"], [])
        self.assertTrue(all(item["ok"] for item in result["done"]))

    def test_logout_skips_unknown_kind(self):
        with patch("sudi_rpa.runner._logout_handler", return_value=None):
            result = logout(login_kinds=["unknown"])
        self.assertEqual(result["skipped"], ["unknown"])
        self.assertEqual(result["done"], [])

    def test_detect_login_kind_from_url(self):
        self.assertEqual(
            detect_login_kind_from_url("https://sd.crm.chinapost.com.cn/home"),
            "crm",
        )
        self.assertEqual(
            detect_login_kind_from_url(
                "http://sd.crm.chinapost.com.cn/WebReport_SD/decision/view/report?a=1"
            ),
            "crm",
        )
        self.assertEqual(
            detect_login_kind_from_url("https://10.4.188.1/cas/login"),
            "xinyidai",
        )
        self.assertEqual(
            detect_login_kind_from_url("http://10.5.166.250:8012/frameWork/#/home"),
            "quality_platform",
        )
        self.assertEqual(detect_login_kind_from_url("https://example.com"), "")

    def test_logout_auto_detects_when_login_kinds_empty(self):
        called = []
        with patch("sudi_rpa.runner.detect_current_login_kind", return_value="crm"), patch(
            "sudi_rpa.runner._logout_handler",
            return_value=lambda: (called.append("crm") or True),
        ):
            result = logout()
        self.assertEqual(called, ["crm"])
        self.assertEqual(result["done"], [{"kind": "crm", "ok": True}])

    def test_xinyidai_logout_delegates_to_crm_when_on_crm_host(self):
        fake_ocr = MagicMock()
        called = []
        with patch.dict("sys.modules", {"sudi_rpa.platforms.xinyidai.ocr": fake_ocr}):
            from sudi_rpa.platforms.xinyidai.login import logout as xy_logout

            with patch("sudi_rpa.runner.detect_current_login_kind", return_value="crm"), patch(
                "sudi_rpa.platforms.crm.login.logout",
                side_effect=lambda: (called.append("crm") or True),
            ):
                ok = xy_logout()
        self.assertTrue(ok)
        self.assertEqual(called, ["crm"])
