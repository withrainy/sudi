# -*- coding: utf-8 -*-
from __future__ import annotations

import unittest
from unittest.mock import patch

from sudi_rpa.runner import _session_login_kinds, logout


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
