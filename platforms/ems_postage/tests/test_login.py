# -*- coding: utf-8 -*-
"""ems_postage 登录页单测（不访问真实页面/OCR）。"""
from __future__ import annotations

import importlib
import unittest
from unittest import mock

from sudi_rpa.platforms.ems_postage import login_page
from sudi_rpa.platforms.ems_postage.login import login, normalize_captcha_code

login_mod = importlib.import_module("sudi_rpa.platforms.ems_postage.login")


class TestCaptchaRefresh(unittest.TestCase):
    def test_normalize_truncates_to_maxlength(self):
        self.assertEqual(normalize_captcha_code("5999y", 4), "5999")
        self.assertEqual(normalize_captcha_code(" 12 34 ", 4), "1234")
        self.assertEqual(normalize_captcha_code("abc", 4), "abc")
        self.assertEqual(normalize_captcha_code("", 4), "")

    def test_classify_validation_message_as_captcha(self):
        self.assertEqual(login_page.classify("最多 4 个字"), "captcha")
        self.assertEqual(login_page.classify("请输入验证码"), "captcha")
        self.assertFalse(login_page.is_fatal("captcha"))

    def test_refresh_clicks_image_and_waits_for_src_change(self):
        class FakeClient:
            def __init__(self):
                self.src_queries = 0
                self.clicked = []

            def execute_script(self, script):
                if script == login_page.JS_CAPTCHA_SRC:
                    self.src_queries += 1
                    return (
                        "data:image/jpeg;base64,OLD"
                        if self.src_queries == 1
                        else "data:image/jpeg;base64,NEW"
                    )
                if script == login_page.JS_REFRESH_CAPTCHA:
                    self.clicked.append("img")
                    return {"refreshed": True, "tag": "IMG"}
                return ""

        fake = FakeClient()
        with mock.patch.object(login_page, "_web", return_value=fake), mock.patch.object(
            login_page.time, "sleep"
        ):
            result = login_page.refresh_captcha(timeout=1.0)
        self.assertTrue(result["success"])
        self.assertEqual(fake.clicked, ["img"])
        self.assertGreaterEqual(fake.src_queries, 2)
        self.assertIn("img.click()", login_page.JS_REFRESH_CAPTCHA)

    def test_login_truncates_ocr_and_refreshes_after_captcha_failure(self):
        events = []
        inputs = {}

        class FakeClient:
            def open(self, url):
                events.append("open")

            def wait_for_element_present(self, selector, timeout=20):
                return True

            def input(self, selector, value):
                inputs[selector] = value
                events.append("input:%s=%s" % (selector, value))

            def execute_script(self, script):
                if script == login_mod.JS_VERIFY_MAX_LEN:
                    return 4
                if script == login_mod.JS_CLICK_SUBMIT:
                    events.append("click_login")
                    return True
                return "complete"

        login_state = {
            "url": "https://10.4.233.215:9001/login",
            "title": "客户损益系统",
            "has_account": True,
            "has_password": True,
            "has_verify": True,
            "has_logout": False,
            "on_login_page": True,
            "is_login_url": True,
            "logged_in": False,
            "ready": "complete",
        }
        logged_state = {
            "url": "http://10.2.194.235:3000/ems-postage-app/menu/homePage",
            "title": "客户损益服务",
            "has_account": False,
            "has_password": False,
            "has_verify": False,
            "has_logout": True,
            "on_login_page": False,
            "is_login_url": False,
            "logged_in": True,
            "ready": "complete",
        }
        states = [
            login_state,  # login() 初次检查
            login_state,  # _ensure_login_form
            login_state,  # 第一次点击后仍在登录页
            logged_state,  # 第二次点击后登录成功
        ]
        feedback_captcha = {
            "success": True,
            "message": "验证码错误",
            "data": {"category": "captcha", "matched": "验证码错误"},
        }
        feedback_none = {
            "success": True,
            "message": "页面没有报错提示",
            "data": {"category": "none", "matched": ""},
        }
        feedbacks = [
            feedback_none,  # 点击前
            feedback_captcha,  # 第一次点击后，循环内读取
            feedback_captcha,  # 第一次点击后，跳出后读取
            feedback_none,  # 登录成功后的最终检查（不会用到）
        ]
        captcha_results = [
            ("5999y", "识别出「5999y」"),
            ("1234", "识别出「1234」"),
        ]
        refreshed = []

        def fake_refresh():
            events.append("refresh_captcha")
            refreshed.append(True)
            return {"success": True, "message": "验证码已刷新", "data": {}}

        with mock.patch.object(
            login_mod, "_web", return_value=FakeClient()
        ), mock.patch.object(
            login_mod, "_wait_document_ready", return_value=True
        ), mock.patch.object(
            login_mod, "read_login_state", side_effect=states
        ), mock.patch.object(
            login_mod, "read_login_feedback", side_effect=feedbacks
        ), mock.patch.object(
            login_mod,
            "read_captcha_text",
            side_effect=captcha_results,
        ), mock.patch.object(
            login_mod, "check_available",
            return_value={"success": True, "message": "ok"},
        ), mock.patch.object(
            login_mod, "refresh_captcha", side_effect=fake_refresh
        ), mock.patch.object(login_mod.time, "sleep"):
            result = login("user", "pwd", max_attempts=3)
        self.assertFalse(result["already"])
        # OCR 多识别出的第 5 个字符被截断，避免前端 "最多 4 个字" 校验失败
        self.assertEqual(inputs[login_mod.CODE_INPUT], "1234")
        self.assertIn("input:%s=5999" % login_mod.CODE_INPUT, events)
        self.assertEqual(refreshed, [True])
        self.assertIn("refresh_captcha", events)
        self.assertLess(
            events.index("click_login"), events.index("refresh_captcha")
        )


if __name__ == "__main__":
    unittest.main()
