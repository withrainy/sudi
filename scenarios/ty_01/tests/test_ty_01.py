# -*- coding: utf-8 -*-
"""TY-01 账密检测：错误分类、参数解析、HTML 报告、结构化探测（不碰真实浏览器/邮箱）。"""
from __future__ import annotations

import os
import shutil
import sys
import types
import unittest
import uuid
import importlib
from unittest import mock

from sudi_rpa.platforms.xinyidai.login_errors import (
    classify_login_message,
    classify_login_texts,
)
from sudi_rpa.scenarios.ty_01._config import AccountCredential, config_for_entry
from sudi_rpa.scenarios.ty_01._const import DEMAND, STEP_CODES
from sudi_rpa.scenarios.ty_01._intranet import _make_row, _run_batch, plan_work_items
from sudi_rpa.scenarios.ty_01._report import abnormal_reason, build_report_html


class LoginErrorClassifierTest(unittest.TestCase):
    def test_password_error(self):
        self.assertEqual(
            classify_login_message("用户名或密码错误"),
            "invalid_credentials",
        )

    def test_locked_has_priority_over_password_text(self):
        self.assertEqual(
            classify_login_message("密码错误次数过多，账号已锁定"),
            "account_locked",
        )

    def test_captcha_and_disabled_and_expired(self):
        self.assertEqual(classify_login_message("验证码不正确"), "captcha_error")
        self.assertEqual(classify_login_message("该账号已停用"), "account_disabled")
        self.assertEqual(classify_login_message("您的密码已过期"), "password_expired")
        self.assertEqual(
            classify_login_message("首次登录请修改密码"),
            "password_change_required",
        )

    def test_unknown_message_keeps_empty_status(self):
        self.assertEqual(classify_login_message("系统繁忙，请稍后再试"), "")
        self.assertEqual(classify_login_texts(["", "  "]), ("", ""))


class Ty01ConfigTest(unittest.TestCase):
    def _params(self, **extra):
        params = {
            "基础文件夹路径": r"D:\RPA",
            "登录信息": [
                {"用户编号": "u1", "用户密码": "p1"},
                {
                    "用户编号": "u2",
                    "用户密码": "p2",
                    "机构代码": "00003500",
                    "备注": "测试备注",
                },
            ],
            "目标邮箱": ["a@example.com", "b@example.com"],
            "发件邮箱": {"address": "sender@example.com", "password": "mail-pwd"},
        }
        params.update(extra)
        return params

    def test_batch_login_info(self):
        config = config_for_entry("intranet", self._params())
        self.assertEqual(len(config.accounts), 2)
        self.assertEqual(config.accounts[0].user_id, "u1")
        self.assertEqual(config.accounts[0].org_code, "")
        self.assertEqual(config.accounts[1].org_code, "00003500")
        self.assertEqual(config.accounts[0].remark, "")
        self.assertEqual(config.accounts[1].remark, "测试备注")
        self.assertEqual(config.target_emails, ("a@example.com", "b@example.com"))
        self.assertEqual(config.work_dir, os.path.join(r"D:\RPA", DEMAND))
        self.assertEqual(STEP_CODES[DEMAND], "intranet")
        # 密码不出现在对象 repr 中
        self.assertNotIn("p1", repr(config.accounts[0]))

    def test_remark_carried_to_result_row(self):
        account = AccountCredential(
            user_id="u1",
            password="p1",
            org_code="00003500",
            remark="运维组",
        )
        row = _make_row(1, account, {"status": "success"})
        self.assertEqual(row["remark"], "运维组")

    def test_missing_password_raises(self):
        params = self._params()
        params["登录信息"] = [{"用户编号": "u1"}]
        with self.assertRaises(ValueError):
            config_for_entry("intranet", params)

    def test_plan_work_items_returns_one_batch(self):
        items = plan_work_items("intranet", self._params())
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["batch"], "account_check")
        self.assertEqual(items[0]["account_count"], 2)

    def test_single_top_level_credentials_supported(self):
        params = {
            "基础文件夹路径": r"D:\RPA",
            "用户编号": "u1",
            "用户密码": "p1",
        }
        config = config_for_entry("intranet", params)
        self.assertEqual(len(config.accounts), 1)
        self.assertEqual(config.accounts[0].org_code, "")


class Ty01ReportTest(unittest.TestCase):
    def test_report_only_abnormal_and_escaped(self):
        rows = [
            {
                "user_id": "u<1>",
                "org_code": "",
                "status": "invalid_credentials",
                "message": "用户名或密码错误",
                "raw_message": "用户名或密码错误",
                "checked_at": "2026-12-16 10:00:00",
            },
            {
                "user_id": "u2",
                "org_code": "00003500",
                "status": "success",
                "message": "登录成功",
                "raw_message": "",
                "checked_at": "2026-12-16 10:00:01",
            },
            {
                "user_id": "u3",
                "org_code": "00003500",
                "status": "unknown_error",
                "message": "<script>alert(1)</script>",
                "raw_message": "<script>alert(1)</script>",
                "checked_at": "2026-12-16 10:00:02",
            },
        ]
        html = build_report_html(rows, generated_at="2026-12-16 10:01:00")
        self.assertIn("共检测 <b>3</b> 个账号", html)
        self.assertIn('异常 <b class="abnormal">2</b>', html)
        self.assertNotIn("u2", html)
        self.assertIn("u&lt;1&gt;", html)
        self.assertNotIn("<script>alert(1)</script>", html)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html)

    def test_no_abnormal(self):
        html = build_report_html(
            [{"user_id": "u1", "status": "success"}],
            generated_at="2026-12-16 10:01:00",
        )
        self.assertIn("本次未发现异常账号", html)
        self.assertNotIn("<table>", html)
        self.assertEqual(
            abnormal_reason("invalid_credentials", "用户名或密码错误", "用户名或密码错误"),
            "用户名或密码错误",
        )
        self.assertIn(
            "账号已锁定",
            abnormal_reason("account_locked", "", "密码错误次数过多，账号已锁定"),
        )

    def test_remark_column_only_when_present(self):
        rows = [
            {
                "user_id": "u1",
                "org_code": "",
                "remark": "张三<备注>",
                "status": "invalid_credentials",
                "message": "用户名或密码错误",
                "raw_message": "",
                "checked_at": "2026-12-16 10:00:00",
            }
        ]
        html = build_report_html(rows, generated_at="2026-12-16 10:01:00")
        self.assertIn("<th>备注</th>", html)
        self.assertIn("张三&lt;备注&gt;", html)

        html_without = build_report_html(
            [
                {
                    "user_id": "u1",
                    "status": "invalid_credentials",
                    "message": "用户名或密码错误",
                }
            ],
            generated_at="2026-12-16 10:01:00",
        )
        self.assertNotIn("<th>备注</th>", html_without)


class MailHtmlBodyTest(unittest.TestCase):
    def test_notify_passes_html_body(self):
        from sudi_rpa.platforms.xinyidai import mail_notify

        fake_client = mock.Mock()
        with mock.patch.object(
            mail_notify, "make_mail_client", return_value=fake_client
        ):
            result = mail_notify.notify(
                {
                    "title": "测试",
                    "msg": "纯文本",
                    "html": "<b>HTML</b>",
                    "receiver_email": "a@example.com",
                },
                mail={"address": "sender@example.com", "password": ""},
            )
        self.assertTrue(result["success"])
        kwargs = fake_client.send.call_args.kwargs
        self.assertEqual(kwargs["body_text"], "纯文本")
        self.assertEqual(kwargs["body_html"], "<b>HTML</b>")


class RunBatchOutcomeTest(unittest.TestCase):
    def setUp(self):
        base = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(base, exist_ok=True)
        self._tmp = os.path.join(base, uuid.uuid4().hex)
        os.makedirs(self._tmp)

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _config(self, work_dir, *, targets=("a@example.com",)):
        from sudi_rpa.scenarios.ty_01._config import IntranetConfig

        return IntranetConfig(
            work_dir=work_dir,
            root_dir=work_dir,
            accounts=(),
            target_emails=tuple(targets),
            send_mail=bool(targets),
            interval_seconds=0,
        )

    def test_abnormal_sends_html_mail_and_saves_report(self):
        from sudi_rpa.scenarios.ty_01 import _intranet as intranet_mod

        rows = [
            {
                "user_id": "u1",
                "org_code": "",
                "status": "invalid_credentials",
                "message": "用户名或密码错误",
                "raw_message": "用户名或密码错误",
                "checked_at": "2026-12-16 10:00:00",
            }
        ]
        with mock.patch.object(intranet_mod, "check_accounts", return_value=(rows, "")), mock.patch.object(
            intranet_mod,
            "_send_mail",
            return_value={"success": True, "sent": ["a@example.com"], "failed": []},
        ) as send:
            config = self._config(self._tmp)
            outcome = intranet_mod._run_batch(config)
        self.assertTrue(outcome["ok"])
        self.assertEqual(outcome["ferry_status"], "sent")
        report_path = os.path.join(outcome["work_dir"], "账号检测结果.html")
        self.assertTrue(os.path.isfile(report_path))
        html_text = send.call_args.args[1]
        self.assertIn("用户名或密码错误", html_text)
        self.assertNotIn("p1", html_text)

    def test_no_abnormal_does_not_send_mail(self):
        from sudi_rpa.scenarios.ty_01 import _intranet as intranet_mod

        rows = [
            {
                "user_id": "u1",
                "org_code": "",
                "status": "success",
                "message": "登录成功",
                "raw_message": "",
                "checked_at": "2026-12-16 10:00:00",
            }
        ]
        with mock.patch.object(
            intranet_mod, "check_accounts", return_value=(rows, "")
        ), mock.patch.object(intranet_mod, "_send_mail") as send:
            config = self._config(self._tmp)
            outcome = intranet_mod._run_batch(config)
        self.assertTrue(outcome["ok"])
        self.assertEqual(outcome["ferry_status"], "skipped_no_abnormal")
        send.assert_not_called()

    def test_abnormal_without_target_is_config_error(self):
        from sudi_rpa.scenarios.ty_01 import _intranet as intranet_mod

        rows = [
            {
                "user_id": "u1",
                "org_code": "",
                "status": "account_locked",
                "message": "账号已锁定",
                "raw_message": "账号已锁定",
                "checked_at": "2026-12-16 10:00:00",
            }
        ]
        with mock.patch.object(
            intranet_mod, "check_accounts", return_value=(rows, "")
        ), mock.patch.object(intranet_mod, "_send_mail") as send:
            config = self._config(self._tmp, targets=())
            outcome = intranet_mod._run_batch(config)
        self.assertFalse(outcome["ok"])
        self.assertEqual(outcome["code"], "config_error")
        self.assertEqual(outcome["ferry_status"], "skipped_no_receiver")
        send.assert_not_called()


class ProbeLoginTest(unittest.TestCase):
    """用桩替换浏览器/OCR/延时，验证结构化探测分支。"""

    @classmethod
    def setUpClass(cls):
        ocr_mod = types.ModuleType("sudi_rpa.platforms.xinyidai.ocr")
        ocr_mod.universal_validate = lambda img_path="": "1234"
        with mock.patch.dict(
            sys.modules,
            {"sudi_rpa.platforms.xinyidai.ocr": ocr_mod},
        ):
            login_mod = importlib.import_module("sudi_rpa.platforms.xinyidai.login")

        cls.login = login_mod

    @classmethod
    def tearDownClass(cls):
        # 测试里为了不依赖 cv2/PIL 使用了 OCR 桩；结束后移除缓存，避免污染其他测试。
        sys.modules.pop("sudi_rpa.platforms.xinyidai.login", None)

    def setUp(self):
        l = self.login
        patches = [
            mock.patch.object(l, "login_fill_credentials"),
            mock.patch.object(l, "login_captcha_to_temp", return_value="captcha.png"),
            mock.patch.object(l, "universal_validate", return_value="1234"),
            mock.patch.object(l, "login_fill_security"),
            mock.patch.object(l, "login_click"),
            mock.patch.object(l, "login_force_offline_present", return_value=False),
            mock.patch.object(l, "login_password_change_present", return_value=False),
            mock.patch.object(l.time, "sleep"),
        ]
        self._patches = patches
        for patch in patches:
            patch.start()
        self.addCleanup(self._stop_patches)

    def _stop_patches(self):
        for patch in self._patches:
            patch.stop()

    def test_invalid_credentials_returns_structured_status(self):
        l = self.login
        with mock.patch.object(
            l,
            "_detect_login_error",
            return_value=("invalid_credentials", "用户名或密码错误"),
        ):
            result = l.probe_login("u1", "bad")
        self.assertEqual(result["status"], "invalid_credentials")
        self.assertFalse(result["ok"])
        self.assertFalse(result["authenticated"])
        self.assertEqual(result["raw_message"], "用户名或密码错误")
        self.assertEqual(result["captcha_attempts"], 1)

    def test_no_org_code_only_checks_authentication(self):
        l = self.login
        with mock.patch.object(l, "_detect_login_error", return_value=("", "")), (
            mock.patch.object(l, "_post_login_page_present", return_value=True)
        ):
            result = l.probe_login("u1", "p1")
        self.assertEqual(result["status"], "success")
        self.assertTrue(result["ok"])
        self.assertTrue(result["authenticated"])
        self.assertFalse(result["org_checked"])
        self.assertIsNone(result["org_ok"])

    def test_org_code_checked_and_confirmed(self):
        l = self.login
        with mock.patch.object(l, "_detect_login_error", return_value=("", "")), (
            mock.patch.object(l, "login_org_selected", side_effect=[False, True])
        ), mock.patch.object(l, "login_org_present", return_value=True), (
            mock.patch.object(l, "login_click_org", return_value="OK")
        ):
            result = l.probe_login("u1", "p1", org_code="00003500")
        self.assertEqual(result["status"], "success")
        self.assertTrue(result["org_checked"])
        self.assertTrue(result["org_ok"])

    def test_captcha_error_retries(self):
        l = self.login
        with mock.patch.object(
            l,
            "_detect_login_error",
            side_effect=[
                ("captcha_error", "验证码错误"),
                ("", ""),
                ("", ""),
            ],
        ), mock.patch.object(l, "_post_login_page_present", return_value=True):
            result = l.probe_login("u1", "p1")
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["captcha_attempts"], 2)


if __name__ == "__main__":
    unittest.main()
