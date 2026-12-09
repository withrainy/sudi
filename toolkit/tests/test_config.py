# -*- coding: utf-8 -*-
"""配置对象单测：老字典兼容性、端口语义、收件人解析。"""
from __future__ import annotations

import unittest
import warnings

from rpa_toolkit.config import FeishuConfig, MailConfig, split_notify_info
from rpa_toolkit.exc import ConfigError


class TestFeishuConfig(unittest.TestCase):
    def test_from_mapping_app_style(self):
        cfg = FeishuConfig.from_mapping(
            {
                "app_id": "cli_a",
                "app_secret": "sec",
                "doc_id": "doc1",
                "sheet_id": "tbl1",
                "group_id": "oc_1",
                "folder_token": "fld",
            }
        )
        self.assertEqual(cfg.app_id, "cli_a")
        self.assertEqual(cfg.chat_id, "oc_1")
        self.assertEqual(cfg.doc_id, "doc1")
        self.assertEqual(cfg.sheet_id, "tbl1")
        self.assertEqual(cfg.folder_token, "fld")

    def test_from_mapping_legacy_feishu_key(self):
        """理赔类应用用的是 feishu_key / feishu_secret / feishu_group_id。"""
        cfg = FeishuConfig.from_mapping(
            {
                "feishu_key": "cli_legacy",
                "feishu_secret": "sec",
                "feishu_group_id": "oc_legacy",
            }
        )
        self.assertEqual(cfg.app_id, "cli_legacy")
        self.assertEqual(cfg.app_secret, "sec")
        self.assertEqual(cfg.chat_id, "oc_legacy")

    def test_validate_requires_credentials(self):
        with self.assertRaises(ConfigError):
            FeishuConfig().validate()
        with self.assertRaises(ConfigError):
            FeishuConfig(app_id="a").validate()

    def test_base_url_normalized(self):
        cfg = FeishuConfig(app_id="a", app_secret="b", base_url="https://example.com/open-apis/")
        self.assertEqual(cfg.base_url, "https://example.com/open-apis")


class TestMailConfig(unittest.TestCase):
    def test_smtp_ssl_port(self):
        cfg = MailConfig(smtp_host="h", smtp_port=465, imap_port=993)
        self.assertTrue(cfg.resolved_smtp_ssl)
        self.assertFalse(cfg.resolved_smtp_starttls)
        self.assertTrue(cfg.resolved_imap_ssl)

    def test_smtp_starttls_port(self):
        cfg = MailConfig(smtp_host="h", smtp_port=587, imap_port=143)
        self.assertFalse(cfg.resolved_smtp_ssl)
        self.assertTrue(cfg.resolved_smtp_starttls)
        self.assertFalse(cfg.resolved_imap_ssl)
        self.assertTrue(cfg.resolved_imap_starttls)

    def test_plain_port(self):
        cfg = MailConfig(smtp_host="h", smtp_port=25, imap_port=993)
        self.assertFalse(cfg.resolved_smtp_ssl)
        self.assertFalse(cfg.resolved_smtp_starttls)

    def test_legacy_mapping_keys(self):
        cfg = MailConfig.from_mapping(
            {
                "SMTP_server": "mail.ems.com.cn",
                "SMTP_port": 25,
                "IMAP_port": 993,
                "SMTP_sender": "a@b.com",
                "SMTP_password": "pwd",
                "receiver_email": "x@y.com",
            }
        )
        self.assertEqual(cfg.smtp_host, "mail.ems.com.cn")
        self.assertEqual(cfg.smtp_port, 25)
        self.assertEqual(cfg.imap_port, 993)
        self.assertEqual(cfg.receiver, "x@y.com")
        # 关键：SMTP 与 IMAP 端口不再混用
        self.assertFalse(cfg.resolved_smtp_ssl)
        self.assertTrue(cfg.resolved_imap_ssl)

    def test_missing_imap_port_falls_back_with_warning(self):
        """老配置没有 IMAP_port 时回退到 SMTP_port，但必须告警。"""
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            cfg = MailConfig.from_mapping(
                {"SMTP_server": "h", "SMTP_port": 993, "SMTP_sender": "a", "SMTP_password": "b"}
            )
        self.assertEqual(cfg.imap_port, 993)
        self.assertTrue(caught, "缺少 IMAP_port 应当发出警告")

    def test_receiver_parsing(self):
        self.assertEqual(MailConfig(receiver="a@b.com").receiver, "a@b.com")
        self.assertEqual(
            MailConfig(receiver="a@b.com, c@d.com").receiver, ["a@b.com", "c@d.com"]
        )
        self.assertEqual(MailConfig(receiver=["a@b.com"]).receiver, ["a@b.com"])
        self.assertEqual(MailConfig.recipients_of("a@b.com"), ["a@b.com"])
        self.assertEqual(MailConfig.recipients_of(["a", "b"]), ["a", "b"])

    def test_imap_host_defaults_to_smtp_host(self):
        cfg = MailConfig(smtp_host="mail.example.com", smtp_port=25, imap_port=993)
        self.assertEqual(cfg.imap_host, "mail.example.com")

    def test_validate_for_fetch_explains_port_mixup(self):
        with self.assertRaises(ConfigError) as ctx:
            MailConfig(smtp_host="h", smtp_port=25).validate_for_fetch()
        self.assertIn("IMAP", str(ctx.exception))

    def test_validate_for_send_requires_receiver(self):
        cfg = MailConfig(
            smtp_host="h",
            smtp_port=25,
            smtp_sender="a",
            smtp_password="b",
        )
        with self.assertRaises(ConfigError):
            cfg.validate_for_send()


class TestSplitNotifyInfo(unittest.TestCase):
    def test_split(self):
        mail, feishu = split_notify_info(
            {
                "feishu_key": "cli_x",
                "feishu_secret": "s",
                "feishu_group_id": "oc_x",
                "SMTP_server": "mail.h",
                "SMTP_port": 25,
                "IMAP_port": 993,
                "SMTP_sender": "a@b.com",
                "SMTP_password": "p",
            }
        )
        self.assertEqual(feishu.app_id, "cli_x")
        self.assertEqual(feishu.chat_id, "oc_x")
        self.assertEqual(mail.smtp_host, "mail.h")
        self.assertEqual(mail.imap_port, 993)


if __name__ == "__main__":
    unittest.main()
