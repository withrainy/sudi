# -*- coding: utf-8 -*-
"""速递部署：mail / feishu dict + make_* 工厂。"""
from __future__ import annotations

import unittest

from rpa_toolkit import (
    ConfigError,
    make_feishu,
    make_mail_client,
    mail_config_from_mapping,
)
from rpa_toolkit.mail import imap_since_date


_MAIL_INTRANET = {
    "address": "rpa-intranet@local",
    "smtp_host": "10.3.15.204",
    "smtp_port": 25,
    "smtp_security": "none",
    "imap_host": "10.3.15.204",
    "imap_port": 993,
    "imap_security": "ssl",
    "password": "",
}

_MAIL_EXTRANET = {
    "address": "rpa@ems.com.cn",
    "smtp_host": "mail.ems.com.cn",
    "smtp_port": 465,
    "smtp_security": "ssl",
    "imap_host": "mail.ems.com.cn",
    "imap_port": 993,
    "imap_security": "ssl",
    "password": "",
}

_FEISHU = {
    "app_id": "cli_test",
    "app_secret": "sec_test",
    "chat_id": "oc_test",
}


class DeploymentConfigTests(unittest.TestCase):
    def test_intranet_style_allow_smtp_without_auth(self):
        cfg = mail_config_from_mapping(_MAIL_INTRANET).replace(receiver="ops@example.com")
        self.assertTrue(cfg.allow_smtp_without_auth)
        cfg.validate_for_send()
        cfg.validate_for_fetch()

    def test_extranet_style_requires_password(self):
        cfg = mail_config_from_mapping(_MAIL_EXTRANET)
        self.assertFalse(cfg.allow_smtp_without_auth)
        with self.assertRaises(ConfigError):
            cfg.replace(receiver="ops@example.com").validate_for_send()
        with self.assertRaises(ConfigError):
            cfg.validate_for_fetch()
        cfg = mail_config_from_mapping({**_MAIL_EXTRANET, "password": "secret"}).replace(
            receiver="ops@example.com"
        )
        cfg.validate_for_send()
        cfg.validate_for_fetch()

    def test_make_mail_client(self):
        client = make_mail_client(_MAIL_INTRANET)
        self.assertTrue(client.config.allow_smtp_without_auth)

    def test_make_feishu_from_dict(self):
        feishu = make_feishu(_FEISHU)
        self.assertEqual(feishu.config.app_id, "cli_test")
        self.assertEqual(feishu.config.chat_id, "oc_test")

    def test_mail_config_none(self):
        with self.assertRaises(ConfigError):
            mail_config_from_mapping(None)  # type: ignore[arg-type]

    def test_imap_since_date(self):
        import datetime as dt

        self.assertEqual(imap_since_date(dt.date(2026, 3, 1)), "01-Mar-2026")


if __name__ == "__main__":
    unittest.main()