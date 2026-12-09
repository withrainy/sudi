# -*- coding: utf-8 -*-
"""包级冒烟测试：所有模块可导入、``__all__`` 里的名字都存在。"""
from __future__ import annotations

import importlib
import pkgutil
import unittest

import rpa_toolkit


class TestPackageSurface(unittest.TestCase):
    def test_version(self):
        self.assertRegex(rpa_toolkit.__version__, r"^\d+\.\d+\.\d+$")

    def test_all_names_exist(self):
        missing = [name for name in rpa_toolkit.__all__ if not hasattr(rpa_toolkit, name)]
        self.assertEqual(missing, [], f"__all__ 里这些名字没有导出：{missing}")

    def test_every_submodule_imports(self):
        failures = []
        for module in pkgutil.walk_packages(
            rpa_toolkit.__path__, prefix="rpa_toolkit."
        ):
            if ".tests" in module.name:
                continue
            try:
                importlib.import_module(module.name)
            except Exception as exc:  # noqa: BLE001
                failures.append(f"{module.name}: {exc}")
        self.assertEqual(failures, [], "以下子模块导入失败：" + "; ".join(failures))

    def test_from_notify_info_builds_clients(self):
        mail, feishu = rpa_toolkit.from_notify_info(
            {
                "feishu_key": "cli_x",
                "feishu_secret": "s",
                "feishu_group_id": "oc_x",
                "SMTP_server": "mail.h",
                "SMTP_port": 465,
                "IMAP_port": 993,
                "SMTP_sender": "a@b.com",
                "SMTP_password": "p",
                "receiver_email": "",
            }
        )
        self.assertEqual(feishu.config.app_id, "cli_x")
        self.assertEqual(feishu.config.chat_id, "oc_x")
        self.assertEqual(mail.config.smtp_port, 465)
        self.assertEqual(mail.config.imap_port, 993)

    def test_feishu_requires_credentials(self):
        from rpa_toolkit import ConfigError, Feishu, FeishuConfig

        with self.assertRaises(ConfigError):
            Feishu(FeishuConfig())


if __name__ == "__main__":
    unittest.main()
