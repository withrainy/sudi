# -*- coding: utf-8 -*-
"""外网运行默认配置。

邮箱**服务器**写死于此；账号/密码由壳流程参数传入。
飞书：场景 ``FERRY_KEY`` + ``ferry_feishu``；凭据见本机 ``feishu_config.json``。

内网发信是 ``10.3.15.204:25``（见内网壳流程参数），与外网无关。
"""
from __future__ import annotations

from typing import Any

# 落盘根目录；实际目录为 ``{WORK_BASE}/{demand}``，如 D:\\RPA\\FZ-84
WORK_BASE = r"D:\RPA"

# 外网邮箱（mail.ems.com.cn）：SMTP 465 SSL / IMAP 993 SSL
MAIL_HOST = "mail.ems.com.cn"
MAIL_SMTP_PORT = 465
MAIL_IMAP_PORT = 993


def build_mail(address: str, password: str) -> dict[str, Any]:
    """账号密码 + 固定服务器 → MailClient 用 dict。"""
    return {
        "address": (address or "").strip(),
        "password": password if password is not None else "",
        "smtp_host": MAIL_HOST,
        "smtp_port": MAIL_SMTP_PORT,
        "smtp_security": "ssl",
        "imap_host": MAIL_HOST,
        "imap_port": MAIL_IMAP_PORT,
        "imap_security": "ssl",
    }
