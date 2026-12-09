# -*- coding: utf-8 -*-
"""收信流程单测：用假 IMAP 连接验证「服务端搜索 → 本地兜底」与附件过滤。

不连任何真实邮箱。
"""
from __future__ import annotations

import imaplib
import unittest
from email.header import Header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

from rpa_toolkit.config import MailConfig
from rpa_toolkit.mail import MailClient


def make_message(subject: str, body: str = "正文", attachment: bool = False) -> bytes:
    message = MIMEMultipart()
    message["From"] = "sender@example.com"
    message["Subject"] = Header(subject, "utf-8")
    message.attach(MIMEText(body, "plain", "utf-8"))
    if attachment:
        from email import encoders
        from email.mime.base import MIMEBase

        part = MIMEBase("application", "octet-stream")
        part.set_payload(b"DATA")
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", "attachment", filename="x.xlsx")
        message.attach(part)
    return message.as_bytes()


class FakeIMAP:
    """只实现流程用到的那几个方法。"""

    def __init__(self, messages, search_supported=False, search_uids=b""):
        self.messages = messages  # {b"1": raw}
        self.search_supported = search_supported
        self.search_uids = search_uids
        self.selected = None
        self.readonly = None
        self.search_calls = []
        self.logged_out = False

    def login(self, user, password):
        return "OK", [b"LOGIN completed"]

    def select(self, mailbox="INBOX", readonly=False):
        self.selected = mailbox
        self.readonly = readonly
        return "OK", [b"1"]

    def search(self, *args):
        self.search_calls.append(args)
        if args == (None, "ALL") or args == (None, "UNSEEN"):
            return "OK", [b" ".join(sorted(self.messages.keys(), key=int))]
        if not self.search_supported:
            raise imaplib.IMAP4.error("SEARCH charset not supported")
        return "OK", [self.search_uids]

    def fetch(self, uid, spec):
        key = uid if isinstance(uid, bytes) else str(uid).encode()
        if key not in self.messages:
            return "NO", [None]
        raw = self.messages[key]
        return "OK", [(b"1 (RFC822 {%d}" % len(raw), raw)]

    def logout(self):
        self.logged_out = True
        return "BYE", [b"logout"]

    def uid(self, command, *args):
        cmd = str(command).upper()
        if cmd == "SEARCH":
            return self.search(*args)
        if cmd == "FETCH":
            if len(args) >= 2:
                return self.fetch(args[0], args[1])
            return "NO", [None]
        raise imaplib.IMAP4.error(cmd)


class FakeIMAPMailClient(MailClient):
    """把连接换成 FakeIMAP。"""

    def __init__(self, config, fake):
        super().__init__(config)
        self.fake = fake
        self.connect_calls = 0

    def _imap_connect(self, config):
        self.connect_calls += 1
        return self.fake


def config(**kwargs):
    base = dict(
        smtp_host="mail.example.com",
        smtp_port=25,
        imap_port=993,
        smtp_sender="a@example.com",
        smtp_password="pwd",
    )
    base.update(kwargs)
    return MailConfig(**base)


class TestFetchFallback(unittest.TestCase):
    def test_server_search_fails_so_auto_scans_recent(self):
        target = "理赔质量通报2026-10"
        messages = {
            b"1": make_message("无关主题"),
            b"2": make_message(target),
        }
        fake = FakeIMAP(messages, search_supported=False)
        client = FakeIMAPMailClient(config(), fake)

        found = client.fetch(subject=target, limit=1)

        self.assertEqual(len(found), 1)
        self.assertEqual(found[0].subject, target)
        # 先试过服务端 UTF-8 搜索，失败后回退
        self.assertTrue(any(call[0] == "UTF-8" for call in fake.search_calls))
        self.assertIn((None, "ALL"), fake.search_calls)
        self.assertTrue(fake.logged_out)

    def test_server_search_supported_is_used(self):
        target = "周通报2026-10"
        messages = {b"7": make_message(target)}
        fake = FakeIMAP(messages, search_supported=True, search_uids=b"7")
        client = FakeIMAPMailClient(config(), fake)

        found = client.fetch(subject=target, limit=1)

        self.assertEqual(len(found), 1)
        self.assertEqual(found[0].subject, target)
        # 服务端已给结果，不应再扫全表
        self.assertNotIn((None, "ALL"), fake.search_calls)

    def test_no_subject_returns_latest(self):
        messages = {
            b"1": make_message("最早"),
            b"2": make_message("中间"),
            b"3": make_message("最新"),
        }
        fake = FakeIMAP(messages)
        client = FakeIMAPMailClient(config(), fake)

        found = client.fetch(limit=2)

        self.assertEqual([m.subject for m in found], ["最新", "中间"])

    def test_with_attachments_only(self):
        messages = {
            b"1": make_message("无附件"),
            b"2": make_message("有附件", attachment=True),
        }
        fake = FakeIMAP(messages)
        client = FakeIMAPMailClient(config(), fake)

        found = client.fetch(limit=1, with_attachments_only=True)

        self.assertEqual(len(found), 1)
        self.assertEqual(found[0].subject, "有附件")
        self.assertEqual(found[0].attachments[0].filename, "x.xlsx")

    def test_fetch_one_returns_none_when_no_match(self):
        fake = FakeIMAP({b"1": make_message("别的")})
        client = FakeIMAPMailClient(config(), fake)
        self.assertIsNone(client.fetch_one(subject="根本不存在的主题"))

    def test_select_is_readonly(self):
        fake = FakeIMAP({b"1": make_message("x")})
        client = FakeIMAPMailClient(config(), fake)
        client.fetch(limit=1)
        self.assertTrue(fake.readonly)


if __name__ == "__main__":
    unittest.main()
