# -*- coding: utf-8 -*-
"""邮件解析与附件单测（不连任何真实邮箱）。"""
from __future__ import annotations

import os
import unittest
from email import encoders
from email.header import Header
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

from rpa_toolkit.mail import (
    Attachment,
    MailClient,
    decode_mime_header,
    sanitize_filename,
    unique_path,
)
from rpa_toolkit.tests.helpers import temp_dir


def build_raw_message():
    """构造一封：GBK 主题 + GBK 正文 + UTF-8 中文附件名的邮件。"""
    message = MIMEMultipart()
    message["From"] = "数据平台 <data@example.com>"
    message["To"] = "me@example.com"
    message["Date"] = "Fri, 30 Oct 2026 09:00:00 +0800"
    message["Subject"] = Header("理赔质量通报（日）2026年10月", "gbk")
    message.attach(MIMEText("本期通报正文内容", "plain", "gbk"))

    part = MIMEBase("application", "vnd.ms-excel")
    part.set_payload(b"FAKE-XLSX-CONTENT")
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", "attachment", filename=("utf-8", "", "理赔质量通报.xlsx"))
    message.attach(part)
    return message.as_bytes()


class TestParse(unittest.TestCase):
    def setUp(self):
        self.parsed = MailClient.parse(build_raw_message(), uid="42")

    def test_subject_decoded(self):
        self.assertEqual(self.parsed.subject, "理赔质量通报（日）2026年10月")

    def test_sender_and_date(self):
        self.assertIn("data@example.com", self.parsed.sender)
        self.assertIn("2026", self.parsed.date)

    def test_body_charset(self):
        self.assertEqual(self.parsed.body_text, "本期通报正文内容")

    def test_attachment_name_and_content(self):
        self.assertEqual(len(self.parsed.attachments), 1)
        attachment = self.parsed.attachments[0]
        self.assertEqual(attachment.filename, "理赔质量通报.xlsx")
        self.assertEqual(attachment.content, b"FAKE-XLSX-CONTENT")

    def test_as_dict_is_backward_compatible(self):
        data = self.parsed.as_dict()
        self.assertEqual(data["id"], "42")
        self.assertIn("from", data)
        self.assertIn("body_text", data)
        self.assertIsInstance(data["attachments"][0]["content"], bytes)

    def test_body_not_treated_as_attachment(self):
        names = [item.filename for item in self.parsed.attachments]
        self.assertNotIn("body.txt", names)


class TestAttachmentSave(unittest.TestCase):
    def test_duplicate_names_get_suffix(self):
        attachment = Attachment("a.xlsx", "application/vnd.ms-excel", b"data")
        with temp_dir("t") as folder:
            first = attachment.save(folder)
            second = attachment.save(folder)
            self.assertNotEqual(first, second)
            self.assertTrue(os.path.exists(first))
            self.assertTrue(os.path.exists(second))

    def test_path_traversal_neutralised(self):
        attachment = Attachment("../../evil.xlsx", "application/vnd.ms-excel", b"data")
        with temp_dir("t") as folder:
            path = attachment.save(folder)
            self.assertEqual(os.path.dirname(path), folder)
            self.assertEqual(os.path.basename(path), "evil.xlsx")


class TestHelpers(unittest.TestCase):
    def test_sanitize_filename(self):
        self.assertEqual(sanitize_filename("a/b:c*.xlsx"), "b_c_.xlsx")
        self.assertEqual(sanitize_filename("../../x.xlsx"), "x.xlsx")
        self.assertEqual(sanitize_filename(""), "attachment")
        self.assertEqual(sanitize_filename(None, fallback="f.bin"), "f.bin")

    def test_unique_path(self):
        with temp_dir("t") as folder:
            path = os.path.join(folder, "a.txt")
            open(path, "w").close()
            self.assertEqual(os.path.basename(unique_path(path)), "a_1.txt")

    def test_decode_mime_header_multiple_segments(self):
        raw = "=?utf-8?b?5oql6KGo?= =?utf-8?b?5rGH5oql?="
        self.assertEqual(decode_mime_header(raw), "报表汇报")

    def test_decode_mime_header_plain(self):
        self.assertEqual(decode_mime_header("hello"), "hello")
        self.assertEqual(decode_mime_header(""), "")


class TestMailClientGuards(unittest.TestCase):
    def test_send_without_receiver_raises(self):
        from rpa_toolkit.config import MailConfig
        from rpa_toolkit.exc import ConfigError

        client = MailClient(
            MailConfig(smtp_host="h", smtp_port=25, smtp_sender="a", smtp_password="b")
        )
        with self.assertRaises(ConfigError):
            client.send("主题", "正文")

    def test_fetch_without_imap_port_raises(self):
        from rpa_toolkit.config import MailConfig
        from rpa_toolkit.exc import ConfigError

        client = MailClient(
            MailConfig(smtp_host="h", smtp_port=25, smtp_sender="a", smtp_password="b")
        )
        with self.assertRaises(ConfigError):
            client.fetch(subject="x")


if __name__ == "__main__":
    unittest.main()
