# -*- coding: utf-8 -*-
"""摆渡邮件基础设施：主题匹配、摘要列举、附件摘要。"""
from __future__ import annotations

import imaplib
import unittest
from email.header import Header
from email.mime.text import MIMEText

from rpa_toolkit.config import MailConfig
from rpa_toolkit.mail import (
    Attachment,
    EmailMessage,
    MailClient,
    subject_matches,
)
from rpa_toolkit.tests.test_mail_fetch import FakeIMAP, make_message


class FakeFerryClient(MailClient):
    def __init__(self, fake: FakeIMAP):
        super().__init__(
            MailConfig(
                smtp_host="x",
                smtp_port=25,
                imap_port=993,
                smtp_sender="a@x",
                smtp_password="p",
            )
        )
        self.fake = fake

    def _imap_connect(self, config):
        return self.fake


class SubjectMatchTests(unittest.TestCase):
    def test_contains_and_equals(self):
        self.assertTrue(subject_matches("[84-FZ]", "[84-FZ][A][RESULT]"))
        self.assertFalse(subject_matches("[84-FZ][A]", "[84-FZ][B]", mode="equals"))
        self.assertTrue(
            subject_matches("[84-FZ][A]", "[84-FZ][A]", mode="equals")
        )


class AttachmentDigestTests(unittest.TestCase):
    def test_payload_digest_stable(self):
        msg = EmailMessage(
            attachments=[
                Attachment(filename="a.xlsx", content=b"111", content_type="application/octet-stream"),
                Attachment(filename="b.xlsx", content=b"222", content_type="application/octet-stream"),
            ]
        )
        d1 = msg.attachment_payload_digest()
        d2 = msg.attachment_payload_digest()
        self.assertEqual(d1, d2)
        self.assertEqual(len(d1), 64)


class ListUidSummariesTests(unittest.TestCase):
    def test_lists_newest_first_and_respects_limit(self):
        messages = {
            b"1": make_message("[84-FZ] old"),
            b"2": make_message("noise"),
            b"3": make_message("[84-FZ] new"),
        }
        fake = FakeIMAP(messages)
        client = FakeFerryClient(fake)

        items = client.list_uid_summaries(subject="[84-FZ]", limit=10, order="uid_desc")

        self.assertEqual([x.subject for x in items], ["[84-FZ] new", "[84-FZ] old"])
        self.assertTrue(fake.readonly)

    def test_equals_mode(self):
        target = "[84-FZ][A][2026-11-13~2026-11-19][RESULT]"
        messages = {
            b"1": make_message(target),
            b"2": make_message(target + " extra"),
        }
        fake = FakeIMAP(messages)
        client = FakeFerryClient(fake)

        items = client.list_uid_summaries(subject=target, subject_mode="equals", limit=5)

        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].subject, target)


if __name__ == "__main__":
    unittest.main()