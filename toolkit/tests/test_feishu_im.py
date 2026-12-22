# -*- coding: utf-8 -*-
"""飞书 IM 单测：文本分片、文件上传+发送、群消息翻页。"""
from __future__ import annotations

import json
import unittest

from rpa_toolkit.config import FeishuConfig
from rpa_toolkit.exc import ConfigError
from rpa_toolkit.feishu.im import FeishuIM
from rpa_toolkit.http import FeishuHTTP
from rpa_toolkit.tests.fake import FakeSession, ok, token_response
from rpa_toolkit.tests.helpers import temp_dir


def build_im(app_id, handler, chat_id="oc_room"):
    config = FeishuConfig(app_id=app_id, app_secret="s", chat_id=chat_id)
    return FeishuIM(config, http=FeishuHTTP(config, session=FakeSession(handler)))


def basic_handler(extra=None):
    def handler(method, url, kwargs):
        if "tenant_access_token" in url:
            return token_response()
        if extra:
            result = extra(method, url, kwargs)
            if result is not None:
                return result
        if method == "POST" and url.endswith("/im/v1/files"):
            return ok({"data": {"file_key": "fk_1"}})
        if method == "POST" and url.endswith("/im/v1/images"):
            return ok({"data": {"image_key": "img_1"}})
        if method == "POST" and url.endswith("/im/v1/messages"):
            return ok({"data": {"message_id": "om_1"}})
        raise AssertionError(f"未路由：{method} {url}")

    return handler


class TestSendText(unittest.TestCase):
    def test_single_message_payload(self):
        session = FakeSession(basic_handler())
        im = FeishuIM(
            FeishuConfig(app_id="cli_im_1", app_secret="s", chat_id="oc_room"),
            http=FeishuHTTP(FeishuConfig(app_id="cli_im_1", app_secret="s", chat_id="oc_room"), session=session),
        )
        im.send_text("跑完了")

        calls = session.find("POST", "/im/v1/messages")
        self.assertEqual(len(calls), 1)
        body = calls[0]["json"]
        self.assertEqual(body["msg_type"], "text")
        self.assertEqual(body["receive_id"], "oc_room")
        self.assertEqual(json.loads(body["content"])["text"], "跑完了")
        self.assertEqual(calls[0]["params"], {"receive_id_type": "chat_id"})

    def test_long_text_is_chunked(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_2", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))

        im.send_text("\n".join("第%d行" % i for i in range(100)), max_chars=60)

        calls = session.find("POST", "/im/v1/messages")
        self.assertGreater(len(calls), 1)
        texts = [json.loads(call["json"]["content"])["text"] for call in calls]
        self.assertTrue(texts[0].startswith("（1/"))
        for text in texts:
            self.assertIn("/", text.splitlines()[0])

    def test_missing_chat_id_raises(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_3", app_secret="s", chat_id="")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))
        with self.assertRaises(ConfigError):
            im.send_text("x")


class TestSendFile(unittest.TestCase):
    def test_upload_then_send(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_4", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))

        from rpa_toolkit.tests.helpers import temp_dir

        with temp_dir("im") as folder:
            path = f"{folder}/结果.xlsx"
            with open(path, "wb") as handle:
                handle.write(b"PK\x03\x04")
            im.send_file(path)

        uploads = session.find("POST", "/im/v1/files")
        self.assertEqual(len(uploads), 1)
        self.assertEqual(uploads[0]["data"]["file_name"], "结果.xlsx")
        self.assertEqual(uploads[0]["data"]["file_type"], "stream")

        sends = session.find("POST", "/im/v1/messages")
        self.assertEqual(len(sends), 1)
        self.assertEqual(sends[0]["json"]["msg_type"], "file")
        self.assertEqual(json.loads(sends[0]["json"]["content"])["file_key"], "fk_1")

    def test_missing_file_raises(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_5", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))
        with self.assertRaises(FileNotFoundError):
            im.upload_file(r"D:\不存在的文件.xlsx")


class TestSendImage(unittest.TestCase):
    def test_upload_then_send_image_message(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_img", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))
        with temp_dir("im_img") as folder:
            path = f"{folder}/结果.png"
            with open(path, "wb") as handle:
                handle.write(b"\x89PNG\r\n\x1a\n")
            im.send_image(path)

        uploads = session.find("POST", "/im/v1/images")
        self.assertEqual(len(uploads), 1)
        self.assertEqual(uploads[0]["data"]["image_type"], "message")
        self.assertIn("image", uploads[0]["files"])

        sends = session.find("POST", "/im/v1/messages")
        self.assertEqual(len(sends), 1)
        self.assertEqual(sends[0]["json"]["msg_type"], "image")
        self.assertEqual(
            json.loads(sends[0]["json"]["content"])["image_key"], "img_1"
        )

    def test_missing_image_raises(self):
        session = FakeSession(basic_handler())
        config = FeishuConfig(app_id="cli_im_img2", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))
        with self.assertRaises(FileNotFoundError):
            im.upload_image(r"D:\不存在的图片.png")


class TestListMessages(unittest.TestCase):
    def test_pagination_and_file_filter(self):
        pages = {
            "": {
                "items": [
                    {"message_id": "m1", "msg_type": "text", "body": {"content": "{}"}},
                    {
                        "message_id": "m2",
                        "msg_type": "file",
                        "body": {"content": json.dumps({"file_key": "fk2", "file_name": "a.xlsx"})},
                    },
                ],
                "has_more": True,
                "page_token": "p2",
            },
            "p2": {
                "items": [
                    {
                        "message_id": "m3",
                        "msg_type": "file",
                        "body": {"content": json.dumps({"file_key": "fk3", "file_name": "b.xlsx"})},
                    }
                ],
                "has_more": False,
            },
        }

        def handler(method, url, kwargs):
            if "tenant_access_token" in url:
                return token_response()
            if method == "GET" and url.endswith("/im/v1/messages"):
                params = kwargs.get("params") or {}
                return ok({"data": pages[params.get("page_token", "")]})
            raise AssertionError(f"未路由：{method} {url}")

        session = FakeSession(handler)
        config = FeishuConfig(app_id="cli_im_6", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))

        messages = im.list_messages(only_file=True)

        self.assertEqual([m["message_id"] for m in messages], ["m2", "m3"])
        # 两页都请求过
        self.assertEqual(len(session.find("GET", "/im/v1/messages")), 2)

    def test_max_pages_limit(self):
        def handler(method, url, kwargs):
            if "tenant_access_token" in url:
                return token_response()
            return ok(
                {
                    "data": {
                        "items": [{"message_id": "m1", "msg_type": "file", "body": {"content": "{}"}}],
                        "has_more": True,
                        "page_token": "always_more",
                    }
                }
            )

        session = FakeSession(handler)
        config = FeishuConfig(app_id="cli_im_7", app_secret="s", chat_id="oc_room")
        im = FeishuIM(config, http=FeishuHTTP(config, session=session))

        messages = im.list_messages(max_pages=2)
        self.assertEqual(len(messages), 2)
        self.assertEqual(len(session.find("GET", "/im/v1/messages")), 2)


if __name__ == "__main__":
    unittest.main()
