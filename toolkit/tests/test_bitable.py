# -*- coding: utf-8 -*-
"""多维表格单测，重点是**翻页**（老代码超过 200 行就会重复插入）。"""
from __future__ import annotations

import unittest

from rpa_toolkit.config import FeishuConfig
from rpa_toolkit.exc import FeishuAPIError
from rpa_toolkit.feishu.bitable import FeishuBitable, cell_text
from rpa_toolkit.http import FeishuHTTP
from rpa_toolkit.tests.fake import FakeSession, ok, token_response

APP = "cli_bitable_test"
TABLE = "tblTEST"


def build_bitable(session, app_id=APP):
    config = FeishuConfig(app_id=app_id, app_secret="sec", chat_id="oc_x")
    http = FeishuHTTP(config, session=session)
    return FeishuBitable(config, http=http)


def handler_factory(pages, fields, create_field_calls=None):
    """pages: [第一页 items, 第二页 items]"""

    def handler(method, url, kwargs):
        if "tenant_access_token" in url:
            return token_response()
        if "batch_create" in url:
            return ok({"data": {"records": [{"record_id": "new"}]}})
        if "batch_update" in url:
            return ok({"data": {"records": kwargs.get("json", {}).get("records", [])}})
        if method == "GET" and "/records" in url:
            params = kwargs.get("params") or {}
            if params.get("page_token") == "p2":
                return ok({"data": {"items": pages[1], "has_more": False}})
            return ok(
                {"data": {"items": pages[0], "has_more": True, "page_token": "p2"}}
            )
        if method == "POST" and url.endswith("/fields"):
            if create_field_calls is not None:
                create_field_calls.append(kwargs.get("json"))
            return ok({"data": {"field": {"field_name": "x"}}})
        if method == "GET" and url.endswith("/fields"):
            return ok({"data": {"items": fields, "has_more": False}})
        raise AssertionError(f"未路由：{method} {url}")

    return handler


class TestUpsertPagination(unittest.TestCase):
    """核心回归：第二页里的记录必须被认出来，否则会重复新增。"""

    def test_record_on_second_page_is_updated_not_created(self):
        pages = [
            [
                {"record_id": "recA", "fields": {"业务名称": [{"text": "A", "type": "text"}]}},
                {"record_id": "recB", "fields": {"业务名称": [{"text": "B", "type": "text"}]}},
            ],
            [
                {"record_id": "recC", "fields": {"业务名称": [{"text": "C", "type": "text"}]}},
            ],
        ]
        session = FakeSession(handler_factory(pages, [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_page_test")

        result = bitable.upsert(
            [
                {"fields": {"业务名称": "A"}},
                {"fields": {"业务名称": "C"}},
                {"fields": {"业务名称": "D"}},
            ],
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
        )

        self.assertEqual(sorted(result.updated), ["A", "C"])
        self.assertEqual(result.created, ["D"])

        create_calls = session.find("POST", "batch_create")
        self.assertEqual(len(create_calls), 1)
        created = create_calls[0]["json"]["records"]
        self.assertEqual([item["fields"]["业务名称"] for item in created], ["D"])

        update_calls = session.find("POST", "batch_update")
        self.assertEqual(len(update_calls), 1)
        updated_ids = sorted(item["record_id"] for item in update_calls[0]["json"]["records"])
        self.assertEqual(updated_ids, ["recA", "recC"])

    def test_second_page_is_actually_requested(self):
        pages = [[], []]
        session = FakeSession(handler_factory(pages, [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_page_test2")
        bitable.records(app_token="app1", table_id=TABLE)
        record_calls = session.find("GET", "/records")
        self.assertEqual(len(record_calls), 2)
        self.assertEqual(record_calls[1]["params"].get("page_token"), "p2")


class TestUpsertBehaviour(unittest.TestCase):
    def test_missing_field_is_created(self):
        created_fields = []
        session = FakeSession(
            handler_factory([[], []], [{"field_name": "业务名称"}], created_fields)
        )
        bitable = build_bitable(session, app_id="cli_field_test")
        bitable.upsert(
            [{"fields": {"业务名称": "A", "新列": 1}}],
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
        )
        self.assertEqual(len(created_fields), 1)
        self.assertEqual(created_fields[0]["field_name"], "新列")
        self.assertEqual(created_fields[0]["type"], 1)

    def test_empty_primary_key_is_reported_not_written(self):
        session = FakeSession(handler_factory([[], []], [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_empty_test")
        result = bitable.upsert(
            [{"fields": {"业务名称": ""}}, {"fields": {"业务名称": "B"}}],
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
        )
        self.assertEqual(result.failed_count, 1)
        self.assertIn("为空", result.failed[0]["reason"])
        self.assertNotIn("", result.created)

    def test_primary_field_missing_raises(self):
        from rpa_toolkit.exc import ConfigError

        session = FakeSession(handler_factory([[], []], []))
        bitable = build_bitable(session, app_id="cli_raise_test")
        with self.assertRaises(ConfigError):
            bitable.upsert(
                [{"fields": {"别的列": 1}}],
                primary_field="业务名称",
                app_token="app1",
                table_id=TABLE,
            )

    def test_numeric_primary_key_matches_text_cell(self):
        """表里主键是数字 1.0，写入用字符串 "1"，应当认作同一条。"""
        pages = [
            [{"record_id": "rec1", "fields": {"业务名称": 1.0}}],
            [],
        ]
        session = FakeSession(handler_factory(pages, [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_num_test")
        result = bitable.upsert(
            [{"fields": {"业务名称": "1"}}],
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
        )
        self.assertEqual(result.updated, ["1"])
        self.assertEqual(result.created, [])

    def test_batch_create_chunking(self):
        session = FakeSession(handler_factory([[], []], [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_chunk_test")
        records = [{"fields": {"业务名称": f"k{i}"}} for i in range(5)]
        bitable.upsert(
            records,
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
            chunk_size=2,
        )
        self.assertEqual(len(session.find("POST", "batch_create")), 3)

    def test_duplicate_keys_warns(self):
        pages = [
            [
                {"record_id": "r1", "fields": {"业务名称": "A"}},
                {"record_id": "r2", "fields": {"业务名称": "A"}},
            ],
            [],
        ]
        session = FakeSession(handler_factory(pages, [{"field_name": "业务名称"}]))
        bitable = build_bitable(session, app_id="cli_dup_test")
        result = bitable.upsert(
            [{"fields": {"业务名称": "A"}}],
            primary_field="业务名称",
            app_token="app1",
            table_id=TABLE,
        )
        self.assertTrue(any("重复" in item for item in result.warnings))


class TestCellText(unittest.TestCase):
    def test_variants(self):
        self.assertEqual(cell_text("abc"), "abc")
        self.assertEqual(cell_text(12), "12")
        self.assertEqual(cell_text(1.0), "1")
        self.assertEqual(cell_text(1.5), "1.5")
        self.assertEqual(cell_text(None), "")
        self.assertEqual(cell_text(True), "true")
        self.assertEqual(cell_text([{"text": "A", "type": "text"}]), "A")
        self.assertEqual(cell_text([{"text": "A"}, {"text": "B"}]), "AB")
        self.assertEqual(cell_text([{"name": "张三"}]), "张三")
        self.assertEqual(cell_text({"text": "x"}), "x")
        self.assertEqual(cell_text([]), "")


class TestHTTPErrorMapping(unittest.TestCase):
    def test_business_code_raises(self):
        def handler(method, url, kwargs):
            if "tenant_access_token" in url:
                return token_response()
            return ok({"code": 1254040, "msg": "FieldNameNotFound"})

        session = FakeSession(handler)
        bitable = build_bitable(session, app_id="cli_err_test")
        with self.assertRaises(FeishuAPIError) as ctx:
            bitable.fields(app_token="app1", table_id=TABLE)
        self.assertEqual(ctx.exception.code, 1254040)
        self.assertIn("FieldNameNotFound", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
