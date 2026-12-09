# -*- coding: utf-8 -*-
"""纯工具函数单测：文本分片、表头清洗、列映射、文档记录表。"""
from __future__ import annotations

import os
import unittest

from rpa_toolkit.feishu.drive import DocumentRecordStore
from rpa_toolkit.feishu.im import split_text
from rpa_toolkit.feishu.sheets import FeishuSheets, clean_header
from rpa_toolkit.tests.helpers import temp_dir


class TestSplitText(unittest.TestCase):
    def test_short_text_untouched(self):
        self.assertEqual(split_text("abc", 10), ["abc"])

    def test_chunks_respect_limit(self):
        text = "\n".join("第%d行内容" % i for i in range(200))
        chunks = split_text(text, 50)
        self.assertGreater(len(chunks), 1)
        for chunk in chunks:
            self.assertLessEqual(len(chunk), 50)
        self.assertEqual("".join(chunks), text)

    def test_single_huge_line_is_hard_cut(self):
        chunks = split_text("x" * 25, 10)
        self.assertEqual(len(chunks), 3)
        self.assertTrue(all(len(chunk) <= 10 for chunk in chunks))

    def test_empty(self):
        self.assertEqual(split_text("", 10), [""])


class TestCleanHeader(unittest.TestCase):
    def test_fullwidth_bracket(self):
        self.assertEqual(clean_header("申诉量（件）"), "申诉量")

    def test_halfwidth_bracket(self):
        self.assertEqual(clean_header("申诉量(件)"), "申诉量")

    def test_none_and_spaces(self):
        self.assertEqual(clean_header(None), "")
        self.assertEqual(clean_header("  合计  "), "合计")


class TestColumnMap(unittest.TestCase):
    def test_to_column_map_matches_old_res_json(self):
        rows = [
            ["标题", "", "", ""],
            ["省份", "申诉量（件）", "结案量（件）"],
            ["北京", "10", "9"],
            ["上海", "20", "18"],
        ]
        # to_column_map 不依赖实例状态，用未绑定调用即可
        result = FeishuSheets.to_column_map(object(), rows, header_row=1, key_column="省份")
        self.assertEqual(result["申诉量"]["北京"], "10")
        self.assertEqual(result["结案量"]["上海"], "18")
        self.assertNotIn("省份", result)

    def test_to_dicts(self):
        rows = [["省份", "申诉量（件）"], ["北京", "10"], ["", ""]]
        result = FeishuSheets.to_dicts(object(), rows, header_row=0)
        self.assertEqual(result, [{"省份": "北京", "申诉量": "10"}])

    def test_missing_key_column_raises(self):
        from rpa_toolkit.exc import ConfigError

        with self.assertRaises(ConfigError):
            FeishuSheets.to_column_map(
                object(), [["甲", "乙"], ["1", "2"]], header_row=0, key_column="省份"
            )


class TestDocumentRecordStore(unittest.TestCase):
    def test_put_is_idempotent_by_key(self):
        with temp_dir("t") as folder:
            path = os.path.join(folder, "doc_records.json")
            store = DocumentRecordStore(path)
            store.put({"日期": "2026-10", "token": "a"})
            store.put({"日期": "2026-10", "token": "b"})
            records = store.load()
            self.assertEqual(len(records), 1)
            self.assertEqual(records[0]["token"], "b")
            self.assertIn("更新时间", records[0])

    def test_get_and_update(self):
        with temp_dir("t") as folder:
            store = DocumentRecordStore(os.path.join(folder, "r.json"))
            store.put({"日期": "2026-10", "token": "a", "新文件": ""})
            self.assertEqual(store.get("2026-10")["token"], "a")
            store.update("2026-10", 新文件="/tmp/x.xlsx")
            self.assertEqual(store.get("2026-10")["新文件"], "/tmp/x.xlsx")
            self.assertIsNone(store.get("2999-01"))

    def test_load_missing_file_returns_empty(self):
        with temp_dir("t") as folder:
            store = DocumentRecordStore(os.path.join(folder, "none.json"))
            self.assertEqual(store.load(), [])


if __name__ == "__main__":
    unittest.main()
