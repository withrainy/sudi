# -*- coding: utf-8 -*-
"""YG-90 日期、落盘规划、报表加工与通报生成（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager

import openpyxl

from sudi_rpa.scenarios.yg_90._config import config_for_entry, resolve_auto_entry
from sudi_rpa.scenarios.yg_90._const import (
    OVER24_COLUMN,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_90._disk import (
    data_date_for_run,
    find_previous_province_table,
    plan_data_dates,
    processed_table_path,
    scene_day_dir,
    table_path,
)
from sudi_rpa.scenarios.yg_90._report import (
    build_notice,
    build_processed_table,
    summarize,
)

_SAMPLE_DIR = os.path.abspath(
    os.path.join(
        os.path.dirname(__file__),
        "..",
        "..",
        "..",
        "source_documents",
        "8314-YG90",
        "网络录制及下载文件",
    )
)
_SAMPLE_FILES = {
    "省份": "分环节逾限投递（t-2）_20261213_按省份.xls",
    "地市": "分环节逾限投递（t-2）_20261213_按地市.xls",
    "机构": "分环节逾限投递（t-2）_20261213_按机构.xls",
}
_SAMPLE_AVAILABLE = all(
    os.path.isfile(os.path.join(_SAMPLE_DIR, name))
    for name in _SAMPLE_FILES.values()
)


def _sample_path(level: str) -> str:
    return os.path.join(_SAMPLE_DIR, _SAMPLE_FILES[level])


@contextmanager
def _temp_dir():
    """测试临时目录（直接 os.makedirs，避免 Windows 0700 目录 ACL 差异）。"""
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
    os.makedirs(base, exist_ok=True)
    path = os.path.join(base, uuid.uuid4().hex)
    os.makedirs(path)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


class TestDates(unittest.TestCase):
    def test_entry_offsets(self):
        run_day = dt.date(2026, 12, 15)
        self.assertEqual(data_date_for_run(run_day, entry="t1"), "2026-12-14")
        self.assertEqual(data_date_for_run(run_day, entry="t2"), "2026-12-13")

    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(STEP_CODES["YG-90"], "auto")
        self.assertEqual(STEP_CODES["YG-90-T1"], "t1")
        self.assertEqual(STEP_CODES["YG-90-T2"], "t2")
        self.assertEqual(resolve_entry_nums(1), "t1")
        self.assertEqual(resolve_entry_nums(2), "t2")

    def test_auto_entry_by_date_or_time(self):
        self.assertEqual(resolve_auto_entry({"数据日期": "2026-12-13"}), "t2")
        self.assertEqual(resolve_auto_entry({"数据日期": "2026-12-14"}), "t1")
        self.assertEqual(
            resolve_auto_entry({}, now=dt.datetime(2026, 12, 15, 8, 30)), "t2"
        )
        self.assertEqual(
            resolve_auto_entry({}, now=dt.datetime(2026, 12, 15, 11, 0)), "t1"
        )
        with self.assertRaises(ValueError):
            resolve_auto_entry({"数据日期": "2026-12-15"})
        config = config_for_entry("auto", {"数据日期": "2026-12-13"})
        self.assertEqual(config.entry, "t2")

    def test_plan_no_history_runs_latest_once(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root}
            config = config_for_entry("t2", params)
            dates = plan_data_dates(config, today=dt.date(2026, 12, 15))
            self.assertEqual(dates, ["2026-12-13"])

    def test_plan_ready_is_per_entry(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root}
            config_t2 = config_for_entry("t2", params)
            ready_dir = scene_day_dir(config_t2.work_dir, "t1", "2026-12-13")
            os.makedirs(ready_dir, exist_ok=True)
            with open(os.path.join(ready_dir, "ready.flag"), "w", encoding="utf-8") as fp:
                fp.write("ready")
            # t1 已有 ready 不影响 t2 自动规划
            dates = plan_data_dates(config_t2, today=dt.date(2026, 12, 15))
            self.assertEqual(dates, ["2026-12-13"])

    def test_manual_data_date_wins(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root, "数据日期": "2026-11-30,2026-12-07"}
            config = config_for_entry("t1", params)
            self.assertEqual(plan_data_dates(config), ["2026-11-30", "2026-12-07"])

    def test_manual_wrong_weekday_raises(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root, "数据日期": "2026-12-01"}
            config = config_for_entry("t1", params)
            with self.assertRaises(ValueError):
                plan_data_dates(config)

    def test_backfill_only_target_weekday(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root}
            config = config_for_entry("t1", params)
            ready_dir = scene_day_dir(config.work_dir, "t1", "2026-12-07")
            os.makedirs(ready_dir, exist_ok=True)
            with open(os.path.join(ready_dir, "ready.flag"), "w", encoding="utf-8") as fp:
                fp.write("ready")
            # 2026-12-15 周二；t1 目标数据日为周一：12-07 已齐，仅补 12-14
            dates = plan_data_dates(config, today=dt.date(2026, 12, 15))
            self.assertEqual(dates, ["2026-12-14"])


@unittest.skipUnless(_SAMPLE_AVAILABLE, "缺少 source_documents 样例数据")
class TestReport(unittest.TestCase):
    def _build_all(self, folder: str, entry: str = "t2", data_date: str = "2026-12-13"):
        processed = {}
        for level in ("省份", "地市", "机构"):
            out = processed_table_path(folder, entry, data_date, level)
            build_processed_table(_sample_path(level), out, level)
            processed[level] = out
        return processed

    def test_processed_table_appends_formula(self):
        with _temp_dir() as folder:
            processed = self._build_all(folder)
            ws = openpyxl.load_workbook(processed["省份"]).active
            self.assertEqual(
                ws.cell(row=1, column=ws.max_column).value, OVER24_COLUMN
            )
            # 1-based 第 3 行是合计行： (35431+10882+279461)/8053059
            self.assertEqual(ws.cell(row=3, column=ws.max_column).value, "4.05%")
            # 第 4 行北京： (649+191+4329)/144622
            self.assertEqual(ws.cell(row=4, column=ws.max_column).value, "3.57%")
            summary = summarize(processed)
            self.assertEqual(summary["national_rate"], "7.74%")
            self.assertEqual(summary["national_over24"], "4.05%")
            self.assertEqual(summary["省份_rows"], "31")
            self.assertEqual(summary["地市_rows"], "412")
            self.assertEqual(summary["机构_rows"], "37452")

    def test_notice_contains_both_sections_and_rankings(self):
        with _temp_dir() as folder:
            processed = self._build_all(folder)
            text = build_notice("2026-12-13", processed, baseline_path=None)
            self.assertIn("【特快投递率情况通报】", text)
            self.assertIn("【超24小时特快投递率情况通报】", text)
            self.assertIn("12月13日，全国特快投递逾限率7.74%", text)
            self.assertIn("12月13日，全国特快超24小时特快投递逾限率4.05%", text)
            self.assertIn("环比昨日暂无可比数据", text)
            self.assertIn("❗❗❗后十名省份：", text)
            self.assertIn("❗❗❗后十名地市：", text)
            self.assertIn("❗❗❗后十名机构：", text)
            self.assertIn("青海30.03%", text)
            # 客户确认：地市排名剔除含「邮区」的处理中心行
            self.assertNotIn("邮区", text)
            self.assertIn("海南三沙99.17%", text)

            same_day = build_notice(
                "2026-12-13", processed, baseline_path=processed["省份"]
            )
            self.assertIn("环比昨日持平", same_day)

    def test_previous_table_found_across_entries(self):
        with _temp_dir() as root:
            work = os.path.join(root, "YG-90")
            folder = scene_day_dir(work, "t1", "2026-12-13")
            os.makedirs(folder, exist_ok=True)
            processed = self._build_all(folder, entry="t1", data_date="2026-12-13")
            found = find_previous_province_table(work, "t2", "2026-12-14")
            self.assertEqual(found, processed["省份"])
            self.assertTrue(os.path.isfile(found))
            # 当前日期的原始表路径也能正常拼接
            raw = table_path(folder, "t1", "2026-12-13", "省份")
            self.assertTrue(raw.endswith("_按省份.xls"))


if __name__ == "__main__":
    unittest.main()
