# -*- coding: utf-8 -*-
"""GN-35 日期窗口、落盘规划、原始表合并与结果文件加工（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager

import openpyxl

from sudi_rpa.scenarios.gn_35._config import config_for_entry
from sudi_rpa.scenarios.gn_35._const import (
    GROUP_NAMES,
    MERGED_FILE_NAME,
    ORG_CODE,
    STEP_CODES,
    TABLE_DAILY_CUR,
    TABLE_DAILY_PREV,
    TABLE_MONTH_CUR,
    TABLE_MONTH_PREV,
    TABLE_YEAR_CUR,
    TABLE_YEAR_PREV,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_35._disk import (
    merged_path,
    plan_data_dates,
    query_map,
    result_path,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_35._handler import Gn35Handler
from sudi_rpa.scenarios.gn_35._report import (
    build_merged_workbook,
    build_result_workbook,
    read_raw_totals,
    validate_raw_table,
)

_ROOT = os.path.abspath(
    os.path.join(os.path.dirname(os.path.realpath(__file__)), "..", "..", "..")
)
_BASE = os.path.join(
    _ROOT, "source_documents", "8418-GN35", "网络录制及下载文件"
)
_SAMPLE_FILES = {
    TABLE_DAILY_CUR: os.path.join(_BASE, "机构量收分析表_20261215.xls"),
    TABLE_DAILY_PREV: os.path.join(_BASE, "机构量收分析表_20251215.xls"),
    TABLE_MONTH_CUR: os.path.join(
        _BASE, "机构量收分析表_20261201~20261215.xls"
    ),
    TABLE_MONTH_PREV: os.path.join(
        _BASE, "机构量收分析表_20251201~20251215.xls"
    ),
    TABLE_YEAR_CUR: os.path.join(_BASE, "机构量收分析表_202601~202611.xls"),
    TABLE_YEAR_PREV: os.path.join(_BASE, "机构量收分析表_202501~202511.xls"),
}
_SAMPLE_AVAILABLE = all(os.path.isfile(path) for path in _SAMPLE_FILES.values())


@contextmanager
def _temp_dir():
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
    os.makedirs(base, exist_ok=True)
    path = os.path.join(base, uuid.uuid4().hex)
    os.makedirs(path)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(STEP_CODES["GN-35"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")

    def test_query_windows_and_file_names(self):
        queries = query_map("2026-12-15")
        self.assertEqual(
            queries[TABLE_DAILY_CUR].file_name, "机构量收分析表_20261215.xls"
        )
        self.assertEqual(
            queries[TABLE_DAILY_PREV].start_date, "2025-12-15"
        )
        self.assertEqual(
            queries[TABLE_DAILY_PREV].file_name,
            "机构量收分析表_20251215.xls",
        )
        self.assertEqual(
            (
                queries[TABLE_MONTH_CUR].start_date,
                queries[TABLE_MONTH_CUR].end_date,
            ),
            ("2026-12-01", "2026-12-15"),
        )
        self.assertEqual(
            queries[TABLE_MONTH_CUR].file_name,
            "机构量收分析表_20261201~20261215.xls",
        )
        self.assertEqual(
            (
                queries[TABLE_MONTH_PREV].start_date,
                queries[TABLE_MONTH_PREV].end_date,
            ),
            ("2025-12-01", "2025-12-15"),
        )
        self.assertEqual(
            (
                queries[TABLE_YEAR_CUR].start_date,
                queries[TABLE_YEAR_CUR].end_date,
            ),
            ("2026-01-01", "2026-11-30"),
        )
        self.assertEqual(
            queries[TABLE_YEAR_CUR].file_name,
            "机构量收分析表_202601~202611.xls",
        )
        self.assertEqual(
            (
                queries[TABLE_YEAR_PREV].start_date,
                queries[TABLE_YEAR_PREV].end_date,
            ),
            ("2025-01-01", "2025-11-30"),
        )
        self.assertEqual(
            queries[TABLE_YEAR_PREV].file_name,
            "机构量收分析表_202501~202511.xls",
        )

    def test_january_has_no_year_tables(self):
        queries = query_map("2026-01-15")
        self.assertNotIn(TABLE_YEAR_CUR, queries)
        self.assertNotIn(TABLE_YEAR_PREV, queries)
        self.assertEqual(queries[TABLE_MONTH_PREV].start_date, "2025-01-01")
        self.assertEqual(queries[TABLE_MONTH_CUR].start_date, "2026-01-01")

    def test_result_file_uses_run_day(self):
        self.assertTrue(
            result_path("folder", "2026-12-15").endswith(
                "机构量收分析表20261216.xlsx"
            )
        )
        self.assertTrue(merged_path("folder").endswith(MERGED_FILE_NAME))

    def test_plan_no_history_runs_latest_once(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(config.org_code, ORG_CODE)
            dates = plan_data_dates(config, today=dt.date(2026, 12, 16))
            self.assertEqual(dates, ["2026-12-15"])

    def test_plan_ready_backfills_missing_days(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            ready_dir = scene_day_dir(config.work_dir, "2026-12-14")
            os.makedirs(ready_dir, exist_ok=True)
            with open(
                os.path.join(ready_dir, "ready.flag"), "w", encoding="utf-8"
            ) as fp:
                fp.write("ready")
            dates = plan_data_dates(config, today=dt.date(2026, 12, 16))
            self.assertEqual(dates, ["2026-12-15"])

    def test_manual_data_dates_win(self):
        with _temp_dir() as root:
            params = {
                "基础文件夹路径": root,
                "数据日期": "2026-11-30,2026-12-01",
                "目标邮箱": "a@b.com",
            }
            config = config_for_entry("intranet", params)
            self.assertEqual(
                plan_data_dates(config), ["2026-11-30", "2026-12-01"]
            )
            self.assertEqual(config.target_emails, ("a@b.com",))


@unittest.skipUnless(_SAMPLE_AVAILABLE, "缺少 source_documents 样例数据")
class TestReport(unittest.TestCase):
    def test_validate_raw_table(self):
        self.assertTrue(validate_raw_table(_SAMPLE_FILES[TABLE_DAILY_CUR]))
        self.assertFalse(validate_raw_table(_SAMPLE_FILES[TABLE_DAILY_CUR] + "x"))

    def test_read_raw_totals_excludes_sijian_products(self):
        totals = read_raw_totals(_SAMPLE_FILES[TABLE_DAILY_CUR])
        daily_cur = totals["时效件"]
        volume = sum(value[0] for value in daily_cur.values())
        revenue = sum(value[1] for value in daily_cur.values())
        self.assertAlmostEqual(volume, 3502658.0, places=2)
        self.assertAlmostEqual(revenue, 44119158.07, places=2)

    def test_build_merged_and_result(self):
        with _temp_dir() as folder:
            merged = build_merged_workbook(
                _SAMPLE_FILES, os.path.join(folder, MERGED_FILE_NAME)
            )
            self.assertEqual(
                merged["sheet_names"],
                [
                    "机构量收分析表_20261215",
                    "机构量收分析表_20261201~20261215",
                    "机构量收分析表_202601~202611",
                ],
            )
            merged_wb = openpyxl.load_workbook(
                merged["output_path"], data_only=True
            )
            self.assertEqual(merged_wb.sheetnames, merged["sheet_names"])
            daily_ws = merged_wb["机构量收分析表_20261215"]
            self.assertEqual(daily_ws.max_row, 23922)
            self.assertEqual(daily_ws["A1"].value, "机构量收分析表(个计)")
            self.assertEqual(daily_ws["A4"].value, "省份编码")
            self.assertEqual(
                merged_wb["机构量收分析表_202601~202611"].max_row, 53770
            )

            output = result_path(folder, "2026-12-15")
            result = build_result_workbook("2026-12-15", _SAMPLE_FILES, output)
            self.assertEqual(result["sheet_names"], list(GROUP_NAMES))
            wb = openpyxl.load_workbook(output, data_only=True)
            self.assertEqual(wb.sheetnames, ["快包", "电标", "时效件"])
            kk = wb["快包"]
            self.assertEqual(
                kk["B1"].value, "2026年12月15日快包业务量收分析（元/件）"
            )
            self.assertEqual(kk["B4"].value, "全国")
            self.assertEqual(kk["B35"].value, "新疆")
            # 快包全国：当日/当月/年累计
            self.assertEqual(kk["C4"].value, 1.75)
            self.assertEqual(kk["E4"].value, 1.75)
            self.assertEqual(kk["G4"].value, 1.76)
            self.assertEqual(kk["I4"].value, 4956.49)
            self.assertEqual(kk["K4"].value, 4708.55)
            self.assertEqual(kk["M4"].value, 999.76)
            self.assertEqual(kk["O4"].value, 9219.23)
            self.assertEqual(kk["Q4"].value, 8756.87)
            self.assertEqual(kk["S4"].value, 1861.38)
            self.assertIsNone(kk["D4"].value)  # 去年样例为空，同比留空
            self.assertEqual(kk["I5"].value, 18.60)

            db = wb["电标"]
            self.assertEqual(
                db["B1"].value, "2026年12月15日电标业务量收分析（元/件）"
            )
            self.assertEqual(db["C4"].value, 6.41)
            self.assertEqual(db["I4"].value, 202.30)
            self.assertEqual(db["M4"].value, 50.92)

            sj = wb["时效件"]
            self.assertEqual(
                sj["B1"].value, "2026年12月15日时效件业务量收分析（元/件）"
            )
            self.assertEqual(sj["C4"].value, 11.88)
            self.assertEqual(sj["I4"].value, 350.27)
            self.assertEqual(sj["M4"].value, 65.85)

            handler = Gn35Handler(
                data_date="2026-12-15",
                recipients=["ops@example.com"],
                work_dir=folder,
            )
            scene = scene_day_dir(handler._work_root(), "2026-12-15")
            os.makedirs(scene, exist_ok=True)
            shutil.copyfile(merged["output_path"], merged_path(scene))
            shutil.copyfile(output, result_path(scene, "2026-12-15"))
            attachments = handler._mail_attachments(scene, "2026-12-15")
            self.assertEqual(
                [os.path.basename(path) for path in attachments],
                [MERGED_FILE_NAME, "机构量收分析表20261216.xlsx"],
            )
            self.assertEqual(
                handler._mail_title("2026-12-15"),
                "【客户单价监控自助取数 2026-12-15】",
            )
            self.assertIn("机构量收分析表20261216.xlsx", handler._mail_body("2026-12-15"))


if __name__ == "__main__":
    unittest.main()
