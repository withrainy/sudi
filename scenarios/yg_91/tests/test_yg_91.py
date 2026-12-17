# -*- coding: utf-8 -*-
"""YG-91 日期、落盘规划、结果文件加工与通报生成（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager

import openpyxl

from sudi_rpa.scenarios.yg_91._config import config_for_entry
from sudi_rpa.scenarios.yg_91._const import (
    DETAIL_FILTER_REASONS,
    SHEET_DETAIL_ALL,
    SHEET_DETAIL_FILTERED,
    SHEET_NOTICE,
    SHEET_TOTALS,
    SHEET_VIOLATION,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_91._disk import (
    result_path,
    scene_day_dir,
    summary_window,
    table_path,
    violation_window,
)
from sudi_rpa.scenarios.yg_91._report import build_report, read_notice_text

_BASE = os.path.abspath(
    os.path.join(
        os.path.dirname(__file__),
        "..",
        "..",
        "..",
        "source_documents",
        "8312-YG91",
    )
)
_SAMPLE_FILES = {
    "学生档案": os.path.join(
        _BASE,
        "网络录制及下载文件",
        "重点业务邮件投递情况监控20261215_国内学生档案.xls",
    ),
    "录取通知书": os.path.join(
        _BASE,
        "网络录制及下载文件",
        "重点业务邮件投递情况监控20261215_国内录取通知书.xls",
    ),
    "明细": os.path.join(
        _BASE,
        "网络录制及下载文件",
        "重点业务邮件投递情况监控明细20261215_各省份（按投递省区分）.xls",
    ),
    "违规": os.path.join(
        _BASE,
        "需求及模板文件",
        "参考文档",
        "原始数据",
        "违规投交包裹柜自提点邮件统计表详情20261120.xls",
    ),
}
_SAMPLE_AVAILABLE = all(os.path.isfile(path) for path in _SAMPLE_FILES.values())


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


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(STEP_CODES["YG-91"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")

    def test_windows(self):
        self.assertEqual(
            summary_window("2026-12-15"), ("2026-07-08", "2026-12-13")
        )
        self.assertEqual(
            summary_window("2027-01-05"), ("2026-07-08", "2027-01-03")
        )
        self.assertEqual(
            violation_window("2026-12-15"), ("2026-12-14", "2026-12-14")
        )

    def test_plan_no_history_runs_latest_once(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root}
            config = config_for_entry("intranet", params)
            from sudi_rpa.scenarios.yg_91._disk import plan_data_dates

            dates = plan_data_dates(config, today=dt.date(2026, 12, 15))
            self.assertEqual(dates, ["2026-12-15"])

    def test_plan_ready_backfills_missing_days(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root}
            config = config_for_entry("intranet", params)
            from sudi_rpa.scenarios.yg_91._disk import plan_data_dates

            ready_dir = scene_day_dir(config.work_dir, "2026-12-14")
            os.makedirs(ready_dir, exist_ok=True)
            with open(
                os.path.join(ready_dir, "ready.flag"), "w", encoding="utf-8"
            ) as fp:
                fp.write("ready")
            dates = plan_data_dates(config, today=dt.date(2026, 12, 15))
            self.assertEqual(dates, ["2026-12-15"])

    def test_manual_data_date_wins(self):
        with _temp_dir() as root:
            params = {"基础文件夹路径": root, "数据日期": "2026-11-30,2026-12-01"}
            config = config_for_entry("intranet", params)
            from sudi_rpa.scenarios.yg_91._disk import plan_data_dates

            self.assertEqual(
                plan_data_dates(config), ["2026-11-30", "2026-12-01"]
            )


@unittest.skipUnless(_SAMPLE_AVAILABLE, "缺少 source_documents 样例数据")
class TestReport(unittest.TestCase):
    def _prepare(self, folder: str):
        for kind, source in _SAMPLE_FILES.items():
            shutil.copyfile(source, table_path(folder, "2026-12-15", kind))

    def test_build_report_from_samples(self):
        with _temp_dir() as folder:
            self._prepare(folder)
            output = result_path(folder, "2026-12-15")
            result = build_report(
                "2026-12-15",
                student_path=table_path(folder, "2026-12-15", "学生档案"),
                letter_path=table_path(folder, "2026-12-15", "录取通知书"),
                detail_path=table_path(folder, "2026-12-15", "明细"),
                violation_path=table_path(folder, "2026-12-15", "违规"),
                output_path=output,
            )
            self.assertEqual(result.stats["detail_rows"], 131)
            self.assertEqual(result.stats["filtered_rows"], 2)
            self.assertEqual(result.stats["violation_rows"], 1)
            self.assertEqual(result.stats["total_undelivered"], 147.0)
            self.assertIn("投递环节：147件（高录32件/学生档案115件）", result.part1)
            self.assertIn("突出省份：山西（20件）", result.part1)
            self.assertIn("突出机构：", result.part1)
            self.assertIn("投递环节：2件（高录1件/学生档案1件）", result.part2)
            self.assertIn("突出省份：山西（1件）、江西（1件）、", result.part2)
            self.assertIn("山西天镇县镇远路揽投部(1件)", result.part2)
            self.assertIn("12月14日", result.part3)
            self.assertIn("违规投递省份：河南（1件）", result.part3)
            self.assertIn("二、学生档案违规投递机构", result.part3)
            self.assertIn("河南省郑州市双铺路揽投部（收投）——1件", result.part3)

            wb = openpyxl.load_workbook(output, data_only=True)
            self.assertEqual(
                wb.sheetnames,
                [
                    SHEET_TOTALS,
                    SHEET_DETAIL_ALL,
                    SHEET_DETAIL_FILTERED,
                    SHEET_VIOLATION,
                    SHEET_NOTICE,
                ],
            )
            totals = wb[SHEET_TOTALS]
            self.assertEqual(totals.max_row, 32)
            self.assertEqual(totals["A2"].value, "北京市")
            self.assertEqual(totals["B2"].value, 2)
            self.assertEqual(totals["G2"].value, 8694)
            self.assertEqual(totals["A27"].value, "西藏自治区")

            detail = wb[SHEET_DETAIL_ALL]
            self.assertEqual(detail.max_row, 132)
            self.assertEqual(detail["B2"].value, "1337736474279")
            self.assertEqual(detail["C2"].value, "国内学生档案文件")
            self.assertEqual(detail["E2"].value, "广东省寄递事业部")
            self.assertEqual(detail["H2"].value, "51800039")

            filtered = wb[SHEET_DETAIL_FILTERED]
            reasons = {
                filtered.cell(row=row, column=10).value
                for row in range(2, filtered.max_row + 1)
            }
            self.assertTrue(reasons <= DETAIL_FILTER_REASONS)
            self.assertEqual(filtered.max_row, 3)

            violation = wb[SHEET_VIOLATION]
            self.assertEqual(violation["A2"].value, "河南省")
            self.assertEqual(violation["C2"].value, "郑州市双铺路揽投部")
            self.assertEqual(violation["H2"].value, "增值服务类")

            notice = wb[SHEET_NOTICE]
            self.assertEqual(notice["A1"].value, result.part1)
            self.assertEqual(notice["A7"].value, result.part2)
            self.assertEqual(notice["A13"].value, result.part3)
            self.assertEqual(read_notice_text(output), result.notice_text)

    def test_report_ignores_unknown_province_name_variants(self):
        from sudi_rpa.scenarios.yg_91._report import short_province

        self.assertEqual(short_province("新疆维吾尔自治区"), "新疆")
        self.assertEqual(short_province("北京市"), "北京")


if __name__ == "__main__":
    unittest.main()
