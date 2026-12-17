# -*- coding: utf-8 -*-
"""GN-36 报告月、落盘命名、查询表单与原始表校验（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
import zipfile
from contextlib import contextmanager

from sudi_rpa.scenarios.gn_36._config import config_for_entry
from sudi_rpa.scenarios.gn_36._const import (
    ORG_CODE,
    STEP_CODES,
    TABLE_DB,
    TABLE_KEYS,
    TABLE_KK,
    TABLE_SX,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_36._disk import (
    find_table_path,
    plan_data_dates,
    report_month_bounds,
    report_month_param,
    report_month_start_for_run,
    require_report_month_start,
    scene_day_dir,
    table_file_name,
    table_path,
    tables_complete,
)
from sudi_rpa.scenarios.gn_36._export import (
    export_form,
    parse_result_count,
    result_form,
    validate_raw_table,
)
from sudi_rpa.scenarios.gn_36._handler import Gn36Handler
from sudi_rpa.scenarios.gn_36._intranet import plan_work_items
from sudi_rpa.scenarios.gn_36._mail_attach import archive_path

_ROOT = os.path.abspath(
    os.path.join(os.path.dirname(os.path.realpath(__file__)), "..", "..", "..")
)
_BASE = os.path.join(
    _ROOT, "source_documents", "8418-GN36", "网络录制及下载文件"
)
_SAMPLE_FILES = {
    TABLE_KK: os.path.join(_BASE, "客户量收分析报表_国内快递包裹_202611.csv"),
    TABLE_DB: os.path.join(_BASE, "客户量收分析报表_国内电商标快_202611.xls"),
    TABLE_SX: os.path.join(_BASE, "客户量收分析报表_时效件_202611.csv"),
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


def _write_min_csv(path: str) -> None:
    with open(path, "w", encoding="utf-8", newline="") as handle:
        handle.write(
            "省份编码,省份名称,客户名称,客户代码,收寄日期,业务量(件),业务收入(元)\n"
        )
        handle.write("110000,北京市,测试客户,1001,2026/11-2026/11,1,10\n")


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(STEP_CODES["GN-36"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")

    def test_default_report_month_is_previous_month(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 17)).isoformat(),
            "2026-11-01",
        )
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 1, 3)).isoformat(),
            "2025-12-01",
        )
        self.assertEqual(report_month_param("2026-11-01"), "2026-11")
        self.assertEqual(
            report_month_bounds("2026-11-01"), ("2026-11-01", "2026-11-30")
        )

    def test_manual_date_must_be_month_start(self):
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-15")

    def test_file_names_match_source_samples(self):
        self.assertEqual(
            table_file_name("2026-11-01", TABLE_KK),
            "客户量收分析报表_国内快递包裹_202611.csv",
        )
        self.assertEqual(
            table_file_name("2026-11-01", TABLE_DB),
            "客户量收分析报表_国内电商标快_202611.xls",
        )
        self.assertEqual(
            table_file_name("2026-11-01", TABLE_SX),
            "客户量收分析报表_时效件_202611.csv",
        )

    def test_result_and_export_forms_match_har(self):
        form = result_form(TABLE_SX, "2026-11-01")
        self.assertEqual(
            form["baseProductNo"], ["11610", "11210", "11111"]
        )
        self.assertEqual(
            form["baseProductName"],
            "国内标准快递(11610)国内特快专递(11210)国内即日(11111)",
        )
        self.assertEqual(form["statisticsDateStart"], "202611")
        self.assertEqual(form["tjrqStart"], "2026-11")
        self.assertEqual(form["dateStart"], "2026-11-01")
        self.assertEqual(form["dateEnd"], "2026-11-30")
        self.assertEqual(form["reportType"], "2")
        self.assertEqual(form["statisticsLevel"], "03")
        self.assertEqual(form["showUser"], "2")
        self.assertEqual(form["yeardateStart"], "2025")

        exp = export_form(TABLE_SX, "2026-11-01", 210246)
        self.assertEqual(exp["baseProductNo"], "11610,11210,11111")
        self.assertEqual(exp["count"], "210246")
        self.assertEqual(exp["statisticsType"], "2")
        self.assertEqual(exp["isWlsx"], "")

    def test_parse_result_count(self):
        self.assertEqual(
            parse_result_count(
                "<td>总数:163226条(界面最多展示200条)</td>"
            ),
            163226,
        )
        with self.assertRaises(ValueError):
            parse_result_count("<html>登录</html>")

    def test_plan_no_history_runs_previous_month(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(config.org_code, ORG_CODE)
            dates = plan_data_dates(config, today=dt.date(2026, 12, 17))
            self.assertEqual(dates, ["2026-11-01"])
            items = plan_work_items(
                "intranet",
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
            self.assertEqual(items[0]["start_date"], "2026-10-01")
            self.assertEqual(items[0]["end_date"], "2026-10-31")

    def test_plan_ready_skips_and_manual_forces(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            ready_dir = scene_day_dir(config.work_dir, "2026-11-01")
            os.makedirs(ready_dir, exist_ok=True)
            with open(
                os.path.join(ready_dir, "ready.flag"), "w", encoding="utf-8"
            ) as handle:
                handle.write("ready")
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 17)), []
            )
            manual = config_for_entry(
                "intranet",
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
            self.assertEqual(plan_data_dates(manual), ["2026-10-01"])

    def test_tables_complete_accepts_csv_or_xls_branch(self):
        with _temp_dir() as folder:
            for key in TABLE_KEYS:
                # 模拟平台分支：有的表落盘为 .csv
                path = table_path(folder, "2026-11-01", key, ext=".csv")
                _write_min_csv(path)
            self.assertTrue(tables_complete(folder, "2026-11-01"))
            for key in TABLE_KEYS:
                self.assertEqual(
                    find_table_path(folder, "2026-11-01", key),
                    table_path(folder, "2026-11-01", key, ext=".csv"),
                )


@unittest.skipUnless(_SAMPLE_AVAILABLE, "缺少 source_documents 样例数据")
class TestSamples(unittest.TestCase):
    def test_validate_source_samples(self):
        for key, path in _SAMPLE_FILES.items():
            self.assertTrue(validate_raw_table(path), key)
        self.assertFalse(validate_raw_table(_SAMPLE_FILES[TABLE_KK] + "x"))

    def test_handler_mail_content(self):
        with _temp_dir() as folder:
            scene = os.path.join(folder, "2026-11-01")
            os.makedirs(scene, exist_ok=True)
            for key in TABLE_KEYS:
                path = table_path(scene, "2026-11-01", key, ext=".csv")
                _write_min_csv(path)
            handler = Gn36Handler(
                data_date="2026-11-01",
                recipients=["ops@example.com"],
                work_dir=folder,
            )
            attachments = handler._mail_attachments(scene, "2026-11-01")
            names = [os.path.basename(p) for p in attachments]
            self.assertEqual(
                names,
                ["客户量收分析报表_202611.zip"],
            )
            self.assertEqual(
                attachments[0], archive_path(scene, "2026-11-01")
            )
            with zipfile.ZipFile(attachments[0], "r") as archive:
                self.assertEqual(
                    archive.namelist(),
                    [
                        "客户量收分析报表_国内快递包裹_202611.csv",
                        "客户量收分析报表_国内电商标快_202611.csv",
                        "客户量收分析报表_时效件_202611.csv",
                    ],
                )
                self.assertIsNone(archive.testzip())
            self.assertEqual(
                handler._mail_title("2026-11-01"),
                "【客户资费监控自助取数 2026-11-01】",
            )
            self.assertIn(
                "客户量收分析报表_202611.zip",
                handler._mail_body("2026-11-01"),
            )
            self.assertIn(
                "客户量收分析报表_国内快递包裹_202611.csv",
                handler._mail_body("2026-11-01"),
            )


if __name__ == "__main__":
    unittest.main()
