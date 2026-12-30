# -*- coding: utf-8 -*-
"""GN-37 月份、离线列表解析、原始 CSV 校验（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import json
import os
import tempfile
import unittest
from pathlib import Path

from sudi_rpa.scenarios.gn_37._csv import (
    iter_raw_records,
    parse_amount,
    sum_overdue_by_province,
    unwrap_excel_text,
)
from sudi_rpa.scenarios.gn_37._config import config_for_entry
from sudi_rpa.scenarios.gn_37._const import ORG_CODE
from sudi_rpa.scenarios.gn_37._disk import (
    is_download_done,
    plan_data_dates,
    previous_month_start,
    raw_csv_name,
    read_previous_overdue,
    report_month_param,
    report_month_start_for_run,
    require_report_month_start,
)
from sudi_rpa.scenarios.gn_37._export import (
    choose_export_row,
    export_form,
    is_valid_raw_csv,
    parse_offline_rows,
)
from sudi_rpa.scenarios.gn_37._intranet import plan_work_items

_ROW = """
<tr class="lookrow">
<td style="text-align: center;">1</td>
<td style="text-align: center">00000100</td>
<td style="text-align: center">2026-12-11 11:25:37</td>
<td style="text-align: center">大客户欠费账龄分析月报</td>
<td style="text-align: center" title="大客户欠费账龄分析月报00000100">大客户欠费账龄分析月报00000100</td>
<td style="text-align: center">导出成功</td>
<td>
<a onclick="exports('CSVFILES/20261211/overduearrearageagebycustmonth_billing/abc/大客户欠费账龄分析月报00000100.csv')">下载</a>
</td>
</tr>
<tr class="lookrow">
<td>2</td>
<td>00000100</td>
<td>2026-12-08 14:05:50</td>
<td>大客户欠费账龄分析月报</td>
<td>大客户欠费账龄分析月报00000100</td>
<td>导出中</td>
<td></td>
</tr>
"""


class Gn37DownloadTest(unittest.TestCase):
    def test_month_defaults_to_previous_calendar_month(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 8)).isoformat(),
            "2026-11-01",
        )
        self.assertEqual(previous_month_start("2026-11-01"), "2026-10-01")
        self.assertEqual(
            report_month_start_for_run(dt.date(2027, 1, 8)).isoformat(),
            "2026-12-01",
        )
        self.assertEqual(previous_month_start("2026-12-01"), "2026-11-01")
        self.assertEqual(report_month_param("2026-11-01"), "2026-11")
        self.assertEqual(raw_csv_name("2026-11-01"), "11月大客户欠费账龄分析月报00000100.csv")

    def test_manual_date_must_be_month_start(self):
        with self.assertRaises(ValueError):
            require_report_month_start("2026-12-08")

    def test_org_code_is_fixed(self):
        config = config_for_entry(
            "intranet",
            {
                "基础文件夹路径": r"D:\RPA",
                "登录信息": [{
                    "用户编号": "u",
                    "用户密码": "p",
                    "机构代码": "00003500",
                }],
            },
        )
        self.assertEqual(config.org_code, ORG_CODE)
        self.assertEqual(config.org_code, "00000100")

    def test_export_form_matches_recording(self):
        form = export_form("2026-12")
        self.assertEqual(form["instCode"], "00000100")
        self.assertEqual(form["orgLower"], "on")
        self.assertEqual(form["startDate"], "2026-12")
        self.assertEqual(form["productName"], "BZKD,DSBK,KDBG")
        self.assertEqual(form["instName"], "中国邮政集团有限公司")

    def test_parse_and_choose_newer_row(self):
        rows = parse_offline_rows(_ROW)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0].status, "success")
        self.assertIn("overduearrearageagebycustmonth_billing", rows[0].attachment)
        self.assertEqual(rows[1].status, "pending")
        previous = dt.datetime(2026, 12, 8, 14, 5, 50)
        chosen = choose_export_row(
            rows,
            previous_latest=previous,
            triggered_at=dt.datetime(2026, 12, 11, 11, 20, 0),
        )
        self.assertIsNotNone(chosen)
        assert chosen is not None
        self.assertEqual(chosen.exported_at, dt.datetime(2026, 12, 11, 11, 25, 37))
        older = choose_export_row(
            rows,
            previous_latest=dt.datetime(2026, 12, 11, 11, 25, 37),
            triggered_at=dt.datetime(2026, 12, 11, 11, 30, 0),
        )
        self.assertIsNone(older)

    def test_csv_header_only_is_invalid(self):
        header = (
            "统计月份,客户编码,省份,业务,账期外欠费\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "raw.csv")
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(header)
            self.assertFalse(is_valid_raw_csv(path))
            with open(path, "a", encoding="utf-8") as handle:
                handle.write("2026-12,C1,北京,特快专递,10\n")
            self.assertTrue(is_valid_raw_csv(path))

    def test_plan_skips_downloaded_month_and_keeps_manual(self):
        with tempfile.TemporaryDirectory() as tmp:
            config = config_for_entry("intranet", {"基础文件夹路径": tmp})
            month = report_month_start_for_run().isoformat()
            self.assertEqual(plan_data_dates(config), [month])
            folder = os.path.join(config.work_dir, month)
            os.makedirs(folder)
            name = raw_csv_name(month)
            with open(os.path.join(folder, name), "w", encoding="utf-8") as handle:
                handle.write("统计月份,省份,业务,账期外欠费\n")
                handle.write("2026-12,北京,特快专递,1\n")
            self.assertFalse(is_download_done(config.work_dir, month))
            with open(os.path.join(folder, "downloaded.flag"), "w", encoding="utf-8") as handle:
                handle.write("ok\n")
            self.assertTrue(is_download_done(config.work_dir, month))
            self.assertEqual(plan_data_dates(config), [month])
            prev = previous_month_start(month)
            prev_dir = os.path.join(config.work_dir, prev)
            os.makedirs(prev_dir)
            with open(os.path.join(prev_dir, raw_csv_name(prev)), "w", encoding="utf-8") as handle:
                handle.write("统计月份,省份,业务,账期外欠费\n")
                handle.write("2026-10,北京,特快专递,1\n")
            self.assertEqual(plan_data_dates(config), [])
            manual = config_for_entry(
                "intranet",
                {"基础文件夹路径": tmp, "数据日期": "2026-10-01"},
            )
            self.assertEqual(plan_data_dates(manual), ["2026-10-01"])
            items = plan_work_items(
                "intranet",
                {"基础文件夹路径": tmp, "数据日期": "2026-10-01"},
            )
            self.assertEqual(items[0]["start_date"], "2026-10-01")
            self.assertEqual(items[0]["end_date"], "2026-10-31")

    def test_stream_reader_unwraps_excel_text_and_amounts(self):
        body = (
            "统计月份,客户编码,省份,业务,账期外欠费\n"
            '="202611",="1100231514581",上海,特快专递,"59,331,458.45"\n'
            '="202611",="2001",北京,快递包裹,0.00\n'
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "raw.csv")
            with open(path, "w", encoding="utf-8", newline="") as handle:
                handle.write(body)
            rows = list(iter_raw_records(path))
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0].month, "202611")
        self.assertEqual(rows[0].customer_code, "1100231514581")
        self.assertEqual(rows[0].province, "上海")
        self.assertEqual(rows[0].business, "特快专递")
        self.assertEqual(rows[0].overdue, parse_amount("59331458.45"))
        self.assertEqual(unwrap_excel_text('="20110070"'), "20110070")

    def test_previous_overdue_sums_report_minus_one_month(self):
        body = (
            "统计月份,客户编码,省份,业务,账期外欠费\n"
            "202610,C1,上海,特快专递,20000\n"
            "202610,C2,上海,电商标快,10000\n"
            "202610,C3,上海,快递包裹,50000\n"
            "202610,C4,上海,其他,90000\n"
            "202610,C5,北京,特快专递,0\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            config = config_for_entry("intranet", {"基础文件夹路径": tmp})
            prev_dir = os.path.join(config.work_dir, "2026-10-01")
            os.makedirs(prev_dir)
            path = os.path.join(prev_dir, raw_csv_name("2026-10-01"))
            with open(path, "w", encoding="utf-8", newline="") as handle:
                handle.write(body)
            totals = read_previous_overdue(config.work_dir, "2026-11-01")
            self.assertEqual(totals["上海"], parse_amount("8"))
            self.assertNotIn("北京", totals)
            self.assertEqual(sum_overdue_by_province(path)["上海"], parse_amount("8"))
            with self.assertRaises(FileNotFoundError):
                read_previous_overdue(config.work_dir, "2026-12-01")

    def test_recorded_har_first_row(self):
        har = Path(__file__).resolve().parents[4] / "37-GN" / "GN37" / "10.4.188.14down.har"
        if not har.is_file():
            self.skipTest("录制 HAR 不在工作区")
        data = json.loads(har.read_text(encoding="utf-8"))
        html = ""
        for entry in data["log"]["entries"]:
            url = entry["request"]["url"]
            if entry["request"]["method"] == "POST" and url.rstrip("/").endswith(
                "/billing/exportcsv/list"
            ):
                html = entry["response"]["content"].get("text") or ""
                break
        rows = parse_offline_rows(html)
        self.assertGreaterEqual(len(rows), 1)
        first = rows[0]
        self.assertEqual(first.org_code, "00000100")
        self.assertEqual(first.menu, "大客户欠费账龄分析月报")
        self.assertEqual(first.status, "success")
        self.assertIn("overduearrearageagebycustmonth_billing", first.attachment)
        self.assertTrue(first.attachment.endswith("大客户欠费账龄分析月报00000100.csv"))


if __name__ == "__main__":
    unittest.main()
