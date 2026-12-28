# -*- coding: utf-8 -*-
"""GJ-12 周期规划、下载表校验、填表与失败重跑（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import tempfile
import unittest
from unittest.mock import patch

import openpyxl

from sudi_rpa.scenarios.gj_12 import _disk, _intranet, _page, _report
from sudi_rpa.scenarios.gj_12._config import config_for_entry
from sudi_rpa.scenarios.gj_12._const import COUNTRIES


def write_source(path, start, end, countries=COUNTRIES):
    """按平台导出版式写一张表格 HTML 的 .xls。"""
    ws = openpyxl.load_workbook(_disk.template_path()).active
    header = [str(c.value).replace("延误量.1", "延误量") for c in ws[1]]
    rows = [["出口全程时限"], [""], [
        "统计日期 : %s 至 %s" % tuple(d.strftime("%Y年%m月%d日") for d in (start, end))], header]
    for i, name in enumerate(countries + ("-",), 1):
        values = [str(100 + col) if col % 2 else "50.00%" for col in range(3, len(header) + 1)]
        rows.append([str(i) if name != "-" else "汇总", name] + values)
    width = len(header)
    body = "".join("<tr>%s</tr>" % "".join(
        "<td>%s</td>" % v.replace("<", "&lt;") for v in r + [""] * (width - len(r))) for r in rows)
    with open(path, "w", encoding="utf-8") as out:
        out.write("<html><body><table>%s</table></body></html>" % body)


class Gj12Tests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = tmp.name

    def config(self, **extra):
        return config_for_entry("intranet", {"基础文件夹路径": self.root, **extra})

    def run_flow(self, download=write_source, **extra):
        with patch.object(_intranet, "ensure_logged_in"), \
                patch.object(_page, "download_summary", side_effect=download) as dl:
            return _intranet.run_intranet(self.config(**extra)), dl

    def test_plan(self):
        day = dt.date(2026, 12, 28)
        self.assertEqual(_disk.plan_weeks(self.config(), day), ["2026-12-19"])
        folder = os.path.join(self.root, "GJ-12", "2026-12-05")
        os.makedirs(folder)
        open(os.path.join(folder, "ready.flag"), "w").close()
        self.assertEqual(_disk.plan_weeks(self.config(), day), ["2026-12-12", "2026-12-19"])
        with self.assertRaisesRegex(ValueError, "周六"):
            _disk.plan_weeks(self.config(数据日期="2026-12-25"))

    def test_report_filled_and_formulas_kept(self):
        outcomes, _ = self.run_flow(数据日期="2026-12-19")
        self.assertEqual([o["ok"] for o in outcomes], [True], outcomes)
        folder = os.path.join(self.root, "GJ-12", "2026-12-19")
        ws = openpyxl.load_workbook(_disk.report_path(folder, "2026-12-19")).active
        self.assertEqual((ws["B13"].value, ws["C13"].value, ws["E13"].value), ("美国", 103, 105))
        self.assertEqual(ws["D13"].value, "50.00%")
        self.assertEqual((ws["W2"].value, ws["Y2"].value), (123, 125))
        self.assertEqual(ws["N21"].value, "=J21/L21")
        self.assertTrue(_disk.report_path("", "2026-12-19").endswith("_2026-12-19_2026-12-25.xlsx"))

    def test_wrong_period_is_rejected_and_downloaded_again(self):
        def stale(path, start, end):
            write_source(path, start - dt.timedelta(days=7), end - dt.timedelta(days=7))

        outcomes, _ = self.run_flow(stale)
        self.assertIn("统计日期", outcomes[0]["message"])
        outcomes, dl = self.run_flow()
        self.assertTrue(outcomes[0]["ok"], outcomes)
        dl.assert_called_once()

    def test_missing_country_rejected(self):
        path = os.path.join(self.root, "x.xls")
        write_source(path, dt.date(2026, 12, 19), dt.date(2026, 12, 25), COUNTRIES[:-1])
        with self.assertRaisesRegex(ValueError, "美国"):
            _report.read_summary(path, "2026-12-19")


if __name__ == "__main__":
    unittest.main()
