# -*- coding: utf-8 -*-
"""GJ-13 周期规划、P90、跨年与辅助表让位（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import re
import tempfile
import unittest
from unittest.mock import patch
from urllib.parse import parse_qsl

import openpyxl
from openpyxl.utils import column_index_from_string as col_no

from sudi_rpa.scenarios.gj_13 import _disk, _intranet, _page, _report
from sudi_rpa.scenarios.gj_13._config import config_for_entry
from sudi_rpa.scenarios.gj_13._const import N21_FILE_KEYWORD, N21_SCENE_DIR
from sudi_rpa.scenarios.gj_13._detail import (
    METRICS, NO_DATA, REQUIRED_COLUMNS, TOTAL, compute_p90, percentile90,
)

STATS = {TOTAL: dict(zip(METRICS, (21, 2, 12, 8, 1, 2, 3, 4, 5, 6, 7))),
         "美国": dict(zip(METRICS, (20,) * 11))}


def write_scene_ten(folder, days_18_reached=90):
    """场景十周报：三组业务量各 100×国家数，达标量由 days_18_reached 调整。"""
    os.makedirs(folder)
    bands = list(_report._BANDS)
    book = openpyxl.Workbook()
    book.active.append(["序号", "寄达国家/地区", "业务量"] + bands + ["延误量", "延误量.1"])
    for i, name in enumerate(_report._DAY_18 + _report._DAY_15 + (_report._DAY_9,), 1):
        reached = days_18_reached if name in _report._DAY_18 else 90
        book.active.append([str(i), name, 100, reached, 0, 0, 0, 0, 50, 10])
    path = os.path.join(folder, N21_FILE_KEYWORD + "_x.xlsx")
    book.save(path)
    return path


def evaluate_aux(ws, label):
    """按公式文本实际取数：MATCH(周次) → D7 区域第 13 行。"""
    aux = _report._find_cell(ws, "辅助表").column
    for row in range(14, ws.max_row + 1):
        if ws.cell(row, aux).value == label:
            formula = ws.cell(row, aux + 1).value
            end = re.search(r"\$D\$12:\$([A-Z]+)\$12", formula).group(1)
            titles = [ws.cell(12, c).value for c in range(4, col_no(end) + 1)]
            return ws.cell(13, 4 + titles.index(label)).value
    raise AssertionError(label)


class PlanTests(unittest.TestCase):
    def config(self, root, **extra):
        return config_for_entry("intranet", {"基础文件夹路径": root, **extra})

    def test_monday_window_matches_old_app(self):
        self.assertEqual(_disk.target_week_start(dt.date(2026, 12, 14)), "2026-12-05")
        self.assertEqual(_disk.target_week_start(dt.date(2027, 1, 3)), "2026-12-19")

    def test_catch_up_from_seed_then_idle(self):
        with tempfile.TemporaryDirectory() as root:
            cfg = self.config(root)
            day = dt.date(2026, 12, 28)
            self.assertEqual(_disk.plan_weeks(cfg, day), ["2026-12-12", "2026-12-19"])
            for week in ("2026-12-12", "2026-12-19"):
                os.makedirs(_disk.week_dir(cfg.work_dir, week))
                open(os.path.join(_disk.week_dir(cfg.work_dir, week), "ready.flag"), "w").close()
            self.assertEqual(_disk.plan_weeks(cfg, day), [])

    def test_manual_date_must_be_saturday(self):
        with self.assertRaisesRegex(ValueError, "周六"):
            _disk.plan_weeks(self.config("/x", 数据日期="2026-12-14"))
        self.assertEqual(_disk.plan_weeks(self.config("/x", 数据日期="2026-12-12")), ["2026-12-12"])

    def test_report_name(self):
        self.assertTrue(_disk.report_path("d", "2026-12-05").endswith("周报2026-12-14.xlsx"))


RESULT_HTML = """
<form id="exportForm" action="/report-web/a/report/exportwholelimitnew/export">
<input name="workSect" value="EMS,EYB"><input name="timeLimit" value="3,4">
<input name="DWM" value="day"><input name="beginDate" value="20261219">
<input name="endDate" value="20261225"><input name="weekbeginDate" value="20261221">
<input name="weekendDate" value="20261227"><input name="monthbeginDate" value="202611">
<input name="monthendDate" value="202611"><input name="TJ" value="1">
<input name="transType" value="A"><input name="jiankongtype" value="0">
<input name="tdtjfs" value="0"><input name="transClass" value="">
<input name="tcType" value="1"><input name="isZr" value="0">
<input name="productCode" value=""><input name="vipFlag" value="">
</form>
<table>
<tr><th>汇总</th>
<th><a href="javascript:onclickShowDetailDay('','','','','','AM,AU','','3','4','10','ALL')">10</a></th>
<th><a href="javascript:onclickShowDetail('','','','','','AM,AU,AZ','','3','6','ALL')">6</a></th>
<th><a href="javascript:onclickShowDetail('','','','','','AM,AU,AZ','','1','25034','ALL')">25034</a></th>
<th><a href="javascript:onclickShowDetail('','','','','','AM,AU,AZ','','2','10302','ALL')">10302</a></th>
</tr>
</table>
"""

DETAIL_HTML = """
<form id="exportForm" method="post" action="/report-web/a/report/exportwholelimitnew/export">
<input name="workSect" value="EMS,EYB"><input name="timeLimit" value="3,4">
<input name="beginDate" value="20261212"><input name="endDate" value="20261218">
<input name="isAll" value="2"><input name="limitN" value="1">
<input name="shuliang" value="600749">
</form>
<script>
function exportdata(){
  $.ajax({url:'/report-web/a/report/exportwholelimitnew/exportDetailOss',
          data:$('#exportForm').serialize(), dataType:'json', type:'POST'});
}
</script>
"""


class PageTests(unittest.TestCase):
    def test_result_form_matches_query_codes_and_recorded_week(self):
        form = _page.result_form(dt.date(2026, 12, 19), dt.date(2026, 12, 25),
                                 dt.date(2026, 12, 28))
        self.assertEqual(form["workSect"], "EMS,EYB")
        self.assertEqual(form["timeLimit"], "3,4")
        self.assertEqual(form["destCountryCode"],
                         "AM,AU,AZ,BR,BY,CA,DE,ES,FR,GB,IT,JP,KG,KR,KZ,RU,US,UZ")
        self.assertEqual(form["workSectName"], ["EMS", "EYB"])
        self.assertEqual(form["timeLimitName"], ["3", "4"])
        self.assertEqual(form["TJ"], "1")
        self.assertEqual(
            (form["beginDate"], form["endDate"], form["weekbeginDate"],
             form["weekendDate"], form["monthbeginDate"], form["monthendDate"]),
            ("20261219", "20261225", "20261221", "20261227", "202611", "202611"))

    def test_first_delay_keeps_country_commas_and_skips_day_link(self):
        count, call_args = _page.first_delay(RESULT_HTML)
        self.assertEqual(count, 25034)
        self.assertEqual(_page._args(call_args)[5], "AM,AU,AZ")
        self.assertEqual(_page._args(call_args)[7], "1")

    def test_detail_query_follows_result_page_script(self):
        _, call_args = _page.first_delay(RESULT_HTML)
        query = dict(parse_qsl(_page.detail_query(RESULT_HTML, call_args),
                               keep_blank_values=True))
        self.assertEqual(query["workSect"], "EMS,EYB")
        self.assertEqual(query["timeLimit"], "3,4")
        self.assertEqual(query["destCountryCode"], "AM,AU,AZ")
        self.assertEqual(query["limitN"], "1")
        self.assertEqual(query["shuliang"], "25034")
        self.assertEqual(query["beginDate"], "20261219")
        self.assertEqual(
            [k for k, _ in parse_qsl(_page.detail_query(RESULT_HTML, call_args),
                                     keep_blank_values=True)],
            ["productCode", "vipFlag", "userProvinceCode", "userCityCode",
             "userCountyCode", "userOrgCode", "provinceCode", "cityCode", "orgCode",
             "workSect", "destCountryCode", "destOrgCode", "destOrg", "timeLimit",
             "DWM", "beginDate", "endDate", "weekbeginDate", "weekendDate",
             "monthbeginDate", "monthendDate", "TJ", "ecommerceNo", "transType",
             "newFlightNumber", "countyCode", "sender", "limitN", "shuliang",
             "dataSource", "flightNumber", "tdtjfs", "jiankongtype", "transClass",
             "tcType", "isZr"])

    def test_export_fields_follow_detail_form_not_form_action(self):
        fields = dict(_page.export_fields(DETAIL_HTML))
        self.assertEqual(fields["workSect"], "EMS,EYB")
        self.assertEqual(fields["isAll"], "2")
        self.assertEqual(fields["limitN"], "1")
        self.assertEqual(fields["shuliang"], "600749")
        self.assertEqual(_page.EXPORT_OSS_PATH,
                         "/report-web/a/report/exportwholelimitnew/exportDetailOss")
        with self.assertRaisesRegex(ValueError, "没有导出表单"):
            _page.export_fields(
                '<form id="searchForm" action="/report-web/a/report/exportwholelimitnew/detail"></form>')

    def test_oss_url_reads_success_json(self):
        self.assertEqual(
            _page.oss_url('{"message":"http://oss.example/detail.csv","status":"success"}'),
            "http://oss.example/detail.csv")
        with self.assertRaisesRegex(ValueError, "明细导出失败"):
            _page.oss_url('{"message":"busy","status":"fail"}')


class DetailTests(unittest.TestCase):
    def test_percentile(self):
        self.assertEqual(percentile90([]), NO_DATA)
        self.assertEqual(percentile90([5]), 5)
        self.assertAlmostEqual(percentile90(list(range(1, 11))), 9.1)

    def test_grouping_and_negative_diff_ignored(self):
        row = {c: "" for c in REQUIRED_COLUMNS}
        row.update({"邮件号": "EA1CN", "寄达国家/地区": "美国", "全程时限(天)": "8",
                    "交航时间": "2026-12-02 23:00:00", "承运商接收": "2026-12-01 01:00:00",
                    "启运信息": "2026/12/3 1:00"})
        stats, count = compute_p90([row, dict(row, 邮件号="LZ1CN")])
        self.assertEqual(count, 2)
        self.assertEqual(set(stats), {"美国", "美国EMS", "美国e邮宝", TOTAL})
        self.assertEqual(stats["美国"]["交航-承运商接收"], NO_DATA)
        self.assertEqual(stats["美国EMS"]["承运商接收-启运"], 2)


class ReportTests(unittest.TestCase):
    def test_label_rule(self):
        self.assertEqual(_report.next_week_label("12.4周\n（1205-1211）"), "1.1周")
        self.assertEqual(_report.next_week_label("2026.12.4周"), "2027.1.1周")
        self.assertEqual(_report.next_week_label("2026.4.5周"), "2026.5.1周")

    def build(self, root, weeks):
        base, previous = _disk.template_path(), _disk.period_text("2026-12-05")
        info = None
        for week in weeks:
            out = os.path.join(root, week, "r.xlsx")
            period = _disk.period_text(week)
            info = _report.build_report(base, out, STATS, 0.9, period, previous)
            base, previous = out, period
        return base, info

    def test_cross_year_and_aux_moves(self):
        with tempfile.TemporaryDirectory() as root:
            path, info = self.build(root, ["2026-12-12"])
            self.assertEqual(info["label"], "2027.1.1周")
            book = openpyxl.load_workbook(path)
            ws = book["分析试图"]
            self.assertEqual([ws["DC%d" % r].value for r in range(12, 17)],
                             ["2027.1.1周", 21, 2, 12, 8])
            self.assertEqual(ws["DB12"].value, "2026.12.4周")
            self.assertEqual(_report._find_cell(ws, "辅助表").column, col_no("DC") + 60)
            self.assertEqual(evaluate_aux(ws, "2027.1.1周"), 21)
            self.assertEqual(evaluate_aux(ws, "2026.12.4周"), 22)
            self.assertIn("&FL13&", ws["D17"].value)
            dept = book["部门考核指标"]
            self.assertEqual(dept["CQ2"].value, "1.1周\n（1212-1218）")
            self.assertEqual(dept["CQ4"].value, 0.9)
            self.assertIn("$AO$4:$CQ$4", dept._charts[0].series[1].val.numRef.f)
            p90 = book["90分位结果-辅助公式"]
            self.assertEqual((p90["A3844"].value, p90["B3844"].value, p90["M3844"].value),
                             (TOTAL, 22, "1205-1211"))
            self.assertEqual((p90["B2"].value, p90["B3"].value, p90["B50"].value),
                             (20, NO_DATA, 21))

    def test_trend_has_every_week(self):
        with tempfile.TemporaryDirectory() as root:
            path, _ = self.build(root, ["2026-12-12", "2026-12-19", "2026-12-26", "2027-01-02"])
            ws = openpyxl.load_workbook(path)["分析试图"]
            series = ws._charts[0].series[0]
            col, first, last = re.search(r"\$([A-Z]+)\$(\d+):\$[A-Z]+\$(\d+)",
                                         series.cat.strRef.f).groups()
            labels = [ws["%s%d" % (col, r)].value for r in range(int(first), int(last) + 1)]
            start = col_no("BF")
            self.assertEqual(labels, [ws.cell(12, start + i).value for i in range(len(labels))])
            self.assertEqual((labels[0], labels[-1]), ("2026.1.1周", "2027.1.4周"))
            self.assertIn("2026.8.1周", labels)
            stage = _report._find_cell(ws, "90分位天数")
            self.assertEqual(ws.cell(stage.row + 1, stage.column).value, "leg2环节")
            self.assertEqual(ws.cell(stage.row + 1, stage.column + 1).value, "=筛选条件!C7")

    def test_wrong_base_rejected(self):
        with tempfile.TemporaryDirectory() as root:
            with self.assertRaisesRegex(ValueError, "拒绝追加"):
                _report.build_report(_disk.template_path(), os.path.join(root, "r.xlsx"),
                                     STATS, 0.9, "1219-1225", "1212-1218")


class FlowTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = tmp.name
        self.params = {"基础文件夹路径": self.root, "场景十结果路径": self.root,
                       "数据日期": "2026-12-12,2026-12-19"}

    def legacy(self, week_end):
        return write_scene_ten(os.path.join(self.root, N21_SCENE_DIR, week_end[:7], week_end))

    def test_n21_recalculated_from_rows(self):
        path = write_scene_ten(os.path.join(self.root, "a"), days_18_reached=60)
        self.assertAlmostEqual(_report.read_n21(path), (3 * 60 + 5 * 90 + 90) / 900)

    def test_new_gj12_result_preferred_once_processed(self):
        old = self.legacy("2026-12-18")
        folder = os.path.join(self.root, "GJ-12", "2026-12-12")
        new = write_scene_ten(folder)
        work_dir = os.path.join(self.root, "GJ-13")
        self.assertEqual(_disk.resolve_n21_report(work_dir, self.root, "2026-12-12"), old)
        open(os.path.join(folder, "processed.flag"), "w").close()
        self.assertEqual(_disk.resolve_n21_report(work_dir, self.root, "2026-12-12"), new)

    @staticmethod
    def fake_download(path, start, end):
        header = sorted(REQUIRED_COLUMNS)
        row = {c: "2026-12-10 01:00:00" for c in header}
        row.update({c: "5" for c in header if "(天)" in c})
        row.update({"邮件号": "EA1CN", "寄达国家/地区": "美国"})
        with open(path, "w", encoding="utf-8") as f:
            f.write(",".join(header) + "\n" + ",".join(row[c] for c in header) + "\n")
        return 1

    def run_flow(self):
        cfg = config_for_entry("intranet", self.params)
        with patch.object(_intranet, "ensure_logged_in"), \
                patch.object(_page, "download_detail", side_effect=self.fake_download) as dl:
            return _intranet.run_intranet(cfg), dl

    def test_two_weeks_chain(self):
        self.legacy("2026-12-18")
        self.legacy("2026-12-25")
        outcomes, _ = self.run_flow()
        self.assertEqual([o["ok"] for o in outcomes], [True, True], outcomes)
        path = _disk.report_path(os.path.join(self.root, "GJ-13", "2026-12-19"), "2026-12-19")
        self.assertEqual(openpyxl.load_workbook(path)["分析试图"]["DD12"].value, "2027.1.2周")

    def test_missing_n21_stops_before_download(self):
        outcomes, dl = self.run_flow()
        self.assertEqual(len(outcomes), 1)
        self.assertFalse(outcomes[0]["ok"])
        self.assertIn("场景十", outcomes[0]["message"])
        dl.assert_not_called()


if __name__ == "__main__":
    unittest.main()
