# -*- coding: utf-8 -*-
"""FZ-81 日期、落盘规划、制表（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import tempfile
import unittest

import openpyxl

from sudi_rpa.runner import resolve_step_code
from sudi_rpa.scenarios.fz_81._config import config_for_entry
from sudi_rpa.scenarios.fz_81._disk import (
    daily_query_date,
    is_report_complete,
    plan_daily_periods,
    plan_download_periods,
    plan_run_periods,
    weekly_query_range,
)
from sudi_rpa.scenarios.fz_81._page import MAILTYPE_CODES, inout_flag_codes
from sudi_rpa.scenarios.fz_81._report import (
    build_report,
    output_filename,
    parse_query_range,
    read_claim_rates,
    template_path,
)


def _touch_daily(work_dir: str, day: str) -> None:
    folder = os.path.join(work_dir, day)
    os.makedirs(folder, exist_ok=True)
    run_day = dt.date.fromisoformat(day) + dt.timedelta(days=15)
    name = output_filename(
        "daily",
        dt.date.fromisoformat(day),
        dt.date.fromisoformat(day),
        run_day=run_day,
    )
    with open(os.path.join(folder, name), "wb") as handle:
        handle.write(b"PK")


class TestDates(unittest.TestCase):
    def test_daily_matches_requirement_t15(self):
        # 需求书：今日 9/20 → 查询 9/5；样例运行日 12-09 → 数据日 11-24
        self.assertEqual(daily_query_date(dt.date(2026, 9, 20)), "2026-09-05")
        self.assertEqual(daily_query_date(dt.date(2026, 12, 9)), "2026-11-24")

    def test_weekly_matches_requirement_example(self):
        # 需求书：今日 9/21 → 9/7～9/13
        self.assertEqual(
            weekly_query_range(dt.date(2026, 9, 21)),
            ("2026-09-07", "2026-09-13"),
        )

    def test_step_codes_hit_existing_shell(self):
        self.assertEqual(resolve_step_code("FZ-81-1"), ("FZ-81", "all"))
        self.assertEqual(resolve_step_code("FZ-81-1-2"), ("FZ-81", "all_ferry"))
        self.assertEqual(resolve_step_code("FZ-81-日报"), ("FZ-81", "daily"))
        self.assertEqual(resolve_step_code("FZ-81-周报"), ("FZ-81", "weekly"))


class TestPlan(unittest.TestCase):
    def test_no_history_runs_once(self):
        with tempfile.TemporaryDirectory() as work:
            today = dt.date(2026, 12, 9)
            periods = plan_daily_periods(work, today=today)
            self.assertEqual(periods, [("2026-11-24", "2026-11-24")])

    def test_backfill_only_gaps_in_window(self):
        with tempfile.TemporaryDirectory() as work:
            today = dt.date(2026, 12, 9)
            latest = "2026-11-24"
            # 近窗 10 个数据日：11-15 .. 11-24。留下 11-20 已有，并放一个更早的成功日。
            _touch_daily(work, "2026-11-10")
            _touch_daily(work, "2026-11-20")
            periods = plan_daily_periods(work, today=today)
            self.assertNotIn(("2026-11-10", "2026-11-10"), periods)
            self.assertNotIn(("2026-11-20", "2026-11-20"), periods)
            self.assertIn((latest, latest), periods)
            self.assertIn(("2026-11-15", "2026-11-15"), periods)
            self.assertNotIn(("2026-11-14", "2026-11-14"), periods)
            self.assertEqual(len(periods), 9)

    def test_manual_does_not_expand_lookback(self):
        with tempfile.TemporaryDirectory() as work:
            _touch_daily(work, "2026-11-24")
            periods = plan_daily_periods(
                work,
                today=dt.date(2026, 12, 9),
                manual_start="2026-11-01",
                manual_end="2026-11-02",
            )
            self.assertEqual(periods, [("2026-11-01", "2026-11-01"), ("2026-11-02", "2026-11-02")])

    def test_download_plan_skips_when_report_exists(self):
        with tempfile.TemporaryDirectory() as root:
            work = os.path.join(root, "FZ-81")
            _touch_daily(work, "2026-11-24")
            params = {
                "基础文件夹路径": root,
                "start_date": "",
                "end_date": "",
                "目标邮箱": ["a@b.c"],
                "发件邮箱": [{"address": "s@b.c", "password": "x"}],
                "登录信息": [{"平台地址": "", "用户编号": "u", "用户密码": "p"}],
            }
            config = config_for_entry("daily", params)
            # 固定今天：把数据日写成今天-15 对应的已有目录需要 today=2026-12-09
            # plan_download_periods 用 date.today()。这里直接测 plan_run 的“表齐且未摆渡仍要跑”。
            self.assertTrue(is_report_complete(work, "2026-11-24", "2026-11-24", daily=True))
            config.start_date = ""
            config.end_date = ""
            # 注入 today 通过 plan_run_periods
            self.assertEqual(
                plan_run_periods(config, today=dt.date(2026, 12, 9)),
                [("daily", "2026-11-24", "2026-11-24")],
            )
            self.assertEqual(plan_download_periods(config, today=dt.date(2026, 12, 9)), [])

    def test_one_step_rotates_daily_then_weekly(self):
        with tempfile.TemporaryDirectory() as root:
            params = {
                "基础文件夹路径": root,
                "start_date": "",
                "end_date": "",
                "目标邮箱": ["a@b.c"],
                "发件邮箱": [{"address": "s@b.c", "password": "x"}],
                "登录信息": [{"平台地址": "", "用户编号": "u", "用户密码": "p"}],
            }
            config = config_for_entry("all", params)
            today = dt.date(2026, 12, 9)
            week = weekly_query_range(today)
            self.assertEqual(
                plan_run_periods(config, today=today),
                [("daily", "2026-11-24", "2026-11-24"), ("weekly", week[0], week[1])],
            )
            _touch_daily(config.work_dir, "2026-11-24")
            self.assertEqual(
                plan_download_periods(config, today=today),
                [week],
            )
            config.start_date = "2026-11-24"
            config.end_date = "2026-11-24"
            self.assertEqual(
                plan_run_periods(config, today=today),
                [("daily", "2026-11-24", "2026-11-24")],
            )


class TestReport(unittest.TestCase):
    def _source(self, path: str, start: str, end: str, rows: list[tuple]) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(1, 1).value = "创建时间：%s 00:00:00  至：%s 23:59:59" % (start, end)
        ws.cell(3, 3).value = "理赔全阶段"
        ws.cell(4, 3).value = "及时件数"
        ws.cell(4, 4).value = "未及时件数"
        ws.cell(4, 5).value = "理赔及时处理率(%)"
        for i, (prov, city, rate) in enumerate(rows, start=5):
            ws.cell(i, 1).value = prov
            ws.cell(i, 2).value = city
            ws.cell(i, 5).value = rate
        wb.save(path)

    def test_fill_matches_header_and_formula(self):
        with tempfile.TemporaryDirectory() as folder:
            raw = os.path.join(folder, "raw.xlsx")
            self._source(
                raw,
                "2026-11-24",
                "2026-11-24",
                [
                    ("北京市", None, 0.9972),
                    ("天津市", None, 0.95),
                    ("河北省", None, 0.99),
                    ("山西省", None, 0.99),
                    ("内蒙古自治区", None, 0.99),
                    ("辽宁省", None, 0.99),
                    ("吉林省", None, 0.99),
                    ("黑龙江省", None, 0.99),
                    ("上海市", None, 0.99),
                    ("江苏省", None, 0.99),
                    ("浙江省", None, 0.99),
                    ("安徽省", None, 0.99),
                    ("福建省", None, 0.99),
                    ("江西省", None, 0.99),
                    ("山东省", None, 0.99),
                    ("河南省", None, 0.99),
                    ("湖北省", None, 0.99),
                    ("湖南省", None, 0.99),
                    ("广东省", None, 0.99),
                    ("广西壮族自治区", None, 0.99),
                    ("海南省", None, 0.99),
                    ("重庆市", None, 0.99),
                    ("四川省", None, 0.99),
                    ("贵州省", None, 0.99),
                    ("云南省", None, 0.99),
                    ("西藏自治区", None, 0.99),
                    ("陕西省", None, 0.99),
                    ("甘肃省", None, 0.99),
                    ("青海省", None, 0.99),
                    ("宁夏回族自治区", None, 0.99),
                    ("新疆维吾尔自治区", None, 0.99),
                    ("总部", None, 0.5),
                    ("合计", None, 0.9952),
                ],
            )
            out = build_report(
                "daily",
                raw,
                folder,
                expect_start="2026-11-24",
                expect_end="2026-11-24",
                run_day=dt.date(2026, 12, 9),
                template=template_path(),
            )
            self.assertTrue(out.endswith("理赔及时率（T-15）-2026-12-09.xlsx"))
            wb = openpyxl.load_workbook(out)
            ws = wb.active
            self.assertEqual(ws["D1"].value, "理赔及时率-11月24日")
            self.assertEqual(ws["D2"].value, 0.9952)
            self.assertEqual(ws["D3"].value, 0.9972)
            self.assertEqual(ws["D4"].value, 0.95)
            self.assertEqual(ws["E2"].value, '=IF(D2<C2,"未达标","达标")')
            # 总部不进表
            names = [ws.cell(r, 2).value for r in range(2, ws.max_row + 1)]
            self.assertNotIn("总部", names)

    def test_recorded_filters_and_exports(self):
        self.assertEqual(MAILTYPE_CODES, ("1", "2"))
        codes = inout_flag_codes()
        self.assertNotIn("ordinaryPackage", codes)
        self.assertIn("inPackage", codes)
        root = os.path.abspath(
            os.path.join(
                os.path.dirname(__file__),
                "..",
                "..",
                "..",
                "..",
                "81-FZ",
                "81",
            )
        )
        daily = os.path.join(root, "日", "biz_comp_deal_timely_new.xlsx")
        weekly = os.path.join(root, "月", "biz_comp_deal_timely_new.xlsx")
        self.assertTrue(os.path.isfile(daily), daily)
        start, end = parse_query_range(daily)
        self.assertEqual((start.isoformat(), end.isoformat()), ("2026-11-25", "2026-11-25"))
        rates, national = read_claim_rates(daily)
        self.assertAlmostEqual(national, 0.9967, places=4)
        self.assertIn("北京", rates)
        self.assertNotIn("总部", rates)
        self.assertEqual(len(rates), 31)
        start, end = parse_query_range(weekly)
        self.assertEqual((start.isoformat(), end.isoformat()), ("2026-11-23", "2026-11-29"))


if __name__ == "__main__":
    unittest.main()
