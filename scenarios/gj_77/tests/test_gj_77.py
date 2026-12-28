# -*- coding: utf-8 -*-
"""GJ-77 配置映射、查询表单、补数规划（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import tempfile
import unittest
from unittest.mock import patch

from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.scenarios.gj_77 import _disk, _intranet, _workorder
from sudi_rpa.scenarios.gj_77._config import config_for_entry
from sudi_rpa.scenarios.gj_77._const import DEMAND


class ConfigTests(unittest.TestCase):
    def test_builtin_config_has_fourteen_and_five_rules(self):
        time_codes, interrupt_codes = _workorder._config_codes(_workorder.DEFAULT_CONFIG)
        self.assertEqual(len(time_codes["enriched_rules"]), 14)
        self.assertEqual(len(interrupt_codes["enriched_rules"]), 5)
        first = time_codes["enriched_rules"][0]
        self.assertEqual(first["country_code"], "RU")
        self.assertEqual(first["work_sect_code"], "EMS")
        self.assertEqual(interrupt_codes["scheme"], "1-3-5-7-10")

    def test_unknown_country_is_rejected(self):
        broken = {
            "dictionaries": _workorder.DEFAULT_CONFIG["dictionaries"],
            "productCodeMapping": _workorder.DEFAULT_CONFIG["productCodeMapping"],
            "configuration": {
                "timeliness": {
                    "continents": ["欧洲"],
                    "countries": ["火星"],
                    "workSects": ["EMS"],
                },
                "interrupt": {
                    "continents": ["美洲"],
                    "countries": ["美国"],
                    "workSects": ["EMS"],
                    "scheme": "方案0825",
                    "startDays": 7,
                    "endDays": 1,
                },
            },
        }
        with self.assertRaisesRegex(ValueError, "火星"):
            _workorder._config_codes(broken)


class FormTests(unittest.TestCase):
    def test_timeliness_week_window_uses_previous_complete_week(self):
        rule = _workorder._config_codes(_workorder.DEFAULT_CONFIG)[0]["enriched_rules"][0]
        form = _workorder._timeliness_query_form_for_rule(
            "2026-09-23", dt.date(2026, 9, 24), rule, zs_jsp="H")
        self.assertEqual(form["DWM"], "week")
        self.assertEqual(form["beginDate"], "20260923")
        self.assertEqual(form["endDate"], "20260923")
        self.assertEqual(form["weekbeginDate"], "20260914")
        self.assertEqual(form["weekendDate"], "20260920")
        self.assertEqual(form["destCountryCode"], "RU")
        self.assertEqual(form["zsJsp"], "H")

    def test_interrupt_window_follows_rule_days(self):
        rule = _workorder._config_codes(_workorder.DEFAULT_CONFIG)[1]["enriched_rules"][0]
        form = _workorder._interrupt_query_form_for_rule(dt.date(2026, 9, 24), rule, "88")
        start = dt.date(2026, 9, 24) - dt.timedelta(days=rule["start_days"])
        end = dt.date(2026, 9, 24) - dt.timedelta(days=rule["end_days"])
        self.assertEqual(form["beginTime"], start.strftime("%Y%m%d"))
        self.assertEqual(form["endTime"], end.strftime("%Y%m%d"))
        self.assertEqual(form["interruptId"], "88")
        self.assertEqual(form["dimension"], "2")


class PlanTests(unittest.TestCase):
    def config(self, root, **extra):
        return config_for_entry("intranet", {"基础文件夹路径": root, **extra})

    def test_no_history_only_runs_yesterday(self):
        with tempfile.TemporaryDirectory() as root:
            cfg = self.config(root)
            with patch("sudi_rpa.scenarios.gj_77._disk.dt") as mocked:
                mocked.date.today.return_value = dt.date(2026, 12, 28)
                mocked.timedelta = dt.timedelta
                mocked.date.fromisoformat = dt.date.fromisoformat
                self.assertEqual(_disk.plan_data_dates(cfg), ["2026-12-27"])

    def test_history_backfills_gaps_inside_ten_days(self):
        with tempfile.TemporaryDirectory() as root:
            cfg = self.config(root)
            os.makedirs(_disk.scene_day_dir(cfg.work_dir, "2026-12-20"))
            open(os.path.join(_disk.scene_day_dir(cfg.work_dir, "2026-12-20"), "ready.flag"), "w").close()
            with patch("sudi_rpa.scenarios.gj_77._disk.dt") as mocked:
                mocked.date.today.return_value = dt.date(2026, 12, 28)
                mocked.timedelta = dt.timedelta
                mocked.date.fromisoformat = dt.date.fromisoformat
                planned = _disk.plan_data_dates(cfg)
            self.assertEqual(planned[0], "2026-12-21")
            self.assertEqual(planned[-1], "2026-12-27")
            self.assertNotIn("2026-12-20", planned)

    def test_manual_dates_skip_backfill(self):
        cfg = self.config("/tmp/gj77", 数据日期="2026-12-12,2026-12-13")
        self.assertEqual(_disk.plan_data_dates(cfg), ["2026-12-12", "2026-12-13"])

    def test_work_dir_uses_demand_code(self):
        cfg = self.config("/data")
        self.assertTrue(cfg.work_dir.endswith(DEMAND))


class HandlerConfigPathTests(unittest.TestCase):
    def test_prefers_gj77_config_then_legacy_124(self):
        with tempfile.TemporaryDirectory() as root:
            set_root_dir(root)
            handler = _workorder.Gj77Handler(task_id=DEMAND)
            self.assertEqual(handler._config_path(), os.path.join(root, DEMAND, "config.json"))
            os.makedirs(os.path.join(root, "124"))
            with open(os.path.join(root, "124", "config.json"), "w", encoding="utf-8") as stream:
                stream.write("{}")
            self.assertEqual(handler._config_path(), os.path.join(root, "124", "config.json"))
            os.makedirs(os.path.join(root, DEMAND))
            with open(os.path.join(root, DEMAND, "config.json"), "w", encoding="utf-8") as stream:
                stream.write("{}")
            self.assertEqual(handler._config_path(), os.path.join(root, DEMAND, "config.json"))


class RetryTests(unittest.TestCase):
    def test_unready_rerun_rebuilds_process_before_mail(self):
        with tempfile.TemporaryDirectory() as root:
            cfg = config_for_entry(
                "intranet", {"基础文件夹路径": root, "目标邮箱": "ops@example.com"})
            folder = _disk.scene_day_dir(cfg.work_dir, "2026-12-27")
            os.makedirs(folder)
            flag = os.path.join(folder, "processed.flag")
            with open(flag, "w", encoding="utf-8") as stream:
                stream.write("processed")
            csv_path = os.path.join(folder, "境外时限与断更监控结果汇总.csv")
            with open(csv_path, "w", encoding="utf-8") as stream:
                stream.write("ok")

            class FakeHandler:
                saw_flag = None

                def is_download_complete(self, data_date):
                    return True

                def process(self, data_date):
                    self.saw_flag = os.path.isfile(flag)
                    return {"output_path": csv_path, "messages": {"时限预警": "预警"}}

                def send_mail(self, data_date):
                    return "sent"

                def mark_ready(self, data_date):
                    with open(os.path.join(folder, "ready.flag"), "w", encoding="utf-8") as stream:
                        stream.write("ready")

            fake = FakeHandler()
            with patch.object(_intranet, "ensure_logged_in"), \
                    patch.object(_intranet, "_handler", return_value=fake):
                outcome = _intranet._run_one_day(cfg, "2026-12-27", logged_in=[False])
            self.assertFalse(fake.saw_flag)
            self.assertTrue(outcome["ok"])
