# -*- coding: utf-8 -*-
"""SC-21 日期规划、22/13 任务构建、HAR 口径 URL、预警头、文件嗅探、打包与 runner 集成测试。"""
from __future__ import annotations

import datetime as dt
import os
import tempfile
import unittest
from unittest import mock
import zipfile
from urllib.parse import parse_qs, urlparse

from sudi_rpa import runner
from sudi_rpa.platforms.crm.const import HOME_PAGE
from sudi_rpa.scenarios.sc_21._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.sc_21._disk import (
    archive_file_name,
    build_mail_archive,
    build_table_specs,
    build_weekly_mail_archive,
    build_weekly_monthly_mail_archive,
    build_weekly_monthly_table_specs,
    build_weekly_table_specs,
    clear_scene_outputs,
    clear_weekly_monthly_outputs,
    clear_weekly_outputs,
    last_week_sunday,
    missing_tables,
    plan_data_dates,
    plan_weekly_data_dates,
    plan_weekly_monthly_data_dates,
    report_month_start_for_run,
    require_report_month_start,
    resolve_target_path,
    resolved_table_paths,
    same_day_last_year,
    scene_day_dir,
    sniff_table_bytes,
    tables_complete,
    weekly_archive_file_name,
    weekly_day_dir,
    weekly_income_range,
    weekly_missing_tables,
    weekly_monthly_archive_file_name,
    weekly_monthly_day_dir,
    weekly_monthly_missing_tables,
    weekly_monthly_resolved_table_paths,
    weekly_monthly_tables_complete,
    weekly_resolved_table_paths,
    weekly_tables_complete,
)
from sudi_rpa.scenarios.sc_21._export import (
    _check_warning_json_error,
    build_report_params,
    build_report_url,
    build_warning_user_info_header,
)
from sudi_rpa.scenarios.sc_21._handler import (
    Sc21Handler,
    Sc21WeeklyHandler,
    Sc21WeeklyMonthlyHandler,
)


_SAMPLE_USER_INFO = {
    "username": "丁翔",
    "id": 60600677165,
    "orgName": "中国邮政集团有限公司寄递事业部本部市场部营销管理处",
    "orgId": 696,
    "orgCode": "00000696",
    "orgLevel": 2,
    "staffId": 606004058379,
    "staffCode": "04254869",
    "code": "04254869",
    "serviceCode": "11",
    "industryType": "B",
    "districtId": "100000",
    "districtTypeId": "60",
    "crmStaffCode": "5022426141",
}


def _make_fake_xlsx(path: str) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/worksheets/sheet1.xml", "<worksheet><sheetData/></worksheet>")


class TestSc21DatesAndSpecs(unittest.TestCase):
    def test_report_month_start_cross_year(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2027, 1, 3)),
            dt.date(2026, 12, 1),
        )
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 25)),
            dt.date(2026, 11, 1),
        )

    def test_require_report_month_start_rejects_non_first_day(self):
        self.assertEqual(require_report_month_start("2026-11-01"), "2026-11-01")
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-02")
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11")

    def test_build_table_specs_regular_month_22_tables(self):
        specs = build_table_specs("2026-11-01")
        self.assertEqual(len(specs), 22)
        self.assertEqual(specs[0].kind, "warning")
        self.assertEqual(specs[0].filename, "预警简报_202611.xlsx")
        filenames = [s.filename for s in specs]
        self.assertEqual(len(set(filenames)), 22)
        self.assertEqual(sum(1 for s in specs if s.kind == "c002"), 6)
        self.assertEqual(sum(1 for s in specs if s.kind == "c006"), 12)
        self.assertEqual(sum(1 for s in specs if s.kind == "c014"), 1)
        self.assertEqual(sum(1 for s in specs if s.kind == "c005"), 1)
        self.assertEqual(sum(1 for s in specs if s.kind == "c001"), 1)

    def test_build_table_specs_january_13_tables(self):
        specs = build_table_specs("2026-01-01")
        self.assertEqual(len(specs), 13)
        self.assertEqual(sum(1 for s in specs if s.round_name == "区间"), 0)
        self.assertEqual(sum(1 for s in specs if s.kind == "c002"), 3)
        self.assertEqual(sum(1 for s in specs if s.kind == "c006"), 6)

    def test_plan_data_dates_idempotent_and_manual_override(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = IntranetConfig(work_dir=os.path.join(tmp, "SC-21"), root_dir=tmp)
            self.assertEqual(
                plan_data_dates(cfg, today=dt.date(2026, 12, 3)),
                ["2026-11-01"],
            )
            folder = scene_day_dir(cfg.work_dir, "2026-11-01")
            os.makedirs(folder, exist_ok=True)
            with open(os.path.join(folder, "ready.flag"), "w", encoding="utf-8") as f:
                f.write("ready")
            self.assertEqual(plan_data_dates(cfg, today=dt.date(2026, 12, 3)), [])

            manual_cfg = IntranetConfig(
                work_dir=cfg.work_dir,
                root_dir=tmp,
                data_dates=("2026-11-01",),
            )
            self.assertEqual(
                plan_data_dates(manual_cfg, today=dt.date(2026, 12, 3)),
                ["2026-11-01"],
            )


class TestSc21UrlsAndHeaders(unittest.TestCase):
    def test_c002_params(self):
        specs = {s.key: s for s in build_table_specs("2026-11-01")}
        p_all = build_report_params(_SAMPLE_USER_INFO, specs["c002_单月_全部"])
        self.assertEqual(p_all["STOCK_INCREASE_1"], "2")
        self.assertEqual(p_all["IS_STATIS_TIME"], "+")
        self.assertEqual(p_all["SHOW_TYPE_1"], "1")
        self.assertEqual(p_all["IS_STATIS_TYPE_1"], "1")
        self.assertEqual(p_all["TOTAL_LEVEL_1"], "2")
        self.assertEqual(p_all["LEVEL_START_1"], "2026-11")
        self.assertEqual(p_all["CRMSTAFFCODE"], "5022426141")
        self.assertEqual(p_all["fine_username"], "5022426141")

        p_new = build_report_params(_SAMPLE_USER_INFO, specs["c002_区间_新增"])
        self.assertEqual(p_new["STOCK_INCREASE_1"], "1")
        self.assertEqual(p_new["IS_STATIS_TIME"], "1")
        self.assertEqual(p_new["STATIS_DATE_START_1"], "2026-01")
        self.assertEqual(p_new["STATIS_DATE_END_1"], "2026-11")
        self.assertEqual(p_new["CONT_DATE_START_1"], "2025-01")
        self.assertEqual(p_new["CONT_DATE_END_1"], "2025-11")

    def test_c006_params_including_non_eco_and_range_linked_dates(self):
        specs = {s.key: s for s in build_table_specs("2026-11-01")}
        p_non_eco = build_report_params(
            _SAMPLE_USER_INFO, specs["c006_区间_全选-非电商"]
        )
        self.assertEqual(p_non_eco["LOST_CUST_TYPE_1"], "0")
        self.assertEqual(
            p_non_eco["SPEC_TYPE_ID_1"], "01','02','03','04','06','999998"
        )
        self.assertEqual(p_non_eco["CUST_MAST_DATE_1"], "2026-11-30")
        self.assertEqual(p_non_eco["LEVEL_START_1"], "2026-10")
        self.assertEqual(p_non_eco["LEVEL_END_1"], "2025-11")
        self.assertEqual(p_non_eco["TOTAL_LEVEL_1"], "2")
        self.assertEqual(p_non_eco["IS_STATIS_TYPE_1"], "1")

        p_combo = build_report_params(_SAMPLE_USER_INFO, specs["c006_单月_特快加快包"])
        self.assertEqual(p_combo["SPEC_TYPE_ID_1"], "01','02")
        self.assertEqual(p_combo["LOST_CUST_TYPE_1"], "1")

    def test_c014_c005_c001_params_and_op_view(self):
        specs = {s.key: s for s in build_table_specs("2026-01-01")}
        p014 = build_report_params(_SAMPLE_USER_INFO, specs["c014"])
        self.assertEqual(p014["CUST_STAT"], "1")
        self.assertEqual(p014["FULL_SPEC"], "0")
        self.assertEqual(p014["STATIS_MONTH_1"], "2026-01")
        self.assertEqual(p014["STAT_DATE_2"], "2026-01-31")

        url005 = build_report_url(_SAMPLE_USER_INFO, specs["c005"])
        q005 = parse_qs(urlparse(url005).query)
        self.assertEqual(q005["op"][0], "view")
        self.assertEqual(q005["ACC_TYPE_1"][0], "2")
        self.assertEqual(q005["IS_MAX"][0], "1")
        self.assertEqual(q005["STAT_DATE"][0], "2026-01")
        self.assertEqual(q005["STAT_DATE_1"][0], "2025-12")

        url001 = build_report_url(_SAMPLE_USER_INFO, specs["c001"])
        q001 = parse_qs(urlparse(url001).query)
        self.assertEqual(q001["op"][0], "view")
        self.assertEqual(q001["STATIS_MONTH_1"][0], "2026-01")
        self.assertEqual(q001["TIME_1"][0], "2026-01-31")

    def test_warning_user_info_header_matches_har(self):
        header = build_warning_user_info_header(_SAMPLE_USER_INFO)
        self.assertIn("ID=60600677165", header)
        self.assertIn("NAME=%E4%B8%81%E7%BF%94", header)
        self.assertIn("ORG_ID=696", header)
        self.assertIn("CODE=04254869", header)
        self.assertIn("STAFF_ID=606004058379", header)
        self.assertIn("DISTRICT_ID=100000", header)
        self.assertIn("DISTRICT_TYPE_ID=60", header)
        self.assertIn("SERVICE_CODE=11", header)
        self.assertIn("ORG_CODE=00000696", header)
        self.assertTrue(header.endswith("busiCode=B"))


class TestSc21SniffPackAndRunner(unittest.TestCase):
    def test_sniff_formats_and_error_pages(self):
        self.assertEqual(sniff_table_bytes(b"PK\x03\x04abc")["kind"], "xlsx")
        self.assertEqual(
            sniff_table_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1abc")["kind"],
            "xls",
        )
        html_table = b"<html><body><table><tr><td>ok</td></tr></table></body></html>"
        sniff = sniff_table_bytes(html_table)
        self.assertEqual(sniff["kind"], "html-xls")
        final, note = resolve_target_path("/tmp/a.xlsx", sniff)
        self.assertEqual(final, "/tmp/a.xls")
        self.assertTrue(note)

        with self.assertRaises(ValueError):
            sniff_table_bytes(b'<html><input type="password"/></html>')
        with self.assertRaises(ValueError):
            sniff_table_bytes(b"<html>Oops!!! [LARGE DATA EXPORTER]</html>")
        with self.assertRaises(ValueError):
            sniff_table_bytes(b'{"code":"4000","message":"auth failed"}')
        self.assertTrue(
            _check_warning_json_error(b'{"code":"4000","message":"auth failed"}')
        )
        self.assertEqual(_check_warning_json_error(b"PK\x03\x04binary"), "")

    def test_stem_matching_archive_and_clear(self):
        with tempfile.TemporaryDirectory() as tmp:
            data_date = "2026-11-01"
            work_dir = os.path.join(tmp, "SC-21")
            folder = scene_day_dir(work_dir, data_date)
            os.makedirs(folder, exist_ok=True)

            specs = build_table_specs(data_date)
            # 少 1 张时拒绝打包
            for spec in specs[:-1]:
                _make_fake_xlsx(os.path.join(folder, spec.filename))
            self.assertFalse(tables_complete(folder, data_date))
            self.assertEqual(len(missing_tables(folder, data_date)), 1)
            handler = Sc21Handler(
                data_date=data_date,
                recipients=["a@example.com"],
                work_dir=work_dir,
            )
            with self.assertRaises(ValueError):
                handler._generate_report(folder, data_date)

            # 补齐最后一张（用 HTML 伪 .xls 验证按主干名匹配）
            last_stem = os.path.splitext(specs[-1].filename)[0]
            with open(os.path.join(folder, last_stem + ".xls"), "wb") as f:
                f.write(
                    b"<html><body><table><tr><td>row1</td><td>" + b"x" * 64 + b"</td></tr></table></body></html>"
                )
            self.assertTrue(tables_complete(folder, data_date))
            paths = resolved_table_paths(folder, data_date)
            self.assertEqual(len(paths), 22)

            zip_path = build_mail_archive(paths, folder, data_date)
            self.assertEqual(
                os.path.basename(zip_path), archive_file_name(data_date)
            )
            self.assertEqual(
                os.path.basename(zip_path), "市场营销部每月RPA取数-202611.zip"
            )
            self.assertEqual(handler._mail_title(data_date), "市场营销部每月RPA取数-202611")
            with zipfile.ZipFile(zip_path, "r") as zf:
                self.assertEqual(len(zf.namelist()), 22)

            clear_scene_outputs(folder, data_date)
            self.assertFalse(os.path.isfile(zip_path))
            self.assertEqual(len(missing_tables(folder, data_date)), 22)

    def test_runner_registration_and_plan_step(self):
        self.assertIsNone(runner.resolve_step_code("SC-21"))
        self.assertEqual(
            runner.resolve_step_code("SC-21-月报"), ("SC-21", "intranet")
        )
        with tempfile.TemporaryDirectory() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "数据日期": "2026-11-01",
                "目标邮箱": ["biz@example.com"],
            }
            plan = runner.plan_step("SC-21-月报", params)
            self.assertTrue(plan["continue"])
            self.assertTrue(plan["ok"])
            self.assertTrue(plan["need_browser"])
            self.assertEqual(plan["browser_url"], HOME_PAGE)
            self.assertEqual(len(plan["work_items"]), 1)
            self.assertEqual(plan["work_items"][0]["start_date"], "2026-11-01")
            self.assertEqual(plan["work_items"][0]["end_date"], "2026-11-30")

            # 非 1 号应返回 config_error
            bad_plan = runner.plan_step(
                "SC-21-月报", {"基础文件夹路径": tmp, "数据日期": "2026-11-15"}
            )
            self.assertFalse(bad_plan["continue"])
            self.assertFalse(bad_plan["ok"])
            self.assertEqual(bad_plan["code"], "config_error")

            cfg = config_for_entry("intranet", params)
            self.assertEqual(cfg.target_emails, ("biz@example.com",))
            self.assertEqual(cfg.work_dir, os.path.join(tmp, "SC-21-月报"))
            self.assertEqual(
                config_for_entry("weekly", params).work_dir,
                os.path.join(tmp, "SC-21-周报"),
            )
            self.assertEqual(
                config_for_entry("weekly_monthly", params).work_dir,
                os.path.join(tmp, "SC-21-周报-月度"),
            )


class TestSc21Weekly(unittest.TestCase):
    def test_last_week_sunday_all_weekdays(self):
        # 2026-12-21 is Monday, 2026-12-27 is Sunday -> previous Sunday is 2026-12-20
        for day_num in range(21, 28):
            self.assertEqual(
                last_week_sunday(dt.date(2026, 12, day_num)),
                dt.date(2026, 12, 20),
            )
        # Cross year: 2027-01-01 (Fri) -> 2026-12-27 (Sun)
        self.assertEqual(
            last_week_sunday(dt.date(2027, 1, 1)),
            dt.date(2026, 12, 27),
        )

    def test_same_day_last_year_leap_day(self):
        self.assertEqual(same_day_last_year("2028-02-29"), "2027-02-28")
        self.assertEqual(same_day_last_year("2026-12-20"), "2025-12-20")

    def test_weekly_specs_and_urls(self):
        self.assertEqual(
            weekly_income_range("2026-12-20"), ("2026-12-14", "2026-12-20")
        )
        specs = build_weekly_table_specs("2026-12-20")
        self.assertEqual(len(specs), 8)
        by_key = {s.key: s for s in specs}
        self.assertEqual(
            by_key["w_act_prov"].filename, "多活动报表-统计省份表格_20261220.xlsx"
        )
        self.assertEqual(
            by_key["w_act_nat"].filename, "多活动报表-统计全国明细表格_20261220.xlsx"
        )
        self.assertEqual(
            by_key["w_income_d"].filename, "客户收入分析_20261214-20261220.xlsx"
        )

        # viewlet must stay double-encoded (%252F) rather than triple-encoded
        url_act_nat = build_report_url(_SAMPLE_USER_INFO, by_key["w_act_nat"])
        self.assertIn(
            "viewlet=%252Fps%252Fjt%252F202212_dhd%252F003_SHIJIAN_YX_SD_2_V2.cpt&",
            url_act_nat,
        )
        q_act_nat = parse_qs(urlparse(url_act_nat).query)
        self.assertEqual(q_act_nat["LEVEL"][0], "1")
        self.assertEqual(q_act_nat["START_DATE"][0], "2026-01-01")
        self.assertEqual(q_act_nat["STATIS_DATE_1"][0], "2026-12-20")
        self.assertEqual(q_act_nat["QUANXIAN"][0], "||||||||696||04254869")

        url_team_dtl = build_report_url(_SAMPLE_USER_INFO, by_key["w_team_dtl"])
        self.assertIn(
            "viewlet=%252Fps%252Fjt%252F202212_dhd%252F"
            "38_ST_EMS_REP_MARKET_SEC_ABNORMAL_DTL_YYYYMMDD_1_V1.cpt&",
            url_team_dtl,
        )
        q_team_dtl = parse_qs(urlparse(url_team_dtl).query)
        self.assertEqual(q_team_dtl["TOP_1"][0], "100000")
        self.assertEqual(q_team_dtl["SHOW_1"][0], "0")
        self.assertEqual(q_team_dtl["MARKETER_TYPE_1"][0], "客户经理','行业经理")

        p_stock = build_report_params(_SAMPLE_USER_INFO, by_key["w_stock"])
        self.assertNotIn("LIST_PERIOD_1", p_stock)
        self.assertEqual(p_stock["STATIS_MONTH_1"], "2026-12-20")

        p_compete = build_report_params(_SAMPLE_USER_INFO, by_key["w_compete"])
        self.assertNotIn("BATCH_NO_1", p_compete)
        self.assertEqual(p_compete["STATIS_MONTH_1"], "2026-12-20")

        p_inc = build_report_params(_SAMPLE_USER_INFO, by_key["w_income_d"])
        self.assertEqual(p_inc["STATIS_DATE_START_1"], "2026-12-14")
        self.assertEqual(p_inc["STATIS_DATE_END_1"], "2026-12-20")
        self.assertEqual(p_inc["CONT_DATE_START_1"], "2025-12-14")
        self.assertEqual(p_inc["CONT_DATE_END_1"], "2025-12-20")
        self.assertEqual(p_inc["LEVEL_START_1"], "2026-11")

        # Cross-year week: 2027-01-03 (Sun) -> 2026-12-28 ~ 2027-01-03
        cross = {s.key: s for s in build_weekly_table_specs("2027-01-03")}
        self.assertEqual(
            cross["w_income_d"].filename, "客户收入分析_20261228-20270103.xlsx"
        )
        p_cross = build_report_params(_SAMPLE_USER_INFO, cross["w_income_d"])
        self.assertEqual(p_cross["STATIS_DATE_START_1"], "2026-12-28")
        self.assertEqual(p_cross["STATIS_DATE_END_1"], "2027-01-03")
        self.assertEqual(p_cross["CONT_DATE_START_1"], "2025-12-28")
        self.assertEqual(p_cross["CONT_DATE_END_1"], "2026-01-03")
        self.assertEqual(p_cross["LEVEL_START_1"], "2026-12")

    def test_weekly_archive_plan_and_runner(self):
        self.assertEqual(
            runner.resolve_step_code("SC-21-周报"), ("SC-21", "weekly")
        )
        with tempfile.TemporaryDirectory() as tmp:
            data_date = "2026-12-20"
            work_dir = os.path.join(tmp, "SC-21-周报")
            folder = weekly_day_dir(work_dir, data_date)
            self.assertEqual(folder, os.path.join(tmp, "SC-21-周报", data_date))
            os.makedirs(folder, exist_ok=True)

            cfg = IntranetConfig(work_dir=work_dir, root_dir=tmp)
            self.assertEqual(
                plan_weekly_data_dates(cfg, today=dt.date(2026, 12, 22)),
                ["2026-12-20"],
            )

            specs = build_weekly_table_specs(data_date)
            for spec in specs[:-1]:
                _make_fake_xlsx(os.path.join(folder, spec.filename))
            self.assertFalse(weekly_tables_complete(folder, data_date))
            self.assertEqual(len(weekly_missing_tables(folder, data_date)), 1)
            handler = Sc21WeeklyHandler(
                data_date=data_date,
                recipients=["a@example.com"],
                work_dir=work_dir,
            )
            with self.assertRaises(ValueError):
                handler._generate_report(folder, data_date)

            _make_fake_xlsx(os.path.join(folder, specs[-1].filename))
            self.assertTrue(weekly_tables_complete(folder, data_date))
            paths = weekly_resolved_table_paths(folder, data_date)
            zip_path = build_weekly_mail_archive(paths, folder, data_date)
            self.assertEqual(
                os.path.basename(zip_path), weekly_archive_file_name(data_date)
            )
            self.assertEqual(
                os.path.basename(zip_path), "市场营销部每周RPA取数-20261220.zip"
            )
            self.assertEqual(
                handler._mail_title(data_date), "市场营销部每周RPA取数-20261220"
            )
            self.assertIn("2026-12-14～2026-12-20", handler._mail_body(data_date))

            plan = runner.plan_step(
                "SC-21-周报",
                {"基础文件夹路径": tmp, "数据日期": data_date},
            )
            self.assertTrue(plan["continue"])
            self.assertTrue(plan["need_browser"])
            self.assertEqual(plan["browser_url"], HOME_PAGE)
            self.assertEqual(plan["work_items"][0]["start_date"], "2026-12-14")
            self.assertEqual(plan["work_items"][0]["end_date"], "2026-12-20")
            self.assertEqual(plan["work_items"][0]["data_date"], data_date)

            clear_weekly_outputs(folder, data_date)
            self.assertEqual(len(weekly_missing_tables(folder, data_date)), 8)

    def test_weekly_monthly_specs_urls_archive_and_runner(self):
        self.assertEqual(
            runner.resolve_step_code("SC-21-周报-月度"),
            ("SC-21", "weekly_monthly"),
        )
        specs = build_weekly_monthly_table_specs("2026-11-01")
        self.assertEqual(len(specs), 8)
        by_key = {s.key: s for s in specs}
        self.assertEqual(
            by_key["w_act_prov"].filename, "多活动报表-统计省份表格_20261130.xlsx"
        )
        self.assertEqual(
            by_key["w_target"].filename, "寄递营销目标完成进度监控表_20261130.xlsx"
        )
        self.assertEqual(
            by_key["w_income_d"].filename, "客户收入分析_20261101-20261130.xlsx"
        )
        p_act = build_report_params(_SAMPLE_USER_INFO, by_key["w_act_prov"])
        self.assertEqual(p_act["START_DATE"], "2026-01-01")
        self.assertEqual(p_act["STATIS_DATE_1"], "2026-11-30")
        p_inc = build_report_params(_SAMPLE_USER_INFO, by_key["w_income_d"])
        self.assertEqual(p_inc["STATIS_DATE_START_1"], "2026-11-01")
        self.assertEqual(p_inc["STATIS_DATE_END_1"], "2026-11-30")
        self.assertEqual(p_inc["CONT_DATE_START_1"], "2025-11-01")
        self.assertEqual(p_inc["CONT_DATE_END_1"], "2025-11-30")
        self.assertEqual(p_inc["LEVEL_START_1"], "2026-10")

        # Leap-year February: 2028-02-01 ~ 2028-02-29 vs 2027-02-01 ~ 2027-02-28
        leap = {s.key: s for s in build_weekly_monthly_table_specs("2028-02-01")}
        p_leap = build_report_params(_SAMPLE_USER_INFO, leap["w_income_d"])
        self.assertEqual(p_leap["STATIS_DATE_END_1"], "2028-02-29")
        self.assertEqual(p_leap["CONT_DATE_END_1"], "2027-02-28")

        with tempfile.TemporaryDirectory() as tmp:
            data_date = "2026-11-01"
            work_dir = os.path.join(tmp, "SC-21-周报-月度")
            folder = weekly_monthly_day_dir(work_dir, data_date)
            self.assertEqual(
                folder, os.path.join(tmp, "SC-21-周报-月度", data_date)
            )
            os.makedirs(folder, exist_ok=True)

            cfg = IntranetConfig(work_dir=work_dir, root_dir=tmp)
            self.assertEqual(
                plan_weekly_monthly_data_dates(cfg, today=dt.date(2026, 12, 3)),
                ["2026-11-01"],
            )

            for spec in specs[:-1]:
                _make_fake_xlsx(os.path.join(folder, spec.filename))
            self.assertFalse(weekly_monthly_tables_complete(folder, data_date))
            self.assertEqual(
                len(weekly_monthly_missing_tables(folder, data_date)), 1
            )
            handler = Sc21WeeklyMonthlyHandler(
                data_date=data_date,
                recipients=["a@example.com"],
                work_dir=work_dir,
            )
            with self.assertRaises(ValueError):
                handler._generate_report(folder, data_date)

            _make_fake_xlsx(os.path.join(folder, specs[-1].filename))
            self.assertTrue(weekly_monthly_tables_complete(folder, data_date))
            paths = weekly_monthly_resolved_table_paths(folder, data_date)
            zip_path = build_weekly_monthly_mail_archive(paths, folder, data_date)
            self.assertEqual(
                os.path.basename(zip_path),
                weekly_monthly_archive_file_name(data_date),
            )
            self.assertEqual(
                os.path.basename(zip_path),
                "市场营销部每周RPA取数-月度-202611.zip",
            )
            self.assertEqual(
                handler._mail_title(data_date),
                "市场营销部每周RPA取数-月度-202611",
            )
            body = handler._mail_body(data_date)
            self.assertIn("2026年11月", body)
            self.assertIn("2026-11-30", body)
            self.assertIn("2026-11-01～2026-11-30", body)

            # Isolation & alignment of task_id, scene_dir and status_path across all 3 handlers
            from sudi_rpa.platforms.xinyidai.status import _status_path

            h_month = Sc21Handler(
                data_date=data_date, work_dir=os.path.join(tmp, "SC-21-月报")
            )
            h_week = Sc21WeeklyHandler(
                data_date="2026-11-01", work_dir=os.path.join(tmp, "SC-21-周报")
            )
            self.assertEqual(
                [h_month.task_id, h_week.task_id, handler.task_id],
                ["SC-21-月报", "SC-21-周报", "SC-21-周报-月度"],
            )
            for h, d in (
                (h_month, data_date),
                (h_week, "2026-11-01"),
                (handler, data_date),
            ):
                self.assertEqual(
                    os.path.dirname(_status_path(tmp, h.task_id, d)),
                    h.scene_dir(d),
                )

            plan = runner.plan_step(
                "SC-21-周报-月度",
                {"基础文件夹路径": tmp, "数据日期": data_date},
            )
            self.assertTrue(plan["continue"])
            self.assertTrue(plan["need_browser"])
            self.assertEqual(plan["work_items"][0]["start_date"], "2026-11-01")
            self.assertEqual(plan["work_items"][0]["end_date"], "2026-11-30")

            # 非 1 号应返回 config_error
            bad_plan = runner.plan_step(
                "SC-21-周报-月度",
                {"基础文件夹路径": tmp, "数据日期": "2026-11-15"},
            )
            self.assertFalse(bad_plan["continue"])
            self.assertEqual(bad_plan["code"], "config_error")

            clear_weekly_monthly_outputs(folder, data_date)
            self.assertEqual(
                len(weekly_monthly_missing_tables(folder, data_date)), 8
            )

    def test_batch_export_dispatches_all_three_entries(self):
        from sudi_rpa.scenarios.sc_21 import _export as exp

        def _fake_export(spec, _info, folder):
            path = os.path.join(folder, spec.filename)
            _make_fake_xlsx(path)
            return path

        with mock.patch.object(
            exp, "_export_one_finereport", side_effect=_fake_export
        ) as m_fr, mock.patch.object(
            exp, "_export_warning", side_effect=_fake_export
        ) as m_warn:
            with tempfile.TemporaryDirectory() as tmp:
                monthly_paths = exp.export_tables(
                    "2026-01-01",
                    os.path.join(tmp, "m"),
                    user_info=_SAMPLE_USER_INFO,
                )
                self.assertEqual(len(monthly_paths), 13)
                self.assertEqual(m_warn.call_count, 1)
                self.assertEqual(m_fr.call_count, 12)

                weekly_paths = exp.export_weekly_tables(
                    "2026-12-20",
                    os.path.join(tmp, "w"),
                    user_info=_SAMPLE_USER_INFO,
                )
                self.assertEqual(len(weekly_paths), 8)

                wm_paths = exp.export_weekly_monthly_tables(
                    "2026-11-01",
                    os.path.join(tmp, "wm"),
                    user_info=_SAMPLE_USER_INFO,
                )
                self.assertEqual(len(wm_paths), 8)


if __name__ == "__main__":
    unittest.main()
