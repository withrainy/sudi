# -*- coding: utf-8 -*-
"""GN-96（GN96-1 CRM 客户明细表下载）单测：不碰浏览器。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from unittest import mock
from urllib.parse import parse_qs, urlparse

from openpyxl import Workbook

from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.scenarios.gn_96._config import config_for_entry
from sudi_rpa.scenarios.gn_96._const import (
    AGREE_FILE_TEMPLATE,
    AGREE_SPECS,
    CATEGORY_SPECS,
    DEMAND,
    PAGE_LOAD_TIMEOUT_SEC,
    REPORT_TITLE_AGREE,
    REPORT_TITLE_TREND,
    STEP_CODES,
    TABLE_COUNT,
    TABLE_SPECS,
    TREND_SPECS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_96._disk import (
    agree_dir,
    clear_scene_outputs,
    is_ready,
    is_valid_table_xlsx,
    missing_tables,
    output_root_for_base,
    plan_data_dates,
    report_month_bounds,
    report_month_compact,
    report_month_param,
    report_month_start_for_run,
    report_period_label,
    require_report_month_start,
    state_dir,
    table_file_name,
    table_path,
    table_paths,
    tables_complete,
    trend_dir,
    validate_table_xlsx,
)
from sudi_rpa.scenarios.gn_96._export import (
    _download_one_table,
    agree_detail_query_params,
    agree_main_query_params,
    build_agree_detail_url,
    build_agree_main_url,
    build_table_url,
    build_trend_url,
    expected_report_state,
    export_tables,
    query_params_for_spec,
    trend_query_params,
)
from sudi_rpa.scenarios.gn_96._handler import Gn96Handler
from sudi_rpa.scenarios.gn_96._intranet import (
    plan_need_browser,
    plan_work_items,
)

_INFO = {
    "username": "王田",
    "staffCode": "00062616",
    "orgLevel": 2,
    "serviceCode": "11",
    "crmStaffCode": "5012355196",
    "orgId": 137,
}
_DATA_DATE = "2026-11-01"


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


def _write_fake_xlsx(path: str, family: str, spec_key: str = "") -> None:
    """生成能通过 GN-96 内容校验的最小 xlsx（标题 + 关键表头）。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    if family == "agree":
        rows = [
            [REPORT_TITLE_AGREE, "指标说明"],
            [
                "序号",
                "省份编码",
                "省份区划",
                "地市编码",
                "地市区划",
                "区县编码",
                "区县区划",
                "网点机构编码",
                "网点机构",
                "业务关系码",
                "协议客户名称",
                "统计期",
                "对比期",
                "业务量(件)",
                "收入（元）",
                "重量",
            ],
            [1, "110000", "北京市", "110101", "东城区", "110101", "东城区",
             "10000104", "东城区某部", "A1", "某客户", "2026-11", "2025-11",
             7, 384.91, 116.46],
            [2, "110000", "北京市", "110101", "东城区", "110101", "东城区",
             "10000104", "东城区某部", "A2", "另一客户", "2026-11", "2025-11",
             1, 16.98, 6.0],
        ]
    else:
        rows = [
            [REPORT_TITLE_TREND, "统计日期： 2026-11~2026-11"],
            [
                "序号",
                "省份编码",
                "省份名称",
                "活跃法定客户数(户)",
                "业务收入（万元）",
                "业务量（万件）",
                "重量(kg)",
            ],
            [1, "110000", "北京市", 570, 1323.2114, 666.4601, 6032.15],
            [2, "120000", "天津市", 377, 1051.1952, 541.1748, 3918.13],
        ]
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()


def _write_all_tables(work_dir: str, data_date: str) -> list[str]:
    paths = table_paths(work_dir, data_date)
    for spec, path in zip(TABLE_SPECS, paths):
        _write_fake_xlsx(path, spec.family, spec.key)
    return paths


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(DEMAND, "GN-96")
        self.assertEqual(STEP_CODES["GN-96"], "intranet")
        self.assertEqual(STEP_CODES["GN-96-1"], "intranet")
        self.assertEqual(STEP_CODES["GN-96-2"], "margin")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertEqual(resolve_entry_nums(2), "margin")
        self.assertEqual(PAGE_LOAD_TIMEOUT_SEC, 300)

    def test_default_report_month_is_previous_month(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 4)).isoformat(),
            "2026-11-01",
        )
        self.assertEqual(
            report_month_start_for_run(dt.date(2027, 1, 1)).isoformat(),
            "2026-12-01",
        )
        self.assertEqual(
            report_month_bounds("2026-11-01"),
            ("2026-11-01", "2026-11-30"),
        )
        self.assertEqual(
            report_month_bounds("2026-12-01"),
            ("2026-12-01", "2026-12-31"),
        )

    def test_month_params_and_year_offsets(self):
        self.assertEqual(report_month_param("2026-11-01"), "2026-11")
        self.assertEqual(report_month_param("2026-11-01", -1), "2025-11")
        self.assertEqual(report_month_param("2026-01-01", -1), "2025-01")
        self.assertEqual(report_month_compact("2026-11-01"), "202611")
        self.assertEqual(report_month_compact("2026-11-01", -1), "202511")
        self.assertEqual(report_period_label("2026-11-01"), "2026年11月")

    def test_manual_date_must_be_month_start(self):
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-15")
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11")
        self.assertEqual(require_report_month_start("2026-11-01"), "2026-11-01")

    def test_output_path_matches_requirement(self):
        self.assertEqual(
            output_root_for_base(r"D:\RPA"),
            os.path.join(r"D:\RPA", "RPA", "CRM客户明细表"),
        )
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(
                config.work_dir,
                os.path.join(root, "RPA", "CRM客户明细表"),
            )
            self.assertEqual(
                agree_dir(config.work_dir),
                os.path.join(
                    root,
                    "RPA",
                    "CRM客户明细表",
                    "寄递业务协议客户交寄情况表",
                ),
            )
            self.assertEqual(
                trend_dir(config.work_dir),
                os.path.join(
                    root,
                    "RPA",
                    "CRM客户明细表",
                    "客户收入趋势分析表下载",
                ),
            )
            self.assertEqual(
                os.path.dirname(
                    table_path(
                        config.work_dir, AGREE_SPECS[0], "2026-11-01"
                    )
                ),
                os.path.join(agree_dir(config.work_dir), "2026-11"),
            )
            self.assertEqual(
                os.path.dirname(
                    table_path(
                        config.work_dir, AGREE_SPECS[6], "2026-11-01"
                    )
                ),
                os.path.join(agree_dir(config.work_dir), "2026-11"),
            )
            self.assertEqual(
                os.path.dirname(
                    table_path(
                        config.work_dir, TREND_SPECS[0], "2026-12-01"
                    )
                ),
                os.path.join(trend_dir(config.work_dir), "2026-12"),
            )

    def test_plan_ready_skips_and_manual_forces(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 4)),
                [_DATA_DATE],
            )
            ready_dir = state_dir(config.work_dir, _DATA_DATE)
            os.makedirs(ready_dir, exist_ok=True)
            with open(
                os.path.join(ready_dir, "ready.flag"),
                "w",
                encoding="utf-8",
            ) as handle:
                handle.write("ready")
            self.assertTrue(is_ready(config.work_dir, _DATA_DATE))
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 4)), []
            )
            params = {"基础文件夹路径": root, "数据日期": "2026-10-01"}
            manual = config_for_entry("intranet", params)
            self.assertEqual(
                plan_data_dates(manual, today=dt.date(2026, 12, 4)),
                ["2026-10-01"],
            )
            items = plan_work_items("intranet", params)
            self.assertEqual(items[0]["start_date"], "2026-10-01")
            self.assertEqual(items[0]["end_date"], "2026-10-31")
            self.assertTrue(plan_need_browser("intranet", params))

    def test_plan_need_browser_false_when_only_mail_left(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            latest = report_month_start_for_run(dt.date.today()).strftime(
                "%Y-%m-%d"
            )
            _write_all_tables(config.work_dir, latest)
            # 没有 ready.flag 但 24 张原始表都已完整：只需要补发提醒邮件。
            self.assertEqual(
                plan_data_dates(config, today=dt.date.today()), [latest]
            )
            self.assertFalse(
                plan_need_browser(
                    "intranet", {"基础文件夹路径": root}
                )
            )


class TestTableSpecsAndNames(unittest.TestCase):
    def test_spec_counts_and_labels(self):
        self.assertEqual([c.label for c in CATEGORY_SPECS], [
            "快包", "特快", "特快专递汇总", "标准快递", "电商标快", "即日专递"
        ])
        self.assertEqual(len(AGREE_SPECS), 12)
        self.assertEqual(len(TREND_SPECS), 12)
        self.assertEqual(TABLE_COUNT, 24)
        self.assertEqual(len(TABLE_SPECS), 24)
        self.assertEqual([s.index for s in AGREE_SPECS], list(range(1, 13)))
        self.assertEqual([s.index for s in TREND_SPECS], list(range(1, 13)))

    def test_category_filter_fields(self):
        self.assertEqual(AGREE_SPECS[0].category.spec_type_id, "02")
        self.assertEqual(AGREE_SPECS[0].category.product_4th, "")
        self.assertEqual(AGREE_SPECS[1].category.spec_type_id, "01")
        self.assertEqual(AGREE_SPECS[1].category.product_4th, "")
        expected = {
            2: "CP070101-P",
            3: "CP070103",
            4: "CP070104",
            5: "CP070105",
        }
        for offset, product in expected.items():
            spec = AGREE_SPECS[offset]
            self.assertEqual(spec.category.spec_type_id, "01")
            self.assertEqual(spec.category.product_4th, product)
        for spec in AGREE_SPECS[:6]:
            self.assertEqual(spec.year_offset, 0)
        for spec in AGREE_SPECS[6:]:
            self.assertEqual(spec.year_offset, -1)

    def test_file_names_follow_requirement(self):
        names = [
            table_file_name(AGREE_SPECS[0], _DATA_DATE),
            table_file_name(AGREE_SPECS[1], _DATA_DATE),
            table_file_name(AGREE_SPECS[2], _DATA_DATE),
            table_file_name(AGREE_SPECS[3], _DATA_DATE),
            table_file_name(AGREE_SPECS[4], _DATA_DATE),
            table_file_name(AGREE_SPECS[5], _DATA_DATE),
            table_file_name(AGREE_SPECS[6], _DATA_DATE),
        ]
        self.assertEqual(
            names,
            [
                "寄递业务协议客户交寄情况表_快包_202611.xlsx",
                "寄递业务协议客户交寄情况表_特快_202611.xlsx",
                "寄递业务协议客户交寄情况表_特快专递汇总_202611.xlsx",
                "寄递业务协议客户交寄情况表_标准快递_202611.xlsx",
                "寄递业务协议客户交寄情况表_电商标快_202611.xlsx",
                "寄递业务协议客户交寄情况表_即日专递_202611.xlsx",
                "寄递业务协议客户交寄情况表_快包_202511.xlsx",
            ],
        )
        self.assertEqual(
            AGREE_FILE_TEMPLATE.format(label="快包", yyyymm="202611"),
            names[0],
        )
        self.assertEqual(
            table_file_name(TREND_SPECS[0], _DATA_DATE),
            "客户收入趋势分析表_快包_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(TREND_SPECS[8], _DATA_DATE),
            "客户收入趋势分析表_特快专递汇总_202511.xlsx",
        )
        all_names = [table_file_name(s, _DATA_DATE) for s in TABLE_SPECS]
        self.assertEqual(len(set(all_names)), 24)


class TestQueryParamsAndUrls(unittest.TestCase):
    def test_user_info_mapping_from_session_storage(self):
        params = trend_query_params(_INFO, _DATA_DATE, TREND_SPECS[0])
        self.assertEqual(params["STAFFNAME"], "王田")
        self.assertEqual(params["OPERATORCODE"], "00062616")
        self.assertEqual(params["ORGLEVEL"], "2")
        self.assertEqual(params["SERVICECODE"], "11")
        self.assertEqual(params["CRMSTAFFCODE"], "5012355196")
        self.assertEqual(params["ORGID"], "137")
        self.assertEqual(params["EXPORTFLAG"], "0")
        self.assertEqual(params["staffName"], "王田")
        self.assertEqual(params["operatorCode"], "00062616")
        self.assertEqual(params["orgLevel"], "2")
        self.assertEqual(params["serviceCode"], "11")
        self.assertEqual(params["crmStaffCode"], "5012355196")
        self.assertEqual(params["orgId"], "137")
        self.assertEqual(params["exportFlag"], "0")

    def test_trend_query_params(self):
        params = trend_query_params(_INFO, _DATA_DATE, TREND_SPECS[0])
        self.assertEqual(params["PROV_ID_1"], "00000100','00003500")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "02")
        self.assertEqual(params["CUST_LEVEL_1"], "1")
        self.assertEqual(params["STOCK_INCREASE_1"], "2")
        self.assertEqual(params["TOTAL_LEVEL_1"], "1")
        self.assertEqual(params["STATISTICAL_UNIT_1"], "1")
        self.assertEqual(params["STATISTICAL_UNIT_2"], "0")
        self.assertEqual(params["TOP_1"], "1000000")
        self.assertEqual(params["STATIS_START_DATE_1"], "2026-11")
        self.assertEqual(params["STATIS_END_DATE_1"], "2026-11")
        self.assertEqual(params["STATIS_START_DATE_2"], "2023-01")
        self.assertEqual(params["STATIS_END_DATE_2"], "2026-11")
        self.assertEqual(params["MONTHS"], "1")
        for level in ("1ST", "2ND", "3RD", "4TH", "5TH", "6TH", "7TH", "8TH"):
            self.assertEqual(params["FBIS_PRD_%s_CATE_ID_1" % level], "")

        third = trend_query_params(_INFO, _DATA_DATE, TREND_SPECS[2])
        self.assertEqual(third["SPEC_TYPE_ID_1"], "01")
        self.assertEqual(third["FBIS_PRD_1ST_CATE_ID_1"], "CP")
        self.assertEqual(third["FBIS_PRD_2ND_CATE_ID_1"], "CP07-P")
        self.assertEqual(third["FBIS_PRD_3RD_CATE_ID_1"], "CP0701-P")
        self.assertEqual(third["FBIS_PRD_4TH_CATE_ID_1"], "CP070101-P")
        self.assertEqual(third["FBIS_PRD_5TH_CATE_ID_1"], "")
        second = trend_query_params(_INFO, _DATA_DATE, TREND_SPECS[1])
        self.assertEqual(second["SPEC_TYPE_ID_1"], "01")
        self.assertEqual(second["FBIS_PRD_4TH_CATE_ID_1"], "")

    def test_trend_yoy_uses_last_year_months(self):
        params = trend_query_params(_INFO, _DATA_DATE, TREND_SPECS[6])
        self.assertEqual(params["STATIS_START_DATE_1"], "2025-11")
        self.assertEqual(params["STATIS_END_DATE_1"], "2025-11")
        self.assertEqual(params["STATIS_END_DATE_2"], "2025-11")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "02")

    def test_agree_detail_query_params(self):
        params = agree_detail_query_params(_INFO, _DATA_DATE, AGREE_SPECS[0])
        self.assertEqual(params["TOTAL_TYPE_1"], "0")
        self.assertEqual(params["TOTAL_LEVEL_1"], "4")
        self.assertEqual(params["STATISTICAL_UNIT_1"], "0")
        self.assertEqual(params["TOP_1"], "1000000")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "02")
        self.assertEqual(params["STATIS_START_MON_1"], "2026-11")
        self.assertEqual(params["STATIS_END_MON_1"], "2026-11")
        self.assertEqual(params["STATIS_CON_START_MON_1"], "2025-11")
        self.assertEqual(params["STATIS_CON_END_MON_1"], "2025-11")
        self.assertEqual(params["MAX_DATA_DATE"], "2026-11")
        self.assertEqual(params["PROV_ID_1"], "00000100','00003500")
        self.assertEqual(params["STAFFNAME"], "王田")
        self.assertEqual(params["staffName"], "王田")
        for level in ("1ST", "2ND", "3RD", "4TH", "5TH", "6TH"):
            self.assertEqual(params["FBIS_PRD_%s_CATE_ID_1" % level], "")

        third = agree_detail_query_params(
            _INFO, _DATA_DATE, AGREE_SPECS[2]
        )
        self.assertEqual(third["SPEC_TYPE_ID_1"], "01")
        self.assertEqual(third["FBIS_PRD_4TH_CATE_ID_1"], "CP070101-P")
        fourth = agree_detail_query_params(
            _INFO, _DATA_DATE, AGREE_SPECS[3]
        )
        self.assertEqual(fourth["FBIS_PRD_4TH_CATE_ID_1"], "CP070103")

    def test_agree_detail_yoy_dates(self):
        params = agree_detail_query_params(
            _INFO, _DATA_DATE, AGREE_SPECS[6]
        )
        self.assertEqual(params["STATIS_START_MON_1"], "2025-11")
        self.assertEqual(params["STATIS_CON_START_MON_1"], "2024-11")
        self.assertEqual(params["STATIS_CON_END_MON_1"], "2024-11")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "02")

    def test_agree_main_query_params(self):
        params = agree_main_query_params(_INFO, _DATA_DATE)
        self.assertEqual(params["TOTAL_LEVEL_1"], "1")
        self.assertEqual(params["TOTAL_TYPE_1"], "0")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "02")
        self.assertEqual(params["STATIS_START_MON_1"], "2026-11")
        self.assertEqual(params["STATIS_CON_START_MON_1"], "2025-11")
        self.assertEqual(params["STAFFNAME"], "王田")
        self.assertEqual(params["STATISTICAL_UNIT_1"], "0")

    def test_query_params_for_spec_dispatch(self):
        a = query_params_for_spec(_INFO, _DATA_DATE, AGREE_SPECS[0])
        t = query_params_for_spec(_INFO, _DATA_DATE, TREND_SPECS[0])
        self.assertEqual(a["TOTAL_LEVEL_1"], "4")
        self.assertEqual(t["TOTAL_LEVEL_1"], "1")
        self.assertIn("STATIS_START_MON_1", a)
        self.assertIn("STATIS_START_DATE_1", t)

    def test_missing_user_info_field_rejected(self):
        info = {"username": "u", "staffCode": "1", "orgLevel": 2}
        with self.assertRaises(ValueError):
            trend_query_params(info, _DATA_DATE, TREND_SPECS[0])
        with self.assertRaises(ValueError):
            agree_detail_query_params(info, _DATA_DATE, AGREE_SPECS[0])

    def test_urls(self):
        detail_url = build_agree_detail_url(
            _INFO, _DATA_DATE, AGREE_SPECS[0]
        )
        self.assertIn(
            "/WebReport_SD/decision/view/report?viewlet="
            "%252Fps%252Fjd%252F202309_yx%252F"
            "15_ST_CNPS_AGREE_CUST_CONSIGN_INFO_YYYYMM_2.cpt&",
            detail_url,
        )
        q = parse_qs(urlparse(detail_url).query)
        self.assertEqual(q["STAFFNAME"], ["王田"])
        self.assertEqual(q["SPEC_TYPE_ID_1"], ["02"])
        self.assertEqual(q["STATIS_START_MON_1"], ["2026-11"])

        trend_url = build_trend_url(_INFO, _DATA_DATE, TREND_SPECS[0])
        self.assertIn(
            "reportlet=ps/jd/202309_yx/"
            "10_ST_CNPS_CUST_INCOME_TREND_DTL_ANALY_YYYYMM_1.cpt",
            trend_url,
        )
        tq = parse_qs(urlparse(trend_url).query)
        self.assertEqual(tq["CRMSTAFFCODE"], ["5012355196"])
        self.assertEqual(tq["STATIS_START_DATE_1"], ["2026-11"])

        main_url = build_agree_main_url(_INFO, _DATA_DATE)
        self.assertIn(
            "reportlet=ps/jd/202309_yx/"
            "15_ST_CNPS_AGREE_CUST_CONSIGN_INFO_YYYYMM_1.cpt",
            main_url,
        )
        self.assertEqual(
            build_table_url(_INFO, _DATA_DATE, AGREE_SPECS[0]), detail_url
        )
        self.assertEqual(
            build_table_url(_INFO, _DATA_DATE, TREND_SPECS[0]), trend_url
        )

    def test_expected_report_state(self):
        agree = expected_report_state(AGREE_SPECS[2], _DATA_DATE)
        self.assertIn(REPORT_TITLE_AGREE, agree["texts"])
        self.assertEqual(agree["widgets"]["TOTAL_LEVEL_1"], "网点")
        self.assertEqual(agree["widgets"]["SPEC_TYPE_ID_1"], "特快")
        self.assertEqual(
            agree["widgets"]["FBIS_PRD_4TH_CATE_ID_1"], "特快专递汇总"
        )
        self.assertEqual(agree["widgets"]["STATIS_START_MON_1"], "2026-11")
        trend = expected_report_state(TREND_SPECS[6], _DATA_DATE)
        self.assertIn(REPORT_TITLE_TREND, trend["texts"])
        self.assertIn("统计日期：2025-11~2025-11", trend["texts"])
        self.assertEqual(trend["widgets"]["STATIS_START_DATE_1"], "2025-11")
        self.assertEqual(trend["widgets"]["SPEC_TYPE_ID_1"], "快包")

        # SPEC_TYPE_ID_1 只显示专业（快包/特快），不能拿产品名（四级）去比对。
        for spec in TABLE_SPECS:
            state = expected_report_state(spec, _DATA_DATE)
            expected_spec = (
                "快包"
                if spec.category.spec_type_id == "02"
                else "特快"
            )
            self.assertEqual(
                state["widgets"]["SPEC_TYPE_ID_1"], expected_spec, spec.key
            )
            if spec.category.product_label:
                self.assertEqual(
                    state["widgets"]["FBIS_PRD_4TH_CATE_ID_1"],
                    spec.category.product_label,
                    spec.key,
                )
            else:
                self.assertNotIn("FBIS_PRD_4TH_CATE_ID_1", state["widgets"])


class TestValidationAndFiles(unittest.TestCase):
    def test_fake_xlsx_validation(self):
        with _temp_dir() as folder:
            agree_path = table_path(folder, AGREE_SPECS[0], _DATA_DATE)
            _write_fake_xlsx(agree_path, "agree")
            self.assertTrue(
                is_valid_table_xlsx(agree_path, AGREE_SPECS[0], _DATA_DATE)
            )
            # 同一文件按趋势表校验应因标题/表头不符而失败
            self.assertFalse(
                is_valid_table_xlsx(agree_path, TREND_SPECS[0], _DATA_DATE)
            )
            reasons = validate_table_xlsx(
                agree_path, TREND_SPECS[0], _DATA_DATE
            )
            self.assertTrue(reasons)

            trend_path = table_path(folder, TREND_SPECS[0], _DATA_DATE)
            _write_fake_xlsx(trend_path, "trend")
            self.assertTrue(
                is_valid_table_xlsx(trend_path, TREND_SPECS[0], _DATA_DATE)
            )

            with open(trend_path, "wb") as handle:
                handle.write(b"not a zip")
            self.assertFalse(
                is_valid_table_xlsx(trend_path, TREND_SPECS[0], _DATA_DATE)
            )
            self.assertFalse(
                is_valid_table_xlsx(
                    os.path.join(folder, "missing.xlsx"),
                    TREND_SPECS[0],
                    _DATA_DATE,
                )
            )

    def test_all_tables_complete_and_missing(self):
        with _temp_dir() as root:
            paths = _write_all_tables(root, _DATA_DATE)
            self.assertTrue(tables_complete(root, _DATA_DATE))
            self.assertEqual(missing_tables(root, _DATA_DATE), [])
            os.remove(paths[0])
            self.assertFalse(tables_complete(root, _DATA_DATE))
            missing = missing_tables(root, _DATA_DATE)
            self.assertEqual([item.key for item in missing], [AGREE_SPECS[0].key])
            _write_fake_xlsx(paths[0], "agree")
            self.assertTrue(tables_complete(root, _DATA_DATE))

    def test_export_skips_completed_and_retries_three_times(self):
        with _temp_dir() as root:
            _write_all_tables(root, _DATA_DATE)
            paths = export_tables(_DATA_DATE, root)
            self.assertEqual(len(paths), 24)
            with mock.patch(
                "sudi_rpa.scenarios.gn_96._export._open_url",
                side_effect=RuntimeError("boom"),
            ) as opener, mock.patch(
                "sudi_rpa.scenarios.gn_96._export.time.sleep"
            ):
                with self.assertRaises(RuntimeError):
                    _download_one_table(
                        AGREE_SPECS[0], _INFO, _DATA_DATE, root
                    )
            self.assertEqual(opener.call_count, 3)
            self.assertFalse(
                os.path.exists(
                    table_path(root, AGREE_SPECS[0], _DATA_DATE)
                )
            )

    def test_clear_scene_outputs_for_manual_rerun(self):
        with _temp_dir() as root:
            paths = _write_all_tables(root, _DATA_DATE)
            other = "2026-12-01"
            other_paths = _write_all_tables(root, other)
            flags = {}
            for data_date in (_DATA_DATE, other):
                state = state_dir(root, data_date)
                os.makedirs(state, exist_ok=True)
                for name in ("ready.flag", "processed.flag", "downloaded.flag"):
                    path = os.path.join(state, name)
                    with open(path, "w", encoding="utf-8") as handle:
                        handle.write("x")
                    flags[(data_date, name)] = path
                os.makedirs(os.path.join(state, ".mail_sent"), exist_ok=True)
            clear_scene_outputs(root, _DATA_DATE)
            for path in paths:
                self.assertFalse(os.path.exists(path))
            for name in ("ready.flag", "processed.flag", "downloaded.flag"):
                self.assertFalse(
                    os.path.exists(flags[(_DATA_DATE, name)])
                )
                self.assertTrue(os.path.exists(flags[(other, name)]))
            self.assertFalse(
                os.path.isdir(
                    os.path.join(state_dir(root, _DATA_DATE), ".mail_sent")
                )
            )
            self.assertTrue(tables_complete(root, other))
            for path in other_paths:
                self.assertTrue(os.path.isfile(path))


class TestHandlerAndMail(unittest.TestCase):
    def test_handler_validation_and_mail_is_reminder_only(self):
        with _temp_dir() as root:
            _write_all_tables(root, _DATA_DATE)
            handler = Gn96Handler(
                data_date=_DATA_DATE,
                recipients=["ops@example.com"],
                work_dir=root,
            )
            self.assertTrue(handler.is_download_complete(_DATA_DATE))
            result = handler._generate_report(
                state_dir(root, _DATA_DATE), _DATA_DATE
            )
            self.assertIsNone(result["output_path"])
            self.assertIn("24", result["messages"]["summary_message"])
            self.assertEqual(
                handler._mail_attachments(
                    state_dir(root, _DATA_DATE), _DATA_DATE
                ),
                [],
            )
            self.assertEqual(
                handler._mail_title(_DATA_DATE),
                "【CRM客户明细表下载 2026年11月】",
            )
            body = handler._mail_body(_DATA_DATE)
            self.assertIn("2026年11月", body)
            self.assertIn("共 24 个文件", body)
            self.assertIn("不附带文件", body)
            self.assertIn(agree_dir(root), body)
            self.assertIn(trend_dir(root), body)
            self.assertIn(os.path.join(agree_dir(root), "2026-11"), body)
            self.assertIn(os.path.join(trend_dir(root), "2026-11"), body)
            self.assertIn(
                "寄递业务协议客户交寄情况表_快包_202611.xlsx", body
            )
            self.assertIn(
                "客户收入趋势分析表_即日专递_202511.xlsx", body
            )

            set_root_dir(root)
            fake = {"sent": ["ops@example.com"], "failed": []}
            with mock.patch(
                "sudi_rpa.platforms.xinyidai.handler_base.notify",
                return_value=fake,
            ) as notify:
                status = handler.send_mail(_DATA_DATE)
            self.assertEqual(status, "sent")
            sent_payload = notify.call_args.args[0]
            self.assertEqual(sent_payload["file_list"], [])
            self.assertEqual(sent_payload["title"], handler._mail_title(_DATA_DATE))
            self.assertEqual(sent_payload["msg"], body)

    def test_handler_rejects_incomplete_download(self):
        with _temp_dir() as root:
            _write_all_tables(root, _DATA_DATE)
            path = table_path(root, TREND_SPECS[0], _DATA_DATE)
            os.remove(path)
            handler = Gn96Handler(
                data_date=_DATA_DATE, work_dir=root
            )
            self.assertFalse(handler.is_download_complete(_DATA_DATE))
            with self.assertRaises(ValueError):
                handler._generate_report(state_dir(root, _DATA_DATE), _DATA_DATE)


if __name__ == "__main__":
    unittest.main()
