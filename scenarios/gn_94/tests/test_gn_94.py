# -*- coding: utf-8 -*-
"""GN-94 日期、文件名、USER_INFO 映射、省份链接解析、省表校验与打包（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import json
import os
import shutil
import unittest
import uuid
import zipfile
from contextlib import contextmanager
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from sudi_rpa.platforms.crm.login import (
    user_info_complete,
    user_info_missing_fields,
)
from sudi_rpa.scenarios.gn_94._config import config_for_entry
from sudi_rpa.scenarios.gn_94._const import (
    EXPORT_ROW_COUNT,
    PROVINCE_COUNT,
    PROVINCE_LIST,
    REPORT_TITLE,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_94._disk import (
    clear_scene_outputs,
    is_valid_province_xlsx,
    missing_provinces,
    plan_data_dates,
    province_file_name,
    province_file_names,
    province_paths,
    provinces_complete,
    report_month_bounds,
    report_month_start_for_run,
    report_period_label,
    report_query_period,
    require_report_month_start,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_94._export import (
    build_detail_url,
    build_main_url,
    detail_query_params,
    main_query_params,
    parse_province_links,
)
from sudi_rpa.scenarios.gn_94._handler import Gn94Handler
from sudi_rpa.scenarios.gn_94._intranet import (
    plan_need_browser,
    plan_work_items,
)
from sudi_rpa.scenarios.gn_94._mail_attach import archive_path

_ROOT = Path(__file__).resolve().parents[3]
_SAMPLE_DIR = _ROOT / "source_documents" / "8437-GN94" / "网络录制及下载文件"
_SESSION_FILE = _SAMPLE_DIR / "Session storage.txt"
_MAIN_HTML_CANDIDATES = sorted(
    (
        path
        for path in _SAMPLE_DIR.glob("行业客户量收分析（月）*.html")
        if "跳转后" not in path.name
    ),
    key=lambda path: path.stat().st_mtime,
    reverse=True,
)
_MAIN_HTML = (
    _MAIN_HTML_CANDIDATES[0]
    if _MAIN_HTML_CANDIDATES
    else _SAMPLE_DIR / "行业客户量收分析（月）.html"
)
_SAMPLE_XLSX = _SAMPLE_DIR / "01 北京市 1-11月政务行业客户量收分析（月）.xlsx"


@contextmanager
def _temp_dir():
    base = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "_tmp"
    )
    os.makedirs(base, exist_ok=True)
    path = os.path.join(base, uuid.uuid4().hex)
    os.makedirs(path)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


def _write_fake_xlsx(path: str, province_name: str) -> None:
    padding = "padding" * 80
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main"><sheetData><row><c><is><t>'
        f"{REPORT_TITLE}</t></is></c></row><row><c><is><t>"
        f"{province_name}</t></is></c></row><row><c><is><t>"
        f"{padding}</t></is></c></row></sheetData></worksheet>"
    )
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(
        path, "w", compression=zipfile.ZIP_DEFLATED
    ) as archive:
        archive.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def _write_all_provinces(folder: str, data_date: str) -> list[str]:
    paths = province_paths(folder, data_date)
    for (_code, name), path in zip(PROVINCE_LIST, paths):
        _write_fake_xlsx(path, name)
    return paths


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(STEP_CODES["GN-94"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")

    def test_default_report_month_is_previous_month(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 21)).isoformat(),
            "2026-11-01",
        )
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 1, 3)).isoformat(),
            "2025-12-01",
        )
        self.assertEqual(
            report_month_bounds("2026-11-01"),
            ("2026-11-01", "2026-11-30"),
        )

    def test_query_period_is_year_to_report_month(self):
        self.assertEqual(
            report_query_period("2026-11-01"),
            {
                "STATIS_DATE_START_1": "2026-01",
                "STATIS_DATE_END_1": "2026-11",
                "CONT_DATE_START_1": "2025-01",
                "CONT_DATE_END_1": "2025-11",
            },
        )
        self.assertEqual(
            report_period_label("2026-11-01"), "2026年1-11月"
        )
        self.assertEqual(
            report_period_label("2027-01-01"), "2027年1-1月"
        )

    def test_manual_date_must_be_month_start(self):
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-15")
        self.assertEqual(
            require_report_month_start("2026-11-01"), "2026-11-01"
        )

    def test_province_file_name_matches_sample(self):
        self.assertEqual(len(PROVINCE_LIST), PROVINCE_COUNT)
        self.assertEqual(
            province_file_name(1, "北京市", "2026-11-01"),
            "01 北京市 1-11月政务行业客户量收分析（月）.xlsx",
        )
        self.assertEqual(
            province_file_name(11, "浙江省", "2026-11-01"),
            "11 浙江省 1-11月政务行业客户量收分析（月）.xlsx",
        )
        names = province_file_names("2026-11-01")
        self.assertEqual(len(names), 31)
        self.assertEqual(len(set(names)), 31)

    def test_plan_ready_skips_and_manual_forces(self):
        with _temp_dir() as root:
            config = config_for_entry(
                "intranet", {"基础文件夹路径": root}
            )
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 21)),
                ["2026-11-01"],
            )
            ready_dir = scene_day_dir(config.work_dir, "2026-11-01")
            os.makedirs(ready_dir, exist_ok=True)
            with open(
                os.path.join(ready_dir, "ready.flag"),
                "w",
                encoding="utf-8",
            ) as handle:
                handle.write("ready")
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 21)),
                [],
            )
            manual = config_for_entry(
                "intranet",
                {
                    "基础文件夹路径": root,
                    "数据日期": "2026-10-01",
                },
            )
            self.assertEqual(
                plan_data_dates(manual), ["2026-10-01"]
            )
            items = plan_work_items(
                "intranet",
                {
                    "基础文件夹路径": root,
                    "数据日期": "2026-10-01",
                },
            )
            self.assertEqual(items[0]["start_date"], "2026-10-01")
            self.assertEqual(items[0]["end_date"], "2026-10-31")
            self.assertTrue(
                plan_need_browser(
                    "intranet",
                    {
                        "基础文件夹路径": root,
                        "数据日期": "2026-10-01",
                    },
                )
            )


class TestParamsAndLinks(unittest.TestCase):
    def test_user_info_mapping_and_query_params(self):
        info = {
            "username": "赵梦嘉",
            "staffCode": "04283015",
            "orgLevel": 2,
            "serviceCode": "11",
            "crmStaffCode": "5022650184",
            "orgId": 689,
        }
        self.assertTrue(user_info_complete(info))
        self.assertEqual(user_info_missing_fields(info), [])
        params = main_query_params(info, "2026-11-01")
        self.assertEqual(params["STAFFNAME"], "赵梦嘉")
        self.assertEqual(params["staffName"], "赵梦嘉")
        self.assertEqual(params["OPERATORCODE"], "04283015")
        self.assertEqual(params["ORGLEVEL"], "2")
        self.assertEqual(params["SERVICECODE"], "11")
        self.assertEqual(params["CRMSTAFFCODE"], "5022650184")
        self.assertEqual(params["ORGID"], "689")
        self.assertEqual(params["IND_1ST_CATE_ID_1"], "ZW")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "01','06")
        self.assertEqual(params["TOTAL_LEVEL_1"], "2")
        self.assertEqual(
            params["PRD_3RD_CATE_ID_1"], "CP0701-P','CP0704-P"
        )
        self.assertEqual(params["STATIS_DATE_START_1"], "2026-01")
        self.assertEqual(params["STATIS_DATE_END_1"], "2026-11")
        self.assertEqual(params["CONT_DATE_START_1"], "2025-01")
        self.assertEqual(params["CONT_DATE_END_1"], "2025-11")
        self.assertEqual(params["TOTAL_LEVEL_1"], "2")
        self.assertEqual(params["TOTAL_TYPE_1"], "0")
        self.assertEqual(params["STATISTICAL_UNIT_1"], "1")
        self.assertEqual(params["STATISTICAL_UNIT_2"], "0")
        self.assertEqual(params["WITH_THEN_LOWER_1"], "1")
        self.assertEqual(params["STOCK_INCREASE_1"], "2")
        self.assertEqual(params["IND_1ST_CATE_ID_1"], "ZW")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "01','06")
        self.assertEqual(params["PRD_1ST_CATE_ID_1"], "CP")
        self.assertEqual(
            params["PRD_2ND_CATE_ID_1"], "CP01-P','CP07-P"
        )
        self.assertEqual(
            params["PRD_3RD_CATE_ID_1"], "CP0701-P','CP0704-P"
        )
        self.assertEqual(
            params["PRD_4TH_CATE_ID_1"],
            "CP0701','CP070101-P','CP070103','CP070104','CP070105',"
            "'CP0704','CP070401','CP070402','CP070403','CP070404','CP070405",
        )
        for key in (
            "PRD_5TH_CATE_ID_1",
            "PRD_6TH_CATE_ID_1",
            "PRD_7TH_CATE_ID_1",
            "PRD_8TH_CATE_ID_1",
        ):
            self.assertEqual(params[key], "")
        self.assertEqual(params["PROV_ID_1"], "00003500','00000100")
        self.assertEqual(params["TOP_1"], "10000")
        self.assertEqual(params["TOP_2"], "340000")

        detail = detail_query_params(info, "2026-11-01", "110000")
        self.assertEqual(detail["TOP_1"], EXPORT_ROW_COUNT)
        self.assertEqual(detail["TOP_2"], "34000000")
        self.assertEqual(detail["PROV_ID_1_1"], "110000")
        self.assertEqual(detail["IND_1ST_CATE_ID_1_1"], "ZW")

        self.assertIn(
            "OPERATORCODE=", build_main_url(info, "2026-11-01")
        )
        detail_url = build_detail_url(detail)
        self.assertIn(
            "viewlet=%252Fps%252Fjd_fbis%252F202212_ls%252F"
            "004_ST_CMS_FBIS_TR_CUST_DTL_ANALY_M_1.cpt",
            detail_url,
        )
        query = parse_qs(urlparse(detail_url).query)
        self.assertEqual(query["PROV_ID_1_1"], ["110000"])
        self.assertEqual(query["TOP_1"], [EXPORT_ROW_COUNT])
        self.assertEqual(query["TOP_2"], ["34000000"])

    def test_missing_user_info_field_detected(self):
        info = {"username": "u", "staffCode": "1", "orgLevel": 2}
        missing = user_info_missing_fields(info)
        self.assertIn("crmStaffCode", missing)
        self.assertFalse(user_info_complete(info))
        with self.assertRaises(ValueError):
            main_query_params(info, "2026-11-01")

    @unittest.skipUnless(_MAIN_HTML.is_file(), "缺少主报表 HTML 样例")
    def test_parse_recorded_province_links(self):
        page_html = _MAIN_HTML.read_text(
            encoding="utf-8", errors="replace"
        )
        links = parse_province_links(page_html)
        self.assertEqual(len(links), 31)
        self.assertEqual(links[0]["code"], "110000")
        self.assertEqual(links[0]["name"], "北京市")
        self.assertEqual(links[-1]["code"], "650000")
        self.assertEqual(links[-1]["name"], "新疆维吾尔自治区")
        self.assertEqual(
            {link["code"] for link in links},
            {code for code, _name in PROVINCE_LIST},
        )
        params = links[0]["params"]
        self.assertEqual(params["STATIS_DATE_START_1"], "2026-01")
        self.assertEqual(params["STATIS_DATE_END_1"], "2026-11")
        self.assertEqual(params["STAFFNAME"], "赵梦嘉")
        self.assertEqual(params["ORGID"], "689")
        self.assertEqual(params["TOP_1"], "10000")

    @unittest.skipUnless(_SESSION_FILE.is_file(), "缺少 USER_INFO 样例")
    def test_session_storage_user_info(self):
        info = json.loads(_SESSION_FILE.read_text(encoding="utf-8"))
        self.assertTrue(user_info_complete(info))
        params = main_query_params(info, "2026-11-01")
        self.assertEqual(params["STAFFNAME"], "赵梦嘉")
        self.assertEqual(params["OPERATORCODE"], "04283015")
        self.assertEqual(params["CRMSTAFFCODE"], "5022650184")
        self.assertEqual(params["ORGID"], "689")
        self.assertEqual(params["SERVICECODE"], "11")


class TestProvinceFilesAndMail(unittest.TestCase):
    def test_fake_xlsx_validation(self):
        with _temp_dir() as folder:
            path = os.path.join(
                folder,
                "01 北京市 1-11月政务行业客户量收分析（月）.xlsx",
            )
            _write_fake_xlsx(path, "北京市")
            self.assertTrue(is_valid_province_xlsx(path, "北京市"))
            self.assertFalse(is_valid_province_xlsx(path, "天津市"))
            self.assertFalse(
                is_valid_province_xlsx(path + ".missing", "北京市")
            )
            with open(path, "wb") as handle:
                handle.write(b"not a zip")
            self.assertFalse(is_valid_province_xlsx(path, "北京市"))

    @unittest.skipUnless(_SAMPLE_XLSX.is_file(), "缺少省明细表样例")
    def test_source_sample_xlsx_valid(self):
        self.assertTrue(
            is_valid_province_xlsx(str(_SAMPLE_XLSX), "北京市")
        )
        self.assertFalse(
            is_valid_province_xlsx(str(_SAMPLE_XLSX), "天津市")
        )

    def test_complete_archive_and_mail_content(self):
        with _temp_dir() as folder:
            scene = os.path.join(folder, "2026-11-01")
            paths = _write_all_provinces(scene, "2026-11-01")
            self.assertTrue(provinces_complete(scene, "2026-11-01"))
            self.assertEqual(
                missing_provinces(scene, "2026-11-01"), []
            )
            os.remove(paths[0])
            self.assertFalse(
                provinces_complete(scene, "2026-11-01")
            )
            missing = missing_provinces(scene, "2026-11-01")
            self.assertEqual(len(missing), 1)
            self.assertEqual(missing[0]["name"], "北京市")
            _write_fake_xlsx(paths[0], "北京市")

            handler = Gn94Handler(
                data_date="2026-11-01",
                recipients=["ops@example.com"],
                work_dir=folder,
            )
            self.assertTrue(
                handler.is_download_complete("2026-11-01")
            )
            attachments = handler._mail_attachments(
                scene, "2026-11-01"
            )
            self.assertEqual(
                [os.path.basename(path) for path in attachments],
                ["政务行业客户量收分析（月）_202611.zip"],
            )
            self.assertEqual(
                attachments[0], archive_path(scene, "2026-11-01")
            )
            with zipfile.ZipFile(attachments[0], "r") as archive:
                self.assertEqual(
                    archive.namelist(),
                    province_file_names("2026-11-01"),
                )
                self.assertIsNone(archive.testzip())
            self.assertEqual(
                handler._mail_title("2026-11-01"),
                "【CRM政务行业客户明细导出 2026年1-11月】",
            )
            body = handler._mail_body("2026-11-01")
            self.assertIn(
                "政务行业客户量收分析（月）_202611.zip", body
            )
            self.assertIn(
                "01 北京市 1-11月政务行业客户量收分析（月）.xlsx",
                body,
            )
            self.assertIn(REPORT_TITLE, body)

    def test_clear_scene_outputs_for_manual_rerun(self):
        with _temp_dir() as folder:
            paths = _write_all_provinces(folder, "2026-11-01")
            marker = os.path.join(folder, "ready.flag")
            with open(marker, "w", encoding="utf-8") as handle:
                handle.write("ready")
            mail_dir = os.path.join(folder, ".mail_sent")
            os.makedirs(mail_dir)
            clear_scene_outputs(folder, "2026-11-01")
            self.assertFalse(os.path.exists(marker))
            self.assertFalse(os.path.isdir(mail_dir))
            self.assertFalse(os.path.exists(paths[0]))
            self.assertFalse(provinces_complete(folder, "2026-11-01"))


if __name__ == "__main__":
    unittest.main()
