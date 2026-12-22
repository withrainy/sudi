# -*- coding: utf-8 -*-
"""GN-93 日期、参数映射、原始表校验、结果工作簿与发信口径（不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
import zipfile
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch
from urllib.parse import parse_qs, urlparse

import openpyxl
from openpyxl.utils import get_column_letter

from sudi_rpa.platforms.crm.login import (
    user_info_complete,
    user_info_missing_fields,
)
from sudi_rpa.scenarios.gn_93._config import config_for_entry
from sudi_rpa.scenarios.gn_93._const import (
    DEMAND,
    INDUSTRY_LEVEL2_DS_ALL,
    INDUSTRY_LEVEL2_SQ_ALL,
    STEP_CODES,
    TABLE_COUNT,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_93._disk import (
    clear_scene_outputs,
    is_valid_table_xlsx,
    missing_tables,
    plan_data_dates,
    report_month_bounds,
    report_month_number,
    report_month_start_for_run,
    report_period_label,
    result_file_name,
    result_path,
    result_sheet_names,
    scene_day_dir,
    statistic_period_strings,
    table_file_name,
    table_query_map,
    tables_complete,
    require_report_month_start,
)
from sudi_rpa.scenarios.gn_93 import _export as gn93_export
from sudi_rpa.scenarios.gn_93._export import (
    build_report_url,
    export_current_report,
    main_query_params,
)
from sudi_rpa.scenarios.gn_93._handler import Gn93Handler
from sudi_rpa.scenarios.gn_93._intranet import (
    plan_need_browser,
    plan_work_items,
)
from sudi_rpa.scenarios.gn_93._report import build_result_workbook

_ROOT = Path(__file__).resolve().parents[3]
_SOURCE_DIR = (
    _ROOT / "source_documents" / "8439-GN93" / "需求及模板文件" / "参考文档"
)
_RAW_DIR = _SOURCE_DIR / "原始数据"
_REFERENCE_FILE = _SOURCE_DIR / "结果文件" / "行业客户量收 - 2026年11月.xlsx"
_SAMPLE_TABLE_FILES = {
    "table1": "(15)",
    "table2": "(16)",
    "table3": "(28)",
    "table4": "(27)",
    "table5": "(25)",
    "table6": "(26)",
    "table7": "(20)",
    "table8": "(19)",
    "table9": "(17)",
    "table10": "(18)",
    "table11": "(21)",
    "table12": "(24)",
    "table13": "(22)",
    "table14": "(23)",
}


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


def _copy_sample_tables(folder: str) -> None:
    for key, suffix in _SAMPLE_TABLE_FILES.items():
        src = _RAW_DIR / ("行业客户量收分析（月） %s.xlsx" % suffix)
        dst = os.path.join(folder, table_file_name(key))
        shutil.copy2(str(src), dst)


def _hidden_columns(ws) -> set[str]:
    hidden: set[str] = set()
    for col in range(1, int(ws.max_column or 0) + 1):
        letter = get_column_letter(col)
        if ws.column_dimensions[letter].hidden:
            hidden.add(letter)
    return hidden


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes_and_numeric_fallback(self):
        self.assertEqual(DEMAND, "GN-93")
        self.assertEqual(STEP_CODES["GN-93"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertEqual(TABLE_COUNT, 14)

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

    def test_table_queries_match_requirement(self):
        queries = table_query_map("2026-11-01")
        self.assertEqual(len(queries), 14)
        # 表1：总部、商企+电商、当月、二级留空
        q1 = queries["table1"]
        self.assertEqual(
            (q1.stats_start, q1.stats_end, q1.compare_start, q1.compare_end),
            ("2026-11", "2026-11", "2025-11", "2025-11"),
        )
        self.assertEqual((q1.total_level, q1.industry1, q1.industry2),
                         ("1", "SQ','DS", ""))
        # 表2：总部、商企+电商、年累计
        q2 = queries["table2"]
        self.assertEqual(
            (q2.stats_start, q2.stats_end, q2.compare_start, q2.compare_end),
            ("2026-01", "2026-11", "2025-01", "2025-11"),
        )
        # 表3/5：总部商企二级全选
        q5 = queries["table5"]
        self.assertEqual(q5.total_level, "1")
        self.assertEqual(q5.industry1, "SQ")
        self.assertEqual(q5.industry2, INDUSTRY_LEVEL2_SQ_ALL)
        self.assertNotIn("SQ06", INDUSTRY_LEVEL2_SQ_ALL)
        # 表7：省商企一级、当月、二级留空
        q7 = queries["table7"]
        self.assertEqual(
            (q7.total_level, q7.industry1, q7.industry2),
            ("2", "SQ", ""),
        )
        # 表14：省电商二级全选、年累计
        q14 = queries["table14"]
        self.assertEqual(q14.total_level, "2")
        self.assertEqual(q14.industry1, "DS")
        self.assertEqual(q14.industry2, INDUSTRY_LEVEL2_DS_ALL)
        self.assertEqual(
            (q14.stats_start, q14.stats_end, q14.compare_start, q14.compare_end),
            ("2026-01", "2026-11", "2025-01", "2025-11"),
        )

    def test_period_labels_and_file_names(self):
        self.assertEqual(
            statistic_period_strings("2026-11-01", cumulative=False),
            ("2026-11", "2026-11", "2025-11", "2025-11"),
        )
        self.assertEqual(
            statistic_period_strings("2026-11-01", cumulative=True),
            ("2026-01", "2026-11", "2025-01", "2025-11"),
        )
        self.assertEqual(report_period_label("2026-11-01"), "2026年11月")
        self.assertEqual(report_month_number("2026-11-01"), 11)
        self.assertEqual(
            result_file_name("2026-11-01"),
            "行业客户量收 - 2026年11月.xlsx",
        )
        self.assertEqual(
            table_file_name("table1"),
            "行业客户量收分析（月） (表1).xlsx",
        )
        self.assertEqual(
            result_sheet_names("2026-11-01"),
            [
                "总部11月",
                "总部1-11月",
                "商企一级行业11月",
                "电商一级行业11月",
                "商企一级行业1-11月",
                "电商一级行业1-11月",
                "商企二级行业11月",
                "商企二级行业1-11月",
                "电商二级行业11月",
                "电商二级行业1-11月",
            ],
        )

    def test_manual_date_must_be_month_start(self):
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-15")
        self.assertEqual(
            require_report_month_start("2026-11-01"), "2026-11-01"
        )

    def test_plan_ready_skips_and_manual_forces(self):
        with _temp_dir() as root:
            config = config_for_entry(
                "intranet", {"基础文件夹路径": root}
            )
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 21)),
                ["2026-11-01"],
            )
            self.assertTrue(
                plan_need_browser(
                    "intranet", {"基础文件夹路径": root}
                )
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
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
            self.assertEqual(plan_data_dates(manual), ["2026-10-01"])
            items = plan_work_items(
                "intranet",
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
            self.assertEqual(items[0]["start_date"], "2026-10-01")
            self.assertEqual(items[0]["end_date"], "2026-10-31")
            self.assertTrue(
                plan_need_browser(
                    "intranet",
                    {"基础文件夹路径": root, "数据日期": "2026-10-01"},
                )
            )
            self.assertFalse(
                plan_need_browser(
                    "intranet", {"基础文件夹路径": root}
                )
            )


class TestParamsAndUrls(unittest.TestCase):
    def _info(self):
        return {
            "username": "王欣怡",
            "staffCode": "04283048",
            "orgLevel": 2,
            "serviceCode": "11",
            "crmStaffCode": "5022741028",
            "orgId": 687,
        }

    def test_user_info_mapping_and_query_params(self):
        info = self._info()
        self.assertTrue(user_info_complete(info))
        self.assertEqual(user_info_missing_fields(info), [])
        params = main_query_params(info, "2026-11-01", "table1")
        self.assertEqual(params["STAFFNAME"], "王欣怡")
        self.assertEqual(params["staffName"], "王欣怡")
        self.assertEqual(params["OPERATORCODE"], "04283048")
        self.assertEqual(params["orgLevel"], "2")
        self.assertEqual(params["SERVICECODE"], "11")
        self.assertEqual(params["CRMSTAFFCODE"], "5022741028")
        self.assertEqual(params["ORGID"], "687")
        self.assertEqual(params["STATIS_DATE_START_1"], "2026-11")
        self.assertEqual(params["STATIS_DATE_END_1"], "2026-11")
        self.assertEqual(params["CONT_DATE_START_1"], "2025-11")
        self.assertEqual(params["CONT_DATE_END_1"], "2025-11")
        self.assertEqual(params["IND_1ST_CATE_ID_1"], "SQ','DS")
        self.assertEqual(params["IND_2ND_CATE_ID_1"], "")
        self.assertEqual(params["TOTAL_LEVEL_1"], "1")
        self.assertEqual(params["SPEC_TYPE_ID_1"], "01")
        self.assertEqual(params["PROV_ID_1"], "00003500','00000100")
        url = build_report_url(info, "2026-11-01", "table5")
        parsed = urlparse(url)
        query = parse_qs(parsed.query)
        self.assertEqual(
            query["reportlet"][0],
            "ps/jd_fbis/202212_yx/008_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt",
        )
        self.assertEqual(query["STAFFNAME"], ["王欣怡"])
        self.assertEqual(query["STATIS_DATE_START_1"], ["2026-01"])
        self.assertEqual(query["STATIS_DATE_END_1"], ["2026-11"])
        self.assertEqual(query["CONT_DATE_START_1"], ["2025-01"])
        self.assertEqual(query["CONT_DATE_END_1"], ["2025-11"])
        self.assertEqual(query["IND_1ST_CATE_ID_1"], ["SQ"])
        self.assertEqual(query["IND_2ND_CATE_ID_1"], [INDUSTRY_LEVEL2_SQ_ALL])
        self.assertEqual(query["TOTAL_LEVEL_1"], ["1"])

    def test_missing_user_info_field_detected(self):
        info = {"username": "u", "staffCode": "1", "orgLevel": 2}
        missing = user_info_missing_fields(info)
        self.assertIn("crmStaffCode", missing)
        self.assertFalse(user_info_complete(info))
        with self.assertRaises(ValueError):
            main_query_params(info, "2026-11-01", "table1")


class TestRawTablesAndReport(unittest.TestCase):
    @unittest.skipUnless(_RAW_DIR.is_dir(), "缺少 GN-93 原始数据样例")
    def test_raw_table_validation_and_result_workbook(self):
        with _temp_dir() as root:
            config = config_for_entry(
                "intranet", {"基础文件夹路径": root}
            )
            folder = scene_day_dir(config.work_dir, "2026-11-01")
            os.makedirs(folder, exist_ok=True)
            _copy_sample_tables(folder)
            self.assertTrue(tables_complete(folder, "2026-11-01"))
            self.assertEqual(missing_tables(folder, "2026-11-01"), [])
            self.assertTrue(
                is_valid_table_xlsx(
                    os.path.join(folder, table_file_name("table3")),
                    "table3",
                    "2026-11-01",
                )
            )
            # 导出中的 .part 临时文件也必须能被正确校验（不能因扩展名误判）
            part_copy = os.path.join(folder, "_part_check.xlsx.part")
            shutil.copy2(
                os.path.join(folder, table_file_name("table3")), part_copy
            )
            try:
                self.assertTrue(
                    is_valid_table_xlsx(part_copy, "table3", "2026-11-01")
                )
            finally:
                os.remove(part_copy)
            # FineReport 导出文件可能 dimension=A1 但实际有数据行
            bad_dim = os.path.join(
                folder, "_bad_dimension.xlsx.part"
            )
            with zipfile.ZipFile(
                os.path.join(folder, table_file_name("table1")), "r"
            ) as src_zip, zipfile.ZipFile(
                bad_dim, "w", zipfile.ZIP_DEFLATED
            ) as dst_zip:
                for item in src_zip.infolist():
                    data = src_zip.read(item.filename)
                    if item.filename == "xl/worksheets/sheet1.xml":
                        text = data.decode("utf-8")
                        import re

                        text = re.sub(
                            r'<dimension ref="[^"]*"',
                            '<dimension ref="A1"',
                            text,
                            count=1,
                        )
                        data = text.encode("utf-8")
                    dst_zip.writestr(item, data)
            try:
                self.assertTrue(
                    is_valid_table_xlsx(bad_dim, "table1", "2026-11-01")
                )
            finally:
                os.remove(bad_dim)
            self.assertFalse(
                is_valid_table_xlsx(
                    os.path.join(folder, table_file_name("table3")),
                    "table4",
                    "2026-11-01",
                )
            )
            # 原始表已齐且未手工指定时无需浏览器
            self.assertFalse(
                plan_need_browser(
                    "intranet", {"基础文件夹路径": root}
                )
            )
            out = build_result_workbook(folder, "2026-11-01")
            self.assertEqual(out, result_path(folder, "2026-11-01"))
            self.assertTrue(os.path.isfile(out))
            wb = openpyxl.load_workbook(out, data_only=False)
            try:
                self.assertEqual(
                    wb.sheetnames, result_sheet_names("2026-11-01")
                )
                hq = wb["总部11月"]
                self.assertEqual(hq["A1"].value, "行业客户分析（月）")
                self.assertEqual(hq["F6"].value, 120069)
                self.assertEqual(hq["F7"].value, 65560)
                self.assertEqual(hq["F5"].value, "=F6+F7")
                self.assertEqual(hq["D8"].value, None)
                self.assertEqual(hq["D12"].value, "商企类")
                self.assertEqual(hq["E12"].value, "即时配")
                self.assertEqual(hq["D33"].value, "电商类")
                self.assertEqual(hq["E33"].value, "退换货")
                cumulative = wb["总部1-11月"]
                self.assertEqual(cumulative["F6"].value, 349683)
                self.assertEqual(cumulative["F7"].value, 249748)
                self.assertEqual(cumulative["D8"].value, "商企-生鲜")
                self.assertEqual(cumulative["D9"].value, "电商-农特")
                self.assertEqual(cumulative["H8"].value, "=H6-H21")
                self.assertEqual(cumulative["H9"].value, "=H7-H43")
                self.assertIn("2026-01~2026-11", cumulative["E1"].value)
                # 隐藏列：占比 + 重量
                self.assertEqual(
                    _hidden_columns(hq),
                    {"I", "J", "K", "L", "M", "Q", "R", "S", "T", "U", "Y"},
                )
                level1 = wb["商企一级行业11月"]
                self.assertEqual(
                    _hidden_columns(level1),
                    {"H", "I", "J", "K", "L", "P", "Q", "R", "S", "T", "X"},
                )
                level2 = wb["电商二级行业1-11月"]
                self.assertEqual(
                    _hidden_columns(level2),
                    {"I", "J", "K", "L", "M", "Q", "R", "S", "T", "U", "Y"},
                )
                # 单表 sheet 数值与原始表一致
                raw = openpyxl.load_workbook(
                    os.path.join(folder, table_file_name("table14")),
                    data_only=True,
                )
                try:
                    self.assertEqual(
                        wb["电商二级行业1-11月"]["A1"].value,
                        raw.active["A1"].value,
                    )
                    self.assertEqual(
                        wb["电商二级行业1-11月"]["F6"].value,
                        raw.active["F6"].value,
                    )
                finally:
                    raw.close()
                # 与需求样例结果文件逐格比对（允许累计总部标题与合计
                # 单元格锚点差异）
                if _REFERENCE_FILE.is_file():
                    ref = openpyxl.load_workbook(
                        str(_REFERENCE_FILE), data_only=False
                    )
                    try:
                        for name in wb.sheetnames:
                            a, b = wb[name], ref[name]
                            maxr = max(a.max_row, b.max_row)
                            maxc = max(a.max_column, b.max_column)
                            for row in range(1, maxr + 1):
                                for col in range(1, maxc + 1):
                                    va = a.cell(row, col).value
                                    vb = b.cell(row, col).value
                                    if va == vb:
                                        continue
                                    coord = (name, row, col)
                                    self.assertIn(
                                        coord,
                                        {
                                            ("总部1-11月", 1, 5),
                                            ("总部1-11月", 5, 1),
                                            ("总部1-11月", 5, 3),
                                        },
                                        "结果与样例不一致：%s R%dC%d %r != %r"
                                        % (name, row, col, va, vb),
                                    )
                    finally:
                        ref.close()
                handler = Gn93Handler(
                    data_date="2026-11-01",
                    recipients=["ops@example.com"],
                    work_dir=config.work_dir,
                )
                self.assertTrue(handler.is_download_complete("2026-11-01"))
                self.assertEqual(
                    handler._mail_attachments(folder, "2026-11-01"),
                    [out],
                )
                self.assertEqual(
                    handler._mail_title("2026-11-01"),
                    "【商企电商行业数据统计 2026年11月】",
                )
                body = handler._mail_body("2026-11-01")
                self.assertIn("行业客户量收 - 2026年11月.xlsx", body)
            finally:
                wb.close()
            # 手工重做清理
            marker = os.path.join(folder, "ready.flag")
            with open(marker, "w", encoding="utf-8") as handle:
                handle.write("ready")
            mail_dir = os.path.join(folder, ".mail_sent")
            os.makedirs(mail_dir, exist_ok=True)
            clear_scene_outputs(folder, "2026-11-01")
            self.assertFalse(os.path.exists(marker))
            self.assertFalse(os.path.isdir(mail_dir))
            self.assertFalse(os.path.exists(out))
            self.assertFalse(
                os.path.exists(os.path.join(folder, table_file_name("table1")))
            )
            self.assertFalse(tables_complete(folder, "2026-11-01"))

    def test_validation_failure_file_is_preserved(self):
        import base64
        import json

        class FakeWeb:
            def execute_script(self, script, *args):
                if "JSON.stringify(window.__RPA93DL)" in script:
                    payload = {
                        "state": "done",
                        "b64": base64.b64encode(b"not a valid xlsx").decode(),
                    }
                    return json.dumps(payload)
                if "window.__RPA93DL = null" in script:
                    return "started"
                return ""

        with _temp_dir() as folder:
            dest = os.path.join(
                folder, table_file_name("table1")
            )
            with patch.object(gn93_export, "_web", return_value=FakeWeb()):
                with self.assertRaises(RuntimeError) as ctx:
                    export_current_report(
                        dest, "table1", "2026-11-01"
                    )
            invalid = dest + ".invalid.xlsx"
            self.assertTrue(os.path.isfile(invalid))
            with open(invalid, "rb") as handle:
                self.assertEqual(handle.read(), b"not a valid xlsx")
            self.assertFalse(os.path.exists(dest))
            self.assertIn("失败文件已保留", str(ctx.exception))
            self.assertIn(invalid, str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
