# -*- coding: utf-8 -*-
"""GN-38 单测：不访问真实平台/浏览器/邮件。"""
from __future__ import annotations

import base64
import datetime as dt
import json
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from unittest import mock
from urllib.parse import parse_qs, urlencode

from openpyxl import Workbook, load_workbook

from sudi_rpa.scenarios.gn_38._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_38._const import (
    DEMAND,
    MERGED_FILE_NAME,
    MODE_MID,
    MODE_MENU_IDS,
    MODE_ORDER,
    MODE_POST,
    ORG_HIDDEN_VALUE,
    STEP_CODES,
    TABLE_SPECS,
    product_hidden_value,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_38._disk import (
    clear_scene_outputs,
    download_complete,
    expected_sheet_names,
    is_ready,
    is_valid_merged_xlsx,
    is_valid_table_xlsx,
    merged_path,
    missing_tables,
    plan_data_dates,
    raw_file_name,
    raw_path,
    raw_paths,
    read_mode,
    report_day_bounds_param,
    report_month_bounds,
    report_month_compact,
    report_month_param,
    report_month_start_for_run,
    report_period_label,
    require_report_month_start,
    scene_day_dir,
    tables_complete,
    validate_table_xlsx,
    write_mode,
)
from sudi_rpa.scenarios.gn_38 import _export as export_mod
from sudi_rpa.scenarios.gn_38._handler import Gn38Handler
from sudi_rpa.scenarios.gn_38._intranet import (
    plan_need_browser,
    plan_work_items,
)
from sudi_rpa.scenarios.gn_38._report import build_merged_workbook


def _write_fake_xlsx(path: str, label: str, *, value: int = 1) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet6"
    ws.append(["机构", "产品种类", "客户类型", "量收", "业务量"])
    ws.append(["北京市", label, "", value, value + 1])
    ws.append(["天津市", label, "", value + 2, value + 3])
    ws.append(["备注", "合并单元格", "", "", ""])
    ws.merge_cells("A4:B4")
    wb.save(path)
    wb.close()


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


class TestConstAndDates(unittest.TestCase):
    def test_step_codes_and_entries(self):
        self.assertEqual(DEMAND, "GN-38")
        self.assertEqual(STEP_CODES["GN-38"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertIsNone(resolve_entry_nums(2))
        self.assertEqual(MODE_MENU_IDS[MODE_POST], 584)
        self.assertEqual(MODE_MENU_IDS[MODE_MID], 45)
        self.assertEqual(MODE_ORDER, (MODE_POST, MODE_MID))

    def test_dates(self):
        self.assertEqual(
            report_month_start_for_run(dt.date(2026, 12, 6)).isoformat(),
            "2026-11-01",
        )
        self.assertEqual(
            report_month_start_for_run(dt.date(2027, 1, 1)).isoformat(),
            "2026-12-01",
        )
        self.assertEqual(
            report_month_bounds("2026-11-01"), ("2026-11-01", "2026-11-30")
        )
        self.assertEqual(report_month_param("2026-11-01"), "202611")
        self.assertEqual(report_month_compact("2026-11-01"), "202611")
        self.assertEqual(
            report_day_bounds_param("2026-11-01"), ("20261101", "20261130")
        )
        self.assertEqual(report_period_label("2026-11-01"), "2026年11月")
        with self.assertRaises(ValueError):
            require_report_month_start("2026-11-02")

    def test_file_names(self):
        self.assertEqual(
            raw_file_name(MODE_POST, TABLE_SPECS[0], "2026-11-01"),
            "新量收_机构分析报表_快递包裹_202611.xlsx",
        )
        self.assertEqual(
            raw_file_name(MODE_POST, TABLE_SPECS[3], "2026-11-01"),
            "新量收_机构分析报表_剔除数据_202611.xlsx",
        )
        self.assertEqual(
            raw_file_name(MODE_MID, TABLE_SPECS[2], "2026-11-01"),
            "新量收_事中_机构分析报表_特快_202611.xlsx",
        )
        self.assertEqual(
            MERGED_FILE_NAME[MODE_POST], "新量收_机构量收分析表.xlsx"
        )
        self.assertEqual(
            MERGED_FILE_NAME[MODE_MID], "新量收_事中_机构量收分析表.xlsx"
        )

    def test_product_hidden(self):
        self.assertEqual(
            product_hidden_value(TABLE_SPECS[0]), "'CP070102'"
        )
        self.assertEqual(
            product_hidden_value(TABLE_SPECS[2]),
            "'CP070101-P','CP070105','CP070103'",
        )
        self.assertEqual(
            product_hidden_value(TABLE_SPECS[3], ["A_1", "B_2"]),
            "'A_1','B_2'",
        )
        self.assertTrue(ORG_HIDDEN_VALUE.startswith("'110000'"))
        self.assertTrue(ORG_HIDDEN_VALUE.endswith("'650000'"))
        self.assertNotIn("'100000'", ORG_HIDDEN_VALUE)


class TestConfigAndPlan(unittest.TestCase):
    def test_config_for_entry(self):
        cfg = config_for_entry(
            "intranet",
            {
                "基础文件夹路径": r"D:\data",
                "数据日期": "2026-11-01",
                "目标邮箱": ["a@example.com", "b@example.com"],
                "登录信息": [
                    {
                        "平台地址": "https://10.4.233.215:9001/login",
                        "用户编号": "user",
                        "用户密码": "pwd",
                    }
                ],
            },
        )
        self.assertEqual(cfg.work_dir, r"D:\data\GN-38")
        self.assertEqual(cfg.root_dir, r"D:\data")
        self.assertEqual(cfg.data_dates, ("2026-11-01",))
        self.assertEqual(cfg.target_emails, ("a@example.com", "b@example.com"))
        self.assertEqual(cfg.user_id, "user")
        self.assertEqual(cfg.password, "pwd")
        self.assertEqual(cfg.home_page, "https://10.4.233.215:9001/login")

    def test_plan_default_and_ready(self):
        with _temp_dir() as tmp:
            cfg = IntranetConfig(work_dir=tmp, root_dir=tmp)
            dates = plan_data_dates(cfg, today=dt.date(2026, 12, 6))
            self.assertEqual(dates, ["2026-11-01"])
            folder = scene_day_dir(tmp, "2026-11-01")
            os.makedirs(folder, exist_ok=True)
            with open(os.path.join(folder, "ready.flag"), "w") as fh:
                fh.write("ready")
            self.assertTrue(is_ready(tmp, "2026-11-01"))
            self.assertEqual(
                plan_data_dates(cfg, today=dt.date(2026, 12, 6)), []
            )
            # 手工指定报告月即使已 ready 也重做
            cfg.data_dates = ("2026-11-01",)
            self.assertEqual(
                plan_data_dates(cfg, today=dt.date(2026, 12, 6)),
                ["2026-11-01"],
            )

    def test_plan_work_items_and_browser(self):
        with _temp_dir() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "数据日期": "2026-11-01",
            }
            items = plan_work_items("intranet", params)
            self.assertEqual(len(items), 1)
            self.assertEqual(items[0]["data_date"], "2026-11-01")
            self.assertEqual(
                items[0]["start_date"], "2026-11-01"
            )
            self.assertEqual(items[0]["end_date"], "2026-11-30")
            self.assertTrue(plan_need_browser("intranet", params))
            latest = report_month_start_for_run().strftime("%Y-%m-%d")
            folder = scene_day_dir(os.path.join(tmp, "GN-38"), latest)
            for spec in TABLE_SPECS:
                _write_fake_xlsx(
                    raw_path(folder, MODE_POST, spec, latest),
                    spec.label,
                )
            write_mode(folder, MODE_POST)
            self.assertTrue(download_complete(folder, latest))
            self.assertFalse(
                plan_need_browser(
                    "intranet",
                    {"基础文件夹路径": tmp},
                )
            )


class TestDiskValidation(unittest.TestCase):
    def test_validate_raw_and_merged(self):
        with _temp_dir() as tmp:
            data_date = "2026-11-01"
            paths = raw_paths(tmp, MODE_MID, data_date)
            for spec, path in zip(TABLE_SPECS, paths):
                _write_fake_xlsx(path, spec.label)
                self.assertEqual(validate_table_xlsx(path), [])
                self.assertTrue(is_valid_table_xlsx(path))
            self.assertTrue(tables_complete(tmp, MODE_MID, data_date))
            self.assertEqual(missing_tables(tmp, MODE_POST, data_date), list(TABLE_SPECS))
            merged = merged_path(tmp, MODE_MID)
            build_merged_workbook(paths, merged)
            self.assertTrue(is_valid_merged_xlsx(merged, data_date, MODE_MID))
            self.assertEqual(
                expected_sheet_names(data_date, MODE_MID),
                [
                    os.path.splitext(os.path.basename(p))[0]
                    for p in paths
                ],
            )
            self.assertFalse(is_valid_merged_xlsx(merged, data_date, MODE_POST))

    def test_validation_rejects_bad_file(self):
        with _temp_dir() as tmp:
            path = os.path.join(tmp, "bad.xlsx")
            with open(path, "wb") as fh:
                fh.write(b"not zip")
            self.assertTrue(validate_table_xlsx(path))
            self.assertFalse(is_valid_table_xlsx(path))
            self.assertTrue(validate_table_xlsx(os.path.join(tmp, "missing.xlsx")))

    def test_clear_scene_outputs(self):
        with _temp_dir() as tmp:
            data_date = "2026-11-01"
            folder = scene_day_dir(tmp, data_date)
            for spec in TABLE_SPECS:
                _write_fake_xlsx(
                    raw_path(folder, MODE_POST, spec, data_date), spec.label
                )
            write_mode(folder, MODE_POST)
            with open(os.path.join(folder, "ready.flag"), "w") as fh:
                fh.write("ready")
            clear_scene_outputs(tmp, data_date)
            self.assertFalse(read_mode(folder))
            self.assertFalse(download_complete(folder, data_date))
            self.assertFalse(is_ready(tmp, data_date))
            self.assertFalse(
                os.path.isfile(merged_path(folder, MODE_POST))
            )


class TestExportLogic(unittest.TestCase):
    def test_query_has_data(self):
        self.assertTrue(export_mod.query_has_data({"total": 32, "rows": [{}]}))
        self.assertFalse(export_mod.query_has_data({"total": 0, "rows": []}))
        self.assertFalse(
            export_mod.query_has_data(
                {"status": "0", "msg": "查询过慢", "total": 0, "rows": []}
            )
        )
        self.assertFalse(export_mod.query_has_data(None))
        self.assertTrue(export_mod.query_has_data({"total": 1}))

    def test_download_tables_falls_back_to_mid(self):
        post_payload = {"rptId": "3419", "param": {}}
        mid_payload = {"rptId": "3435", "param": {}}
        calls = []

        def fake_probe(mode, data_date):
            calls.append(mode)
            if mode == MODE_POST:
                return post_payload, False, {"total": 0, "rows": []}
            return mid_payload, True, {"total": 32, "rows": [{}]}

        with _temp_dir() as tmp:
            with mock.patch.object(
                export_mod, "_probe_mode", side_effect=fake_probe
            ), mock.patch.object(
                export_mod,
                "search_products",
                return_value=(["A_1", "B_2"], ["A", "B"]),
            ), mock.patch.object(
                export_mod,
                "_export_one",
                side_effect=lambda mode, data_date, folder, spec, codes,
                **kwargs: os.path.join(folder, spec.key),
            ) as export_one:
                mode, paths = export_mod.download_tables("2026-11-01", tmp)
        self.assertEqual(mode, MODE_MID)
        self.assertEqual(calls, [MODE_POST, MODE_MID])
        self.assertEqual(len(paths), 4)
        self.assertEqual(export_one.call_count, 4)
        # 剔除数据表用搜索到的全部匹配编码
        tichu_calls = [
            call for call in export_one.call_args_list
            if call.args[3].key == "tichu"
        ]
        self.assertEqual(tichu_calls[0].args[4], ["A_1", "B_2"])
        # 表1复用探查询的 payload，不重复查询
        first_call = export_one.call_args_list[0]
        self.assertIs(first_call.kwargs.get("pre_payload"), mid_payload)

    def test_download_tables_raises_when_both_empty(self):
        with mock.patch.object(
            export_mod,
            "_probe_mode",
            return_value=({"rptId": "3419", "param": {}}, False, {}),
        ):
            with self.assertRaises(RuntimeError):
                export_mod.download_tables("2026-11-01", "tmp")

    def test_export_retries_three_times(self):
        spec = TABLE_SPECS[0]
        calls = {"query": 0, "download": 0}

        def fake_query(payload):
            calls["query"] += 1
            if calls["query"] < 3:
                raise RuntimeError("boom")
            return {"total": 1, "rows": [{}]}

        def fake_download(dest, payload, **kwargs):
            calls["download"] += 1
            return dest

        with _temp_dir() as tmp:
            with mock.patch.object(
                export_mod, "prepare_payload", return_value={"param": {}}
            ), mock.patch.object(
                export_mod, "query_report", side_effect=fake_query
            ), mock.patch.object(
                export_mod, "download_table", side_effect=fake_download
            ), mock.patch.object(export_mod.time, "sleep"):
                dest = export_mod._export_one(
                    MODE_POST, "2026-11-01", tmp, spec, spec.product_codes
                )
        self.assertEqual(dest, raw_path(tmp, MODE_POST, spec, "2026-11-01"))
        self.assertEqual(calls, {"query": 3, "download": 1})

    def test_search_products_dedup_and_double_encode(self):
        term = "拼多多退换货物品"
        captured = []

        def fake_request(**kwargs):
            captured.append(kwargs["path"])
            payload = [
                {"id": "X_1", "name": "A"},
                {"id": "X_1", "name": "A"},
                {"id": "X_2", "name": "B"},
            ]
            text = json.dumps(payload, ensure_ascii=False)
            return base64.b64encode(text.encode("utf-8")).decode("ascii")

        with mock.patch.object(
            export_mod, "page_request", side_effect=fake_request
        ):
            ids, names = export_mod.search_products([term], "3435")
        self.assertEqual(ids, ["X_1", "X_2"])
        self.assertEqual(names, ["A", "B"])
        self.assertIn("%25", captured[0])
        self.assertIn("3435", captured[0])

    def test_query_report_builds_expected_forms(self):
        calls = []

        def fake_request(**kwargs):
            calls.append(kwargs)
            if kwargs["path"].endswith("queryRptInfo"):
                text = json.dumps(
                    {"total": 3, "rows": [{}]}, ensure_ascii=False
                )
                return base64.b64encode(text.encode()).decode()
            return base64.b64encode(b"{}").decode()

        payload = {
            "rptId": "3435",
            "param": {
                "rptId": "3435",
                "hid_clctOrgCode": ORG_HIDDEN_VALUE,
                "hid_productCode": "'CP070102'",
                "dayCode_start": "20261101",
                "dayCode_end": "20261130",
                "formatType": "##",
                "rptIdx": "mail_cnt",
                "rptDim": "orgName,productName",
            },
            "dynamicFormate": "##",
        }
        with mock.patch.object(
            export_mod, "page_request", side_effect=fake_request
        ):
            data = export_mod.query_report(payload)
        self.assertEqual(data["total"], 3)
        self.assertEqual(len(calls), 2)
        header_form = parse_qs(urlencode(calls[0]["form"]))
        self.assertEqual(header_form["rptId"], ["3435"])
        self.assertEqual(header_form["dynamicFormate"], ["##"])
        query_form = parse_qs(urlencode(calls[1]["form"]))
        self.assertEqual(query_form["page"], ["1"])
        self.assertEqual(query_form["rows"], ["500"])
        self.assertEqual(query_form["dayCode_start"], ["20261101"])


class TestHandlerFlow(unittest.TestCase):
    def test_process_merges_and_mail_attachments(self):
        data_date = "2026-11-01"
        with _temp_dir() as tmp:
            folder = scene_day_dir(tmp, data_date)
            paths = raw_paths(folder, MODE_MID, data_date)
            for spec, path in zip(TABLE_SPECS, paths):
                _write_fake_xlsx(path, spec.label, value=spec.index)
            write_mode(folder, MODE_MID)
            handler = Gn38Handler(
                data_date=data_date, recipients=["a@example.com"], work_dir=tmp
            )
            result = handler.process(data_date)
            merged = merged_path(folder, MODE_MID)
            self.assertEqual(result["output_path"], merged)
            wb = load_workbook(merged)
            try:
                self.assertEqual(
                    wb.sheetnames,
                    [
                        os.path.splitext(os.path.basename(p))[0]
                        for p in paths
                    ],
                )
                first = wb[wb.sheetnames[0]]
                self.assertEqual(first["A2"].value, "北京市")
                self.assertIn("A4:B4", [str(r) for r in first.merged_cells.ranges])
            finally:
                wb.close()
            attachments = handler._mail_attachments(folder, data_date)
            self.assertEqual(len(attachments), 5)
            self.assertEqual(attachments[0], merged)
            body = handler._mail_body(data_date)
            self.assertIn("事中分析", body)
            self.assertIn("新量收_事中_机构量收分析表.xlsx", body)
            self.assertIn("快递包裹质效通报处理", handler._mail_title(data_date))

    def test_download_writes_mode_marker(self):
        data_date = "2026-11-01"
        with _temp_dir() as tmp:
            folder = scene_day_dir(tmp, data_date)
            paths = raw_paths(folder, MODE_POST, data_date)
            def fake_download(data_date_arg, folder_arg):
                for spec, path in zip(TABLE_SPECS, paths):
                    _write_fake_xlsx(path, spec.label)
                return MODE_POST, paths

            handler = Gn38Handler(
                data_date=data_date, recipients=[], work_dir=tmp
            )
            with mock.patch(
                "sudi_rpa.scenarios.gn_38._handler.download_tables",
                side_effect=fake_download,
            ):
                status = handler.download(data_date)
            self.assertEqual(status, "success")
            self.assertEqual(read_mode(folder), MODE_POST)
            self.assertTrue(handler.is_download_complete(data_date))


class TestPlatformLoginKind(unittest.TestCase):
    def test_runner_detects_postage_hosts(self):
        from sudi_rpa.runner import (
            _logout_handler,
            detect_login_kind_from_url,
        )

        self.assertEqual(
            detect_login_kind_from_url("https://10.4.233.215:9001/login"),
            "ems_postage",
        )
        self.assertEqual(
            detect_login_kind_from_url(
                "http://10.2.194.235:3000/ems-postage-app/menu/homePage"
            ),
            "ems_postage",
        )
        self.assertEqual(
            detect_login_kind_from_url(
                "http://10.3.51.209:8002/rptweb/rptTools/showRpt/showRptIndex"
            ),
            "ems_postage",
        )
        self.assertTrue(callable(_logout_handler("ems_postage")))

    def test_login_page_classify(self):
        from sudi_rpa.platforms.ems_postage.login_page import (
            classify,
            is_fatal,
        )

        self.assertEqual(classify("验证码错误"), "captcha")
        self.assertEqual(classify("用户名或密码错误"), "password")
        self.assertEqual(classify("密码已过期"), "expired")
        self.assertTrue(is_fatal("password"))
        self.assertFalse(is_fatal("captcha"))


if __name__ == "__main__":
    unittest.main()
