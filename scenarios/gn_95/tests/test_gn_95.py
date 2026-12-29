# -*- coding: utf-8 -*-
"""GN-95 日期/参数、原始表解析、结果口径、HTML 伪 xls 与编号（不碰浏览器）。"""
from __future__ import annotations

import base64
import datetime as dt
import json
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch

import openpyxl

from sudi_rpa.scenarios.gn_95._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.gn_95._const import (
    DEMAND,
    MIX_TARGETS,
    ORG_CODE,
    PROVINCE_COUNT,
    SCENE_NAME,
    SHOULD_TARGETS,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_95._disk import (
    clear_scene_outputs,
    is_scheduled_day,
    is_ready,
    mix_date_range,
    mix_raw_file_name,
    mix_raw_path,
    mmdd,
    plan_data_dates,
    previous_month_slash,
    result_file_name,
    result_path,
    result_title,
    scene_day_dir,
    should_date_range,
    should_raw_file_name,
    should_raw_path,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.gn_95._export import (
    mix_list_form,
    mix_query_params,
    parse_mix_list,
    should_result_form,
)
from sudi_rpa.scenarios.gn_95._handler import Gn95Handler
from sudi_rpa.scenarios.gn_95._html_xls import build_html_xls_from_result
from sudi_rpa.scenarios.gn_95._intranet import run_intranet
from sudi_rpa.scenarios.gn_95._report import (
    build_result_workbook,
    compute_result,
    is_valid_mix_raw,
    is_valid_should_raw,
    normalize_province_name,
    parse_ratio,
    read_mix_table,
    read_should_table,
    validate_mix_raw,
    validate_result_workbook,
    validate_should_raw,
)

_ROOT = Path(__file__).resolve().parents[3]
_SOURCE_DIR = _ROOT / "source_documents" / "8477-GN95"
_DOC_DIR = _SOURCE_DIR / "需求及模板文件"
_REF_RAW_DIR = _DOC_DIR / "参考文件" / "原始数据"
_REF_RESULT = (
    _DOC_DIR / "参考文件" / "结果文件" / "混合收寄和集包率计算1212.xlsx"
)
_NET_DIR = _SOURCE_DIR / "网络录制及下载文件"
_REF_MIX_RAW = _REF_RAW_DIR / "混合收寄报表导出1212.xlsx"
_REF_SHOULD_RAW = _REF_RAW_DIR / "应集必集情况月报考核统计20261217省.xls"
_DOWNLOADED_MIX_RAW = _NET_DIR / "混合收寄报表导出.xlsx"
_DOWNLOADED_SHOULD_RAW = (
    _NET_DIR / "应集必集情况月报考核统计20261223T080116995Z.xls"
)
_FEEDBACK_DIR = _SOURCE_DIR / "【混合收寄和集包完成情况通报和考核 2026-12-24】"
_FEEDBACK_MIX_RAW = _FEEDBACK_DIR / "混合收寄统计表_20261224省.xlsx"
_FEEDBACK_SHOULD_RAW = _FEEDBACK_DIR / "应集必集情况月报考核统计_20261224省.xls"
_FEEDBACK_RESULT = _FEEDBACK_DIR / "混合收寄和集包率计算1224.xlsx"
_DATA_DATE = "2026-12-12"
_CUR_DATE = "2026-12-23"
_FEEDBACK_DATE = "2026-12-24"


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


def _har_response_text(har_name: str, entry_index: int) -> str:
    payload = json.loads((_NET_DIR / har_name).read_text(encoding="utf-8"))
    entry = payload["log"]["entries"][entry_index]
    content = entry["response"]["content"]
    text = content.get("text", "")
    if content.get("encoding") == "base64":
        text = base64.b64decode(text).decode("utf-8", "replace")
    return text


class _Config:
    def __init__(self, work_dir, data_dates=()):
        self.work_dir = work_dir
        self.data_dates = tuple(data_dates)


class TestConstAndDates(unittest.TestCase):
    def test_step_codes_and_targets(self):
        self.assertEqual(DEMAND, "GN-95")
        self.assertEqual(STEP_CODES["GN-95"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertEqual(SCENE_NAME, "混合收寄和集包完成情况通报和考核")
        self.assertEqual(ORG_CODE, "00000100")
        self.assertEqual(PROVINCE_COUNT, 31)
        self.assertEqual(len(MIX_TARGETS), 32)
        self.assertEqual(len(SHOULD_TARGETS), 32)
        self.assertAlmostEqual(MIX_TARGETS["全国"], 0.842627522668164)
        self.assertAlmostEqual(MIX_TARGETS["广东"], 0.943550600774671)
        self.assertEqual(SHOULD_TARGETS["浙江"], 0.98)
        self.assertEqual(SHOULD_TARGETS["广东"], 0.96)
        self.assertEqual(SHOULD_TARGETS["北京"], 0.96)
        self.assertEqual(SHOULD_TARGETS["上海"], 0.95)

    def test_query_ranges_follow_t_minus_2_and_t_minus_1(self):
        self.assertEqual(
            mix_date_range(_CUR_DATE), ("2026-12-01", "2026-12-21")
        )
        self.assertEqual(
            should_date_range(_CUR_DATE), ("2026-12-01", "2026-12-22")
        )
        self.assertEqual(
            mix_date_range("2026-01-04"), ("2026-01-01", "2026-01-02")
        )
        self.assertEqual(
            should_date_range("2026-01-04"), ("2026-01-01", "2026-01-03")
        )
        with self.assertRaises(ValueError):
            mix_date_range("2026-12-01")
        with self.assertRaises(ValueError):
            should_date_range("2026-12-01")

    def test_file_names_and_title(self):
        self.assertEqual(yyyymmdd(_CUR_DATE), "20261223")
        self.assertEqual(mmdd(_CUR_DATE), "1223")
        self.assertEqual(mmdd("2026-01-04"), "0104")
        self.assertEqual(
            mix_raw_file_name(_CUR_DATE), "混合收寄统计表_20261223省.xlsx"
        )
        self.assertEqual(
            should_raw_file_name(_CUR_DATE),
            "应集必集情况月报考核统计_20261223省.xls",
        )
        self.assertEqual(
            result_file_name(_CUR_DATE), "混合收寄和集包率计算1223.xlsx"
        )
        self.assertEqual(
            result_file_name(_DATA_DATE), "混合收寄和集包率计算1212.xlsx"
        )
        self.assertEqual(
            result_title(_DATA_DATE),
            "2026年12月1-12日各省国内业务混收与集包完成情况",
        )
        self.assertEqual(
            result_title("2027-01-04"),
            "2027年1月1-4日各省国内业务混收与集包完成情况",
        )
        # 与参考结果文件的实际文件名/标题一致
        ref_wb = openpyxl.load_workbook(_REF_RESULT, read_only=True)
        try:
            self.assertEqual(
                ref_wb.active["A1"].value, result_title(_DATA_DATE)
            )
        finally:
            ref_wb.close()
        self.assertEqual(
            result_file_name(_DATA_DATE), _REF_RESULT.name
        )

    def test_previous_month_slash(self):
        self.assertEqual(previous_month_slash("2026-12-23"), "2026/11")
        self.assertEqual(previous_month_slash("2026-01-04"), "2025/12")
        self.assertEqual(previous_month_slash("2026-12-01"), "2026/11")

    def test_schedule_days(self):
        self.assertTrue(is_scheduled_day(dt.date(2026, 12, 21)))  # 周一
        self.assertTrue(is_scheduled_day(dt.date(2026, 12, 24)))  # 周四
        self.assertTrue(is_scheduled_day(dt.date(2026, 12, 4)))   # 4号
        self.assertFalse(is_scheduled_day(dt.date(2026, 12, 23)))  # 周三
        self.assertFalse(is_scheduled_day(dt.date(2026, 12, 22)))  # 周二

    def test_plan_without_history_only_runs_today(self):
        with _temp_dir() as work_dir:
            config = _Config(work_dir)
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 23)),
                ["2026-12-23"],
            )

    def test_plan_manual_dates_force_sorted_and_deduped(self):
        with _temp_dir() as work_dir:
            config = _Config(work_dir, ["2026-12-23", "2026-12-04"])
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 23)),
                ["2026-12-04", "2026-12-23"],
            )

    def test_plan_backfills_only_scheduled_missing_days(self):
        with _temp_dir() as work_dir:
            ready_day = "2026-12-15"
            os.makedirs(os.path.join(work_dir, ready_day), exist_ok=True)
            Path(work_dir, ready_day, "ready.flag").write_text(
                "ready", encoding="utf-8"
            )
            config = _Config(work_dir)
            # 窗口 12-14~12-23，已有 12-15；只补周一/周四/4号及当天
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 23)),
                ["2026-12-17", "2026-12-21", "2026-12-23"],
            )
            self.assertTrue(is_ready(work_dir, ready_day))
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 15)), []
            )

    def test_clear_scene_outputs_and_table_status(self):
        with _temp_dir() as folder:
            for path in (
                mix_raw_path(folder, _CUR_DATE),
                should_raw_path(folder, _CUR_DATE),
                result_path(folder, _CUR_DATE),
                os.path.join(folder, "ready.flag"),
                os.path.join(folder, "processed.flag"),
                os.path.join(folder, "downloaded.flag"),
            ):
                Path(path).write_text("x", encoding="utf-8")
            os.makedirs(os.path.join(folder, ".mail_sent"), exist_ok=True)
            Path(folder, ".mail_sent", "abc.sent").write_text(
                "x", encoding="utf-8"
            )
            keep = Path(folder, "keep.txt")
            keep.write_text("keep", encoding="utf-8")
            self.assertFalse(tables_complete(folder, _CUR_DATE))
            clear_scene_outputs(folder, _CUR_DATE)
            self.assertTrue(keep.is_file())
            self.assertFalse(
                os.path.exists(os.path.join(folder, "ready.flag"))
            )
            self.assertFalse(
                os.path.exists(os.path.join(folder, ".mail_sent"))
            )
            for path in (
                mix_raw_path(folder, _CUR_DATE),
                should_raw_path(folder, _CUR_DATE),
                result_path(folder, _CUR_DATE),
            ):
                self.assertFalse(os.path.exists(path))
            self.assertEqual(
                scene_day_dir("D:/base/GN-95", _CUR_DATE),
                os.path.join("D:/base/GN-95", _CUR_DATE),
            )


class TestConfig(unittest.TestCase):
    def test_config_parses_params_and_default_org(self):
        params = {
            "基础文件夹路径": r"D:\RPA",
            "数据日期": "2026-12-23",
            "登录信息": [
                {"平台地址": "", "用户编号": "user", "用户密码": "pwd"}
            ],
            "目标邮箱": "a@example.com;b@example.com",
            "发件邮箱": {"SMTP主机": "smtp.example.com"},
        }
        config = config_for_entry("intranet", params)
        self.assertEqual(
            config.work_dir, os.path.join(r"D:\RPA", "GN-95")
        )
        self.assertEqual(config.root_dir, r"D:\RPA")
        self.assertEqual(config.user_id, "user")
        self.assertEqual(config.password, "pwd")
        self.assertEqual(config.org_code, "00000100")
        self.assertEqual(config.data_dates, ("2026-12-23",))
        self.assertEqual(config.target_emails, ("a@example.com", "b@example.com"))
        self.assertTrue(config.send_mail)
        self.assertEqual(config.mail, {"SMTP主机": "smtp.example.com"})

    def test_config_allows_org_override_and_injected_targets(self):
        params = {
            "基础文件夹路径": r"D:\RPA",
            "登录信息": [
                {
                    "用户编号": "u",
                    "用户密码": "p",
                    "机构代码": "00000100",
                }
            ],
            "_target_emails": ["x@example.com"],
        }
        config = config_for_entry("intranet", params)
        self.assertEqual(config.org_code, "00000100")
        self.assertEqual(config.target_emails, ("x@example.com",))
        self.assertTrue(config.send_mail)
        self.assertEqual(config.data_dates, ())
        with self.assertRaises(ValueError):
            config_for_entry("other", params)


class TestExportParams(unittest.TestCase):
    def test_mix_query_params_match_har(self):
        form = mix_list_form(_CUR_DATE)
        self.assertEqual(form["pageNo"], 1)
        self.assertEqual(form["pageSize"], 50)
        self.assertEqual(form["queryType"], 0)
        self.assertEqual(form["queryTypeName"], "日报")
        self.assertEqual(form["queryLevel"], 0)
        self.assertEqual(form["queryLevelName"], "省")
        self.assertEqual(form["baseProductNo"], "11312,11510")
        self.assertEqual(form["baseProductName"], "国内快递包裹,电商标快")
        self.assertEqual(form["adjustTypeName"], "全部")
        self.assertEqual(form["postDateStartStr"], "2026-12-01")
        self.assertEqual(form["postDateEndStr"], "2026-12-21")
        export_params = mix_query_params(_CUR_DATE)
        self.assertNotIn("pageNo", export_params)
        self.assertEqual(export_params["postDateEndStr"], "2026-12-21")
        self.assertEqual(
            export_params["senderProvinceName"], "--选择省--"
        )
        self.assertEqual(export_params["senderCountyName"], "--选择区/县--")

    def test_should_result_form_matches_har(self):
        form = should_result_form(_CUR_DATE)
        self.assertEqual(form["userOrgCode"], "00000100")
        self.assertEqual(form["isScopeAll"], 1)
        self.assertEqual(form["scopeFlag"], [1, 2])
        self.assertEqual(form["statisticsType"], 1)
        self.assertEqual(form["baseProductCode"], [11312, 11510])
        self.assertEqual(form["beginDateDay"], "2026/12/01")
        self.assertEqual(form["endDateDay"], "2026/12/22")
        self.assertEqual(form["dateMonth"], "2026/11")
        self.assertEqual(form["weightFlag"], [1, 2, 3])
        self.assertEqual(form["volumeFlag"], 1)
        self.assertEqual(form["freshFlag"], 0)
        self.assertEqual(form["dispType"], 1)
        self.assertEqual(form["cycleState"], 1)

    def test_parse_mix_list_from_har_query_response(self):
        text = _har_response_text("10.4.188.1（1）.har", 46)
        payload = parse_mix_list(text)
        self.assertEqual(payload["resCode"], "A00001")
        self.assertEqual(len(payload["rows"]), 32)
        self.assertEqual(payload["rows"][0]["senderProvinceName"], "合计")
        with self.assertRaises(ValueError):
            parse_mix_list("not-json")
        with self.assertRaises(ValueError):
            parse_mix_list(json.dumps({"resCode": "E", "resMess": "x"}))

    def test_validate_should_result_html(self):
        from sudi_rpa.scenarios.gn_95._export import (
            validate_should_result_html,
        )

        text = _har_response_text("10.4.188.1（2）.har", 54)
        validate_should_result_html(text, _CUR_DATE)
        with self.assertRaises(ValueError):
            validate_should_result_html("<html>login</html>", _CUR_DATE)


class TestRawParsingAndHtmlXls(unittest.TestCase):
    def test_normalize_province_name(self):
        self.assertEqual(normalize_province_name("北京市(110000)"), "北京")
        self.assertEqual(normalize_province_name("内蒙古自治区"), "内蒙古")
        self.assertEqual(normalize_province_name("广西壮族自治区"), "广西")
        self.assertEqual(normalize_province_name("宁夏回族自治区"), "宁夏")
        self.assertEqual(normalize_province_name("新疆维吾尔自治区"), "新疆")
        self.assertEqual(normalize_province_name("西藏自治区"), "西藏")
        self.assertEqual(normalize_province_name("广东省"), "广东")
        self.assertEqual(normalize_province_name("合计"), "全国")
        self.assertEqual(normalize_province_name("全国"), "全国")

    def test_parse_ratio(self):
        self.assertEqual(parse_ratio("79.21%"), 0.7921)
        self.assertEqual(parse_ratio("30.0%"), 0.3)
        self.assertEqual(parse_ratio("92.71%"), 0.9271)
        self.assertEqual(parse_ratio(0.7921), 0.7921)
        self.assertEqual(parse_ratio("0.7921"), 0.7921)
        self.assertEqual(parse_ratio("0%"), 0.0)

    def test_read_reference_raw_tables(self):
        mix = read_mix_table(str(_REF_MIX_RAW))
        self.assertEqual(mix.total.name, "全国")
        self.assertEqual(mix.total.total_post, 584492134.0)
        self.assertEqual(mix.total.mix_volume, 462974234.0)
        self.assertAlmostEqual(mix.total.mix_rate, 0.7921)
        self.assertEqual(len(mix.provinces), 31)
        self.assertAlmostEqual(mix.provinces["广东"].mix_rate, 0.9567)

        should = read_should_table(str(_REF_SHOULD_RAW))
        self.assertEqual(should.total.name, "全国")
        self.assertEqual(should.total.should_volume, 609650107.0)
        self.assertEqual(should.total.done_volume, 565450315.0)
        self.assertAlmostEqual(should.total.rate, 0.9275)
        self.assertEqual(len(should.provinces), 31)
        self.assertAlmostEqual(should.provinces["北京"].rate, 0.9795)

    def test_validators_accept_samples_and_reject_garbage(self):
        self.assertTrue(is_valid_mix_raw(str(_REF_MIX_RAW)))
        self.assertTrue(is_valid_should_raw(str(_REF_SHOULD_RAW)))
        reasons = validate_mix_raw(str(_REF_SHOULD_RAW))
        self.assertTrue(reasons)
        with _temp_dir() as folder:
            bad = os.path.join(folder, "bad.xls")
            Path(bad).write_text("<html>login</html>", encoding="utf-8")
            self.assertFalse(is_valid_should_raw(bad))
            self.assertTrue(validate_should_raw(bad))

    def test_html_xls_matches_downloaded_export_byte_for_byte(self):
        result_html = _har_response_text("10.4.188.1（2）.har", 54)
        generated = build_html_xls_from_result(result_html)
        sample = _DOWNLOADED_SHOULD_RAW.read_text(encoding="utf-8-sig")
        self.assertEqual(generated, sample)

    def test_generated_html_xls_is_readable_and_valid(self):
        result_html = _har_response_text("10.4.188.1（2）.har", 54)
        generated = build_html_xls_from_result(result_html)
        with _temp_dir() as folder:
            path = os.path.join(folder, "table2.xls")
            Path(path).write_text(generated, encoding="utf-8")
            self.assertTrue(is_valid_should_raw(path, _CUR_DATE))
            table = read_should_table(path)
            self.assertEqual(len(table.provinces), 31)
            self.assertEqual(table.total.should_volume, 899222373.0)
            self.assertAlmostEqual(table.total.rate, 0.9271)
            self.assertAlmostEqual(table.provinces["广东"].rate, 0.9736)


class TestResultAgainstReference(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._tmp_ctx = _temp_dir()
        cls.folder = cls._tmp_ctx.__enter__()
        shutil.copyfile(
            str(_REF_MIX_RAW), mix_raw_path(cls.folder, _DATA_DATE)
        )
        shutil.copyfile(
            str(_REF_SHOULD_RAW), should_raw_path(cls.folder, _DATA_DATE)
        )
        cls.mix = read_mix_table(mix_raw_path(cls.folder, _DATA_DATE))
        cls.should = read_should_table(
            should_raw_path(cls.folder, _DATA_DATE)
        )
        cls.result = compute_result(cls.mix, cls.should)
        cls.output = build_result_workbook(cls.folder, _DATA_DATE)
        cls.wb = openpyxl.load_workbook(cls.output, data_only=False)
        cls.ws = cls.wb.active
        cls.ref_wb = openpyxl.load_workbook(_REF_RESULT, data_only=False)
        cls.ref = cls.ref_wb.active
        cls.ref_values_wb = openpyxl.load_workbook(
            _REF_RESULT, data_only=True
        )
        cls.ref_values = cls.ref_values_wb.active

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()
        cls.ref_wb.close()
        cls.ref_values_wb.close()
        cls._tmp_ctx.__exit__(None, None, None)

    def test_row_order_and_mixed_metrics_match_reference(self):
        self.assertEqual(self.result.national.name, "全国")
        self.assertEqual(len(self.result.provinces), 31)
        for index, item in enumerate(self.result.provinces):
            row = 5 + index
            self.assertEqual(item.name, self.ref_values.cell(row, 1).value)
            self.assertEqual(
                self.ws.cell(row, 1).value, self.ref_values.cell(row, 1).value
            )
            self.assertAlmostEqual(
                item.mix_rate, self.ref_values.cell(row, 2).value
            )
            self.assertAlmostEqual(
                item.mix_target, self.ref_values.cell(row, 3).value
            )
            self.assertAlmostEqual(
                item.mix_assess, self.ref_values.cell(row, 5).value, places=9
            )
            self.assertAlmostEqual(
                item.should_target, self.ref_values.cell(row, 8).value
            )
        native = self.ref_values["B4"].value
        self.assertAlmostEqual(self.result.national.mix_rate, native)
        self.assertAlmostEqual(self.result.national.mix_assess, 160.3)
        self.assertAlmostEqual(self.ws["B4"].value, self.ref_values["B4"].value)
        self.assertAlmostEqual(self.ws["C4"].value, self.ref_values["C4"].value)
        self.assertAlmostEqual(self.ws["E4"].value, self.ref_values["E4"].value)

    def test_national_is_sum_of_provinces_rounded_to_one_decimal(self):
        mix_sum = sum(item.mix_assess for item in self.result.provinces)
        should_sum = sum(item.should_assess for item in self.result.provinces)
        self.assertAlmostEqual(
            self.result.national.mix_assess, round(mix_sum, 1)
        )
        self.assertAlmostEqual(
            self.result.national.should_assess, round(should_sum, 1)
        )

    def test_mixed_rewards_match_reference_raw_helper_formulas(self):
        raw_wb = openpyxl.load_workbook(_REF_MIX_RAW, data_only=True)
        raw = raw_wb.active
        ref_rewards = {}
        for row in range(3, 34):
            name = raw.cell(row, 16).value
            ref_rewards[name] = raw.cell(row, 21).value
        eligible = set()
        for item in self.result.provinces:
            expected = ref_rewards.get(item.name)
            if expected is None:
                self.assertIsNone(
                    item.mix_reward, "%s 不应有奖励" % item.name
                )
            else:
                eligible.add(item.name)
                self.assertAlmostEqual(
                    item.mix_reward, expected, places=8
                )
        self.assertEqual(
            eligible, {"天津", "辽宁", "安徽", "江西", "广东"}
        )
        self.assertAlmostEqual(
            sum(item.mix_reward or 0 for item in self.result.provinces),
            self.result.national.mix_assess,
            places=8,
        )
        raw_wb.close()

    def test_should_rewards_only_for_zero_assessment_and_pool_is_half(self):
        total_base = 0.0
        for item in self.result.provinces:
            if item.should_assess == 0.0:
                self.assertIsNotNone(item.should_reward)
                row = self.should.provinces[item.name]
                base = row.done_volume - row.should_volume * item.should_target
                self.assertGreater(base, 0)
                total_base += base
            else:
                self.assertIsNone(item.should_reward)
        self.assertGreater(total_base, 0)
        self.assertAlmostEqual(
            sum(item.should_reward or 0 for item in self.result.provinces),
            self.result.national.should_assess / 2.0,
            places=8,
        )
        # 手算口径：占比 × 全国应集必集模拟考核金额的一半
        sample = next(
            item
            for item in self.result.provinces
            if item.should_reward is not None
        )
        row = self.should.provinces[sample.name]
        base = row.done_volume - row.should_volume * sample.should_target
        expected = (
            self.result.national.should_assess
            * 0.5
            * base
            / total_base
        )
        self.assertAlmostEqual(sample.should_reward, expected, places=10)

    def test_formulas_and_number_formats(self):
        for row in range(4, 36):
            self.assertEqual(self.ws["D%d" % row].value, "=C%d-B%d" % (row, row))
            self.assertEqual(self.ws["I%d" % row].value, "=H%d-G%d" % (row, row))
            self.assertEqual(self.ws["D%d" % row].number_format, "0.0%")
            self.assertEqual(self.ws["I%d" % row].number_format, "0.0%")
            self.assertEqual(self.ws["E%d" % row].number_format, "0.0")
            self.assertEqual(self.ws["J%d" % row].number_format, "0.0")
        for row in range(5, 36):
            self.assertEqual(self.ws["F%d" % row].value, "=E%d/E$4" % row)
            self.assertEqual(self.ws["K%d" % row].value, "=J%d/J$4" % row)
        self.assertEqual(self.ws["F4"].value, 1)
        self.assertEqual(self.ws["K4"].value, 1)
        self.assertEqual(self.ws["A1"].value, result_title(_DATA_DATE))
        self.assertEqual(self.ws.max_row, 35)
        self.assertEqual(self.ws.max_column, 14)

    def test_scheme_column_blank_and_no_conditional_color(self):
        for row in range(4, 36):
            self.assertIsNone(self.ws.cell(row, 12).value)
            for col in range(2, 15):
                cell = self.ws.cell(row, col)
                self.assertIn(cell.fill.fill_type, (None, "none"))

    def test_result_validation(self):
        self.assertEqual(validate_result_workbook(self.output, _DATA_DATE), [])
        self.assertTrue(validate_result_workbook(self.output, _CUR_DATE))

    def test_clear_scene_outputs_removes_generated(self):
        with _temp_dir() as folder:
            for name in (mix_raw_file_name(_DATA_DATE), should_raw_file_name(_DATA_DATE)):
                shutil.copyfile(
                    str(_REF_MIX_RAW if name.startswith("混合") else _REF_SHOULD_RAW),
                    os.path.join(folder, name),
                )
            Path(folder, "ready.flag").write_text("x", encoding="utf-8")
            clear_scene_outputs(folder, _DATA_DATE)
            self.assertEqual(os.listdir(folder), [])


class TestCurrentRecordedData(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._tmp_ctx = _temp_dir()
        cls.folder = cls._tmp_ctx.__enter__()
        cls.day_dir = scene_day_dir(cls.folder, _CUR_DATE)
        os.makedirs(cls.day_dir, exist_ok=True)
        shutil.copyfile(
            str(_DOWNLOADED_MIX_RAW), mix_raw_path(cls.day_dir, _CUR_DATE)
        )
        shutil.copyfile(
            str(_DOWNLOADED_SHOULD_RAW),
            should_raw_path(cls.day_dir, _CUR_DATE),
        )
        cls.mix = read_mix_table(mix_raw_path(cls.day_dir, _CUR_DATE))
        cls.should = read_should_table(
            should_raw_path(cls.day_dir, _CUR_DATE)
        )
        cls.result = compute_result(cls.mix, cls.should)
        cls.output = build_result_workbook(cls.day_dir, _CUR_DATE)
        cls.wb = openpyxl.load_workbook(cls.output, data_only=False)
        cls.ws = cls.wb.active

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()
        cls._tmp_ctx.__exit__(None, None, None)

    def test_current_data_values(self):
        self.assertEqual(self.mix.total.total_post, 1035147914.0)
        self.assertAlmostEqual(self.mix.total.mix_rate, 0.7943)
        self.assertEqual(self.should.total.should_volume, 899222373.0)
        self.assertAlmostEqual(self.should.total.rate, 0.9271)
        self.assertAlmostEqual(
            self.result.national.mix_assess,
            round(
                sum(i.mix_assess for i in self.result.provinces), 1
            ),
        )
        self.assertEqual(self.ws["A1"].value, result_title(_CUR_DATE))
        self.assertEqual(
            self.ws["A5"].value, self.result.provinces[0].name
        )
        self.assertEqual(validate_result_workbook(self.output, _CUR_DATE), [])

    def test_current_data_handler_mail_and_files(self):
        handler = Gn95Handler(
            data_date=_CUR_DATE,
            recipients=["x@example.com"],
            work_dir=self.folder,
        )
        self.assertTrue(handler.is_download_complete(_CUR_DATE))
        self.assertEqual(
            handler._mail_title(_CUR_DATE),
            "【混合收寄和集包完成情况通报和考核 2026-12-23】",
        )
        attachments = handler._mail_attachments(self.day_dir, _CUR_DATE)
        self.assertEqual(
            [os.path.basename(p) for p in attachments],
            [
                mix_raw_file_name(_CUR_DATE),
                should_raw_file_name(_CUR_DATE),
                result_file_name(_CUR_DATE),
            ],
        )
        body = handler._mail_body(_CUR_DATE)
        self.assertIn(result_file_name(_CUR_DATE), body)
        self.assertIn(mix_raw_file_name(_CUR_DATE), body)
        self.assertIn(should_raw_file_name(_CUR_DATE), body)
        self.assertEqual(handler.process_result, {"output_path": None, "messages": {}})


class TestShouldRewardFeedback1224(unittest.TestCase):
    """2026-12-24 客户反馈：应集必集奖励应按超目标业务量占比分配。"""

    def test_guangdong_reward_matches_customer_feedback(self):
        # 用客户反馈中的 12-24 原始数据重算（旧参考结果里的 N 列为错误口径）。
        mix = read_mix_table(str(_FEEDBACK_MIX_RAW))
        should = read_should_table(str(_FEEDBACK_SHOULD_RAW))
        result = compute_result(mix, should)
        self.assertAlmostEqual(result.national.should_assess, 614.1)

        gd_row = should.provinces["广东"]
        self.assertEqual(gd_row.should_volume, 125289535.0)
        self.assertEqual(gd_row.done_volume, 121996759.0)
        gd = next(
            item for item in result.provinces if item.name == "广东"
        )
        self.assertAlmostEqual(gd.should_rate, 0.9737)
        self.assertEqual(gd.should_target, 0.96)
        self.assertEqual(gd.should_assess, 0.0)
        surplus = gd_row.done_volume - gd_row.should_volume * 0.96
        self.assertAlmostEqual(surplus, 1718805.4)

        eligible = [
            item
            for item in result.provinces
            if item.should_assess == 0.0
        ]
        self.assertEqual(
            {item.name for item in eligible},
            {"北京", "江苏", "安徽", "广东", "陕西"},
        )
        total_surplus = sum(
            should.provinces[item.name].done_volume
            - should.provinces[item.name].should_volume
            * item.should_target
            for item in eligible
        )
        self.assertAlmostEqual(total_surplus, 2763237.5, places=5)
        share = surplus / total_surplus
        self.assertAlmostEqual(share, 0.6220259388, places=8)
        self.assertAlmostEqual(
            gd.should_reward,
            result.national.should_assess * 0.5 * share,
            places=8,
        )
        self.assertAlmostEqual(gd.should_reward, 190.9930645, places=4)
        # 旧口径 87.85 是错误的，不能再出现
        self.assertGreater(gd.should_reward, 150)
        self.assertAlmostEqual(
            sum(item.should_reward or 0 for item in eligible),
            result.national.should_assess / 2.0,
            places=8,
        )

    def test_feedback_raw_data_keeps_mixed_rewards_and_other_columns(self):
        mix = read_mix_table(str(_FEEDBACK_MIX_RAW))
        should = read_should_table(str(_FEEDBACK_SHOULD_RAW))
        result = compute_result(mix, should)
        ref_wb = openpyxl.load_workbook(_FEEDBACK_RESULT, data_only=True)
        ws = ref_wb.active
        try:
            for index, item in enumerate(result.provinces):
                row = 5 + index
                self.assertEqual(item.name, ws.cell(row, 1).value)
                self.assertAlmostEqual(
                    item.mix_rate, ws.cell(row, 2).value
                )
                self.assertAlmostEqual(
                    item.mix_assess, ws.cell(row, 5).value, places=8
                )
                self.assertAlmostEqual(
                    item.should_rate, ws.cell(row, 7).value
                )
                self.assertAlmostEqual(
                    item.should_assess, ws.cell(row, 10).value, places=8
                )
                ref_mix_reward = ws.cell(row, 13).value
                if ref_mix_reward is None:
                    self.assertIsNone(item.mix_reward)
                else:
                    self.assertAlmostEqual(
                        item.mix_reward, ref_mix_reward, places=8
                    )
        finally:
            ref_wb.close()

    def test_built_workbook_writes_corrected_should_reward(self):
        with _temp_dir() as folder:
            day_dir = scene_day_dir(folder, _FEEDBACK_DATE)
            os.makedirs(day_dir, exist_ok=True)
            shutil.copyfile(
                str(_FEEDBACK_MIX_RAW),
                mix_raw_path(day_dir, _FEEDBACK_DATE),
            )
            shutil.copyfile(
                str(_FEEDBACK_SHOULD_RAW),
                should_raw_path(day_dir, _FEEDBACK_DATE),
            )
            output = build_result_workbook(day_dir, _FEEDBACK_DATE)
            wb = openpyxl.load_workbook(output, data_only=False)
            try:
                ws = wb.active
                row = next(
                    r
                    for r in range(4, 36)
                    if ws.cell(r, 1).value == "广东"
                )
                self.assertAlmostEqual(
                    ws.cell(row, 14).value, 190.9930645, places=4
                )
            finally:
                wb.close()


class TestIgnoreWarningMail(unittest.TestCase):
    def test_failure_returns_outcome_and_sends_no_warning_mail(self):
        with _temp_dir() as base:
            work_dir = os.path.join(base, "GN-95")
            config = IntranetConfig(
                work_dir=work_dir,
                root_dir=base,
                data_dates=("2026-12-23",),
                target_emails=("x@example.com",),
                send_mail=True,
            )
            with patch(
                "sudi_rpa.scenarios.gn_95._intranet.ensure_logged_in",
                side_effect=RuntimeError("登录信息缺少用户编号"),
            ) as login_mock, patch(
                "sudi_rpa.platforms.xinyidai.handler_base.notify"
            ) as notify_mock:
                outcomes = run_intranet(config)
            self.assertEqual(len(outcomes), 1)
            self.assertFalse(outcomes[0].get("ok"))
            self.assertEqual(outcomes[0].get("code"), "platform_error")
            self.assertEqual(outcomes[0].get("start_date"), "2026-12-23")
            self.assertEqual(outcomes[0].get("end_date"), "2026-12-23")
            login_mock.assert_called_once()
            notify_mock.assert_not_called()


if __name__ == "__main__":
    unittest.main()
