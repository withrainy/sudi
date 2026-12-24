# -*- coding: utf-8 -*-
"""YG-98 日期、落盘、取数表单、结果工作簿、通报文字与预警忽略（离线，不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from unittest.mock import patch

import openpyxl

from sudi_rpa.scenarios.yg_98._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_98._const import (
    DEMAND,
    PROVINCES,
    SCENE_NAME,
    STEP_CODES,
    TABLE_KINDS,
    TABLE_T1,
    TABLE_T2,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_98._disk import (
    baseline_date,
    clear_scene_outputs,
    data_date_for_run,
    notice_path,
    plan_data_dates,
    previous_date,
    result_file_name,
    result_path,
    scene_day_dir,
    stats_date,
    table_file_name,
    table_path,
    table_query_date,
    table_query_range,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_98._export import (
    export_form,
    export_tables,
    result_form,
)
from sudi_rpa.scenarios.yg_98._handler import Yg98Handler
from sudi_rpa.scenarios.yg_98._intranet import run_intranet
from sudi_rpa.scenarios.yg_98._report import (
    build_notice,
    build_report,
    build_report_from_folder,
    build_result_workbook,
    compute_result_rows,
    default_template_path,
    read_notice_text,
    read_t1_table,
    read_t2_table,
    short_province,
    validate_raw_table,
    validate_result_workbook,
)

_DATE = "2026-12-24"  # 运行当日；对应最新录制数据 12-23（t-1）/12-22（t-2）
_SOURCE = os.path.abspath(
    os.path.join(
        os.path.dirname(__file__),
        "..",
        "..",
        "..",
        "source_documents",
        "8481-YG98",
    )
)
_DOWNLOAD_DIR = os.path.join(
    _SOURCE, "网络录制及下载文件", "10.4.188.1（去掉“其它”）"
)
_REF_RAW_DIR = os.path.join(
    _SOURCE, "需求及模板文件", "参考文档", "原始数据"
)
_REC_FILES = {
    TABLE_T1: os.path.join(_DOWNLOAD_DIR, "表1.xls"),
    TABLE_T2: os.path.join(_DOWNLOAD_DIR, "表2.xls"),
}
_REF_FILES = {
    TABLE_T1: os.path.join(
        _REF_RAW_DIR, "揽投生产机构投递勾挑平衡操作率明细表20261218_（t-1）.xls"
    ),
    TABLE_T2: os.path.join(
        _REF_RAW_DIR, "揽投生产机构投递勾挑平衡操作率明细表20261218_（t-2）.xls"
    ),
}
_REC_AVAILABLE = all(os.path.isfile(p) for p in _REC_FILES.values())
_REF_AVAILABLE = all(os.path.isfile(p) for p in _REF_FILES.values())


@contextmanager
def _temp_dir():
    """测试临时目录（直接 os.makedirs，避免 Windows 0700 目录 ACL 差异）。"""
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
    os.makedirs(base, exist_ok=True)
    path = os.path.join(base, uuid.uuid4().hex)
    os.makedirs(path)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


def _copy_tables(folder: str, data_date: str, sample_files) -> None:
    os.makedirs(folder, exist_ok=True)
    for kind, source in sample_files.items():
        shutil.copyfile(source, table_path(folder, data_date, kind))


class TestDatesAndPlan(unittest.TestCase):
    def test_constants_and_numeric_fallback(self):
        self.assertEqual(DEMAND, "YG-98")
        self.assertEqual(SCENE_NAME, "投递环节平衡合拢通报")
        self.assertEqual(STEP_CODES["YG-98"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertIsNone(resolve_entry_nums(0))

    def test_date_helpers(self):
        # 文件名/目录日期 = 当日日期；统计截止日 = 昨日（t-1）
        self.assertEqual(yyyymmdd("2026-12-18"), "20261218")
        self.assertEqual(
            data_date_for_run(dt.date(2026, 12, 18)), "2026-12-18"
        )
        self.assertEqual(stats_date("2026-12-18"), "2026-12-17")
        self.assertEqual(previous_date("2026-12-18"), "2026-12-17")
        self.assertEqual(baseline_date("2026-12-18"), "2026-12-16")
        self.assertEqual(stats_date("2026-01-01"), "2025-12-31")
        self.assertEqual(
            table_query_date("2026-12-18", TABLE_T1), "2026-12-17"
        )
        self.assertEqual(
            table_query_date("2026-12-18", TABLE_T2), "2026-12-16"
        )
        self.assertEqual(
            table_query_range("2026-12-18", TABLE_T2),
            ("2026-12-16", "2026-12-16"),
        )

    def test_file_names_follow_requirement(self):
        self.assertEqual(
            table_file_name("2026-12-18", TABLE_T1),
            "揽投生产机构投递勾挑平衡操作率明细表20261218_（t-1）.xls",
        )
        self.assertEqual(
            table_file_name("2026-12-18", TABLE_T2),
            "揽投生产机构投递勾挑平衡操作率明细表20261218_（t-2）.xls",
        )
        self.assertEqual(
            result_file_name("2026-12-18"),
            "揽投部平衡合拢情况统计_20261218.xlsx",
        )

    def test_plan_no_history_only_runs_latest_once(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)),
                ["2026-12-24"],
            )

    def test_plan_backfills_missing_days(self):
        with _temp_dir() as root:
            work_dir = os.path.join(root, "YG-98")
            for day in ("2026-12-20", "2026-12-21", "2026-12-22"):
                os.makedirs(os.path.join(work_dir, day))
                open(os.path.join(work_dir, day, "ready.flag"), "w").close()
            config = IntranetConfig(work_dir=work_dir, root_dir=root)
            planned = plan_data_dates(config, today=dt.date(2026, 12, 24))
            self.assertEqual(
                planned, ["2026-12-23", "2026-12-24"]
            )

    def test_manual_date_forces_sorted_unique(self):
        with _temp_dir() as root:
            config = config_for_entry(
                "intranet",
                {
                    "基础文件夹路径": root,
                    "数据日期": "2026-12-20, 2026-12-18,2026-12-20",
                },
            )
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)),
                ["2026-12-18", "2026-12-20"],
            )
            self.assertEqual(config.work_dir, os.path.join(root, "YG-98"))
            self.assertEqual(config.org_code, "00003500")

    def test_clear_scene_outputs(self):
        with _temp_dir() as root:
            folder = os.path.join(root, "2026-12-24")
            os.makedirs(folder)
            for name in (
                "ready.flag",
                "processed.flag",
                "downloaded.flag",
                "通报文字.txt",
                "揽投部平衡合拢情况统计_20261224.xlsx",
            ):
                with open(os.path.join(folder, name), "w") as fp:
                    fp.write("x")
            clear_scene_outputs(folder, _DATE)
            self.assertEqual(os.listdir(folder), [])


class TestForms(unittest.TestCase):
    def test_result_form_matches_har(self):
        form = result_form(_DATE, TABLE_T1)
        self.assertEqual(form["statisticsDateStart"], "20261223")
        self.assertEqual(form["statisticsDateEnd"], "20261223")
        self.assertEqual(form["tjrqStart"], "2026-12-23")
        self.assertEqual(form["tjrqEnd"], "2026-12-23")
        self.assertEqual(form["dateStart"], "2026-12-23")
        self.assertEqual(form["dateEnd"], "2026-12-23")
        self.assertEqual(form["monthdateStart"], "2026-11")
        self.assertEqual(form["monthdateEnd"], "2026-11")
        self.assertEqual(form["statisticsLevel"], "06")
        self.assertEqual(form["businessUnit"], "B")
        self.assertEqual(form["statisticsType"], "2")
        self.assertEqual(form["reportType"], "1")
        self.assertEqual(form["orgLevel"], "02")
        self.assertEqual(form["isListDrillDown"], "1")
        # 核心范围去掉「其他」：result 为重复字段 A/B/C/D，不含 E
        self.assertEqual(form["core"], ["A", "B", "C", "D"])
        self.assertNotIn("E", form["core"])

    def test_result_form_t2_uses_previous_day(self):
        form = result_form(_DATE, TABLE_T2)
        self.assertEqual(form["statisticsDateStart"], "20261222")
        self.assertEqual(form["tjrqStart"], "2026-12-22")
        self.assertEqual(form["dateStart"], "2026-12-22")

    def test_export_form_matches_result_page(self):
        form = export_form(_DATE, TABLE_T1)
        self.assertEqual(form["statisticsDateStart"], "20261223")
        self.assertEqual(form["statisticsDateEnd"], "20261223")
        self.assertEqual(form["tjrqStart"], "2026-12-23")
        self.assertEqual(form["tjrqEnd"], "2026-12-23")
        self.assertEqual(form["statisticsLevel"], "06")
        self.assertEqual(form["statisticsType"], "2")
        self.assertEqual(form["businessUnit"], "B")
        self.assertEqual(form["reportType"], "1")
        self.assertEqual(form["pageNo"], "1")
        self.assertEqual(form["isListDrillDown"], "1")
        self.assertEqual(form["isAll"], "2")
        self.assertEqual(form["core"], "A,B,C,D")
        self.assertNotIn("E", form["core"])
        self.assertEqual(form["provinceOrgCode"], "")
        self.assertEqual(form["cityOrgCode"], "")
        self.assertEqual(form["districtOrgCode"], "")
        self.assertEqual(form["code"], "")
        self.assertEqual(
            export_form(_DATE, TABLE_T2)["statisticsDateStart"], "20261222"
        )


@unittest.skipUnless(_REC_AVAILABLE, "缺少 source_documents 12/23 录制样例")
class TestRecordingSamples(unittest.TestCase):
    def test_raw_validation_and_counts(self):
        self.assertEqual(
            validate_raw_table(_REC_FILES[TABLE_T1], TABLE_T1, _DATE), []
        )
        self.assertEqual(
            validate_raw_table(_REC_FILES[TABLE_T2], TABLE_T2, _DATE), []
        )
        # 用错误的数据日校验应报统计日期不符
        reasons = validate_raw_table(
            _REC_FILES[TABLE_T1], TABLE_T1, "2026-12-23"
        )
        self.assertTrue(any("统计日期不符" in reason for reason in reasons))
        self.assertTrue(
            validate_raw_table(os.path.join(_DOWNLOAD_DIR, "不存在.xls"), TABLE_T1)
        )
        t1 = read_t1_table(_REC_FILES[TABLE_T1])
        t2 = read_t2_table(_REC_FILES[TABLE_T2])
        self.assertEqual(len(t1), 11932)
        self.assertEqual(len(t2), 11910)
        self.assertEqual(sum(1 for r in t1 if r.is_unqualified), 81)
        self.assertEqual(sum(1 for r in t2 if r.is_unqualified), 81)
        # 最新导出条件已去掉核心范围「其他」，原始表只剩 A/B/C/D 四类
        self.assertEqual(
            {r.core for r in t1},
            {"城市核心", "城市非核心", "辖县核心", "辖县非核心"},
        )
        self.assertNotIn("其他", {r.core for r in t1})
        self.assertEqual(short_province(t1[0].province), "北京")

    def test_compute_result_rows(self):
        t1 = read_t1_table(_REC_FILES[TABLE_T1])
        t2 = read_t2_table(_REC_FILES[TABLE_T2])
        rows = compute_result_rows(t1, t2)
        self.assertEqual(len(rows), 31)
        self.assertEqual(sum(r.production_count for r in rows), 11932)
        self.assertEqual(sum(r.unqualified_count for r in rows), 81)
        self.assertEqual(
            sum(r.previous_unqualified_count for r in rows), 81
        )
        self.assertEqual([r.unqualified_count for r in rows], sorted(
            (r.unqualified_count for r in rows), reverse=True
        ))
        self.assertEqual(rows[0].province, "浙江")
        self.assertEqual(rows[0].production_count, 1347)
        self.assertEqual(rows[0].unqualified_count, 12)
        self.assertEqual(rows[0].previous_unqualified_count, 12)
        self.assertEqual(rows[0].diff, 0)
        self.assertEqual(len({r.province for r in rows}), 31)
        self.assertEqual({r.province for r in rows}, {
            short_province(full) for full in PROVINCES
        })

    def test_notice_and_report_from_recording(self):
        with _temp_dir() as root:
            result = build_report(
                _DATE,
                t1_path=_REC_FILES[TABLE_T1],
                t2_path=_REC_FILES[TABLE_T2],
                output_path=os.path.join(root, result_file_name(_DATE)),
            )
            self.assertEqual(
                result.stats["total_current"],
                81,
            )
            self.assertEqual(result.stats["total_previous"], 81)
            self.assertEqual(result.stats["total_diff"], 0)
            self.assertIn("【揽投部平衡合拢操作】12月23日", result.part1)
            self.assertIn("环比昨日持平0个。", result.part1)
            self.assertTrue(result.part1.startswith("【揽投部平衡合拢操作】"))
            self.assertEqual(
                result.notice_text,
                result.part1 + result.part2 + result.part3 + result.part4,
            )
            self.assertIn(
                "浙江12个、广东10个、江苏6个、福建6个", result.part2
            )
            self.assertIn("广东东莞市4个", result.part3)
            self.assertIn("昨日100%落实平衡合拢", result.part4)
            self.assertEqual(
                validate_result_workbook(result.output_path, _DATE), []
            )
            self.assertEqual(
                result.output_path, os.path.join(root, result_file_name(_DATE))
            )

    def test_template_and_conditional_formats(self):
        self.assertTrue(os.path.isfile(default_template_path()))
        with _temp_dir() as root:
            output = os.path.join(root, result_file_name(_DATE))
            build_report(
                _DATE,
                t1_path=_REC_FILES[TABLE_T1],
                t2_path=_REC_FILES[TABLE_T2],
                output_path=output,
            )
            wb = openpyxl.load_workbook(output, data_only=False)
            try:
                ws = wb.worksheets[0]
                self.assertEqual(
                    ws.cell(1, 1).value, "揽投部平衡合拢情况统计-12月23日"
                )
                self.assertEqual(
                    [ws.cell(2, col).value for col in range(1, 7)],
                    [
                        "序号",
                        "省份",
                        "生产机构数",
                        "不合格生产机构数",
                        "环比(个)",
                        "未平衡合拢机构占比",
                    ],
                )
                self.assertEqual(ws.cell(4, 1).value, "全国")
                self.assertEqual(ws.cell(4, 3).value, 11932)
                self.assertEqual(ws.cell(4, 4).value, 81)
                self.assertEqual(ws.cell(4, 5).value, 0)
                self.assertEqual(ws.cell(4, 6).value, "=D4/C4")
                self.assertEqual(ws.cell(5, 2).value, "浙江")
                self.assertEqual(ws.cell(5, 6).value, "=D5/C5")
                self.assertEqual(ws.cell(35, 6).value, "=D35/C35")
                self.assertEqual(ws.cell(35, 1).value, 31)
                # 条件格式保留：D>4 红、D<4 绿；E>0 红、E<0 绿；
                # F>0 红、F=0 绿（全国行不在范围内）
                rules = {
                    str(cf.sqref): {
                        (rule.operator, tuple(rule.formula))
                        for rule in cf.rules
                    }
                    for cf in ws.conditional_formatting
                }
                self.assertIn(("greaterThan", ("4",)), rules["D5:D35"])
                self.assertIn(("lessThan", ("4",)), rules["D5:D35"])
                self.assertIn(("greaterThan", ("0",)), rules["E5:E35"])
                self.assertIn(("lessThan", ("0",)), rules["E5:E35"])
                self.assertIn(("greaterThan", ("0",)), rules["F5:F35"])
                self.assertIn(("equal", ("0",)), rules["F5:F35"])
                self.assertEqual(ws.cell(5, 6).number_format, "0.0%")
            finally:
                wb.close()

    def test_build_report_from_folder(self):
        with _temp_dir() as work_dir:
            day_dir = scene_day_dir(work_dir, _DATE)
            _copy_tables(day_dir, _DATE, _REC_FILES)
            self.assertTrue(tables_complete(day_dir, _DATE))
            output = build_result_workbook(day_dir, _DATE)
            self.assertEqual(output, result_path(day_dir, _DATE))
            self.assertTrue(os.path.isfile(output))
            result = build_report_from_folder(day_dir, _DATE)
            self.assertEqual(
                result.stats["unqualified_total"], 81
            )
            self.assertTrue(os.path.isfile(notice_path(day_dir)) is False)

    def test_build_notice_from_mapping(self):
        text = build_notice(
            _DATE,
            {
                "表1": _REC_FILES[TABLE_T1],
                "表2": _REC_FILES[TABLE_T2],
            },
        )
        self.assertTrue(text.startswith("【揽投部平衡合拢操作】12月23日"))
        self.assertIn("重点问题省份：", text)
        self.assertNotIn("预警", text)


@unittest.skipUnless(_REF_AVAILABLE, "缺少 source_documents 参考原始数据")
class TestReferenceSamples(unittest.TestCase):
    def test_reference_t1_and_range_t2(self):
        self.assertEqual(
            validate_raw_table(_REF_FILES[TABLE_T1], TABLE_T1, "2026-12-18"),
            [],
        )
        # 样例 t-2 为 t-2 至 t-1 两日区间，校验应兼容
        self.assertEqual(
            validate_raw_table(_REF_FILES[TABLE_T2], TABLE_T2, "2026-12-18"),
            [],
        )
        t1 = read_t1_table(_REF_FILES[TABLE_T1])
        self.assertEqual(len(t1), 11951)
        self.assertEqual(sum(1 for r in t1 if r.is_unqualified), 66)
        with _temp_dir() as root:
            result = build_report(
                "2026-12-18",
                t1_path=_REF_FILES[TABLE_T1],
                t2_path=_REF_FILES[TABLE_T2],
                output_path=os.path.join(root, result_file_name("2026-12-18")),
            )
            self.assertEqual(result.stats["total_current"], 66)
            self.assertEqual(result.stats["t2_is_range"], True)
            self.assertTrue(result.notice_text.startswith(
                "【揽投部平衡合拢操作】12月17日"
            ))
            self.assertIn(
                "广东8个、浙江7个、福建5个、湖南5个、内蒙古4个",
                result.part2,
            )
            # 与参考《通报文字.docx》一致：前 4 个连续两天未落实机构
            self.assertIn(
                "吉林省辽源市第一直投中心、浙江省临海市沿江镇水洋揽投部、"
                "福建省晋江市英林揽投部、广东省东莞市虎门小捷窖揽投部等。",
                result.part4,
            )
            self.assertIn(
                "天津、黑龙江、江苏、海南、西藏、宁夏昨日100%落实平衡合拢",
                result.part4,
            )
            self.assertIn("广东、浙江、福建、湖南、内蒙古等省不平衡机构较多", result.part4)
            self.assertEqual(
                validate_result_workbook(result.output_path, "2026-12-18"), []
            )


@unittest.skipUnless(_REC_AVAILABLE, "缺少 source_documents 12/23 录制样例")
class TestHandlerMail(unittest.TestCase):
    def test_process_writes_result_notice_and_mail_parts(self):
        with _temp_dir() as work_dir:
            day_dir = scene_day_dir(work_dir, _DATE)
            _copy_tables(day_dir, _DATE, _REC_FILES)
            handler = Yg98Handler(
                data_date=_DATE,
                recipients=["x@example.com"],
                work_dir=work_dir,
            )
            self.assertTrue(handler.is_download_complete(_DATE))
            self.assertTrue(tables_complete(day_dir, _DATE))
            self.assertEqual(handler.download(), "skipped")
            proc = handler.process(_DATE)
            output = result_path(day_dir, _DATE)
            self.assertEqual(proc["output_path"], output)
            self.assertTrue(os.path.isfile(output))
            self.assertTrue(os.path.isfile(notice_path(day_dir)))
            self.assertIn("notice_text", proc["messages"])
            body = handler._mail_body(_DATE)
            self.assertEqual(body, proc["messages"]["notice_text"])
            self.assertEqual(read_notice_text(notice_path(day_dir)), body)
            self.assertEqual(
                handler._mail_title(_DATE),
                "运营管理部—投递环节平衡合拢通报（2026年12月23日）",
            )
            attachments = handler._mail_attachments(day_dir, _DATE)
            self.assertEqual(
                [os.path.basename(path) for path in attachments],
                [result_file_name(_DATE)]
                + [table_file_name(_DATE, kind) for kind in TABLE_KINDS],
            )
            # 第二个 handler 模拟 processed.flag 已存在后补发邮件：仍能回读正文。
            resend = Yg98Handler(
                data_date=_DATE,
                recipients=["x@example.com"],
                work_dir=work_dir,
            )
            self.assertEqual(resend._mail_body(_DATE), body)
            self.assertIsNone(resend.process_result["output_path"])


class TestIgnoreWarningMail(unittest.TestCase):
    def test_failure_returns_outcome_and_sends_no_warning_mail(self):
        with _temp_dir() as base:
            work_dir = os.path.join(base, "YG-98")
            config = IntranetConfig(
                work_dir=work_dir,
                root_dir=base,
                data_dates=(_DATE,),
                target_emails=("x@example.com",),
                send_mail=True,
            )
            with patch(
                "sudi_rpa.scenarios.yg_98._intranet.ensure_logged_in",
                side_effect=RuntimeError("登录信息缺少用户编号"),
            ) as login_mock, patch(
                "sudi_rpa.platforms.xinyidai.handler_base.notify"
            ) as notify_mock:
                outcomes = run_intranet(config)
            self.assertEqual(len(outcomes), 1)
            self.assertFalse(outcomes[0].get("ok"))
            self.assertEqual(outcomes[0].get("code"), "platform_error")
            self.assertEqual(outcomes[0].get("start_date"), _DATE)
            self.assertEqual(outcomes[0].get("end_date"), _DATE)
            self.assertNotIn("alert_status", outcomes[0])
            login_mock.assert_called_once()
            notify_mock.assert_not_called()

    def test_single_table_download_retries_three_times(self):
        from sudi_rpa.scenarios.yg_98 import _export

        with _temp_dir() as base:
            with patch.object(
                _export, "_export_once", side_effect=RuntimeError("下载异常")
            ) as export_mock, patch.object(
                _export, "RETRY_PAUSE_SEC", 0
            ):
                with self.assertRaises(RuntimeError):
                    _export._download_with_retry(_DATE, TABLE_T1, base)
            self.assertEqual(export_mock.call_count, 3)
            self.assertEqual(
                os.listdir(base), []
            )

    def test_export_tables_skips_existing_valid_tables(self):
        with _temp_dir() as base:
            folder = os.path.join(base, "day")
            _copy_tables(folder, _DATE, _REC_FILES)
            with patch(
                "sudi_rpa.scenarios.yg_98._export._open_list_page"
            ) as open_mock:
                paths = export_tables(_DATE, folder)
            open_mock.assert_not_called()
            self.assertEqual(
                [os.path.basename(path) for path in paths],
                [table_file_name(_DATE, kind) for kind in TABLE_KINDS],
            )
