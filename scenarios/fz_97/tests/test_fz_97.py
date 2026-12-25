# -*- coding: utf-8 -*-
"""FZ-97 单测：日期 / 12 张表定义 / 落盘规划 / 发信 / 录制参数 / 导出流程（假 webClient）。"""
from __future__ import annotations

import base64
import datetime as dt
import io
import json
import os
import re
import tempfile
import unittest
import urllib.parse
from unittest import mock

import openpyxl

import sudi_rpa.scenarios.fz_97 as fz97
from sudi_rpa.errors import LoginError
from sudi_rpa.scenarios.fz_97._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.fz_97._disk import (
    complete_periods_on_disk,
    existing_report_path,
    is_mail_done,
    latest_complete_period,
    load_pipeline_from_disk,
    mail_done_groups,
    mark_mail_done,
    missing_report_specs,
    plan_auto_backfill_periods,
    plan_intranet_periods,
    plan_mail_periods,
    reports_complete,
)
from sudi_rpa.scenarios.fz_97._page import (
    JS_CLEAR_SLOT,
    JS_NET_STATUS,
    JS_PICK_LOGIN_SESSION,
    JS_POLL_SLOT,
    filter_fields,
    report_page_url,
    validate_report_bytes,
)
from sudi_rpa.scenarios.fz_97._reports import (
    MAIL_GROUPS,
    REPORTS,
    REPORTS_BY_KEY,
    mail_attachment_names,
    mail_subject,
    report_filename,
)


def _touch_period(
    work_dir: str,
    start: str,
    end: str,
    keys: tuple[str, ...] | None = None,
) -> str:
    folder = os.path.join(work_dir, "%s_%s" % (start, end))
    os.makedirs(folder, exist_ok=True)
    for spec in REPORTS:
        if keys is not None and spec.key not in keys:
            continue
        with open(os.path.join(folder, report_filename(spec, start, end)), "wb") as fh:
            fh.write(b"PK\x03\x04stub")
    return folder


def _xlsx_bytes(start: str, end: str, title: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "开始时间：%s, 结束时间：%s" % (start, end)
    ws["A2"] = title
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_config(tmp: str, **kwargs) -> IntranetConfig:
    base = dict(
        work_dir=os.path.join(tmp, "FZ-97"),
        base_url="http://example.invalid",
        user_id="u",
        password="p",
        mail={"address": "s@example.com", "password": "x"},
        target_emails=("target@example.com",),
        start_date="2026-12-14",
        end_date="2026-12-20",
        send_mail=True,
        entry="intranet",
    )
    base.update(kwargs)
    return IntranetConfig(**base)


# ============================================================================
class TestDatesAndNaming(unittest.TestCase):
    def test_weekly_window_is_previous_calendar_week(self):
        # 需求：每周一跑 T-7~T-1；不指定日期时固定 -1w1~-1w7（上周一~上周日）。
        expected = ("2026-12-14", "2026-12-20")
        # 2026-12-21（周一）~ 12-27（周日）这一周内任何一天运行，都是上一自然周
        for day in range(21, 28):
            self.assertEqual(
                fz97.calc_window(dt.date(2026, 12, day)), expected, day
            )
        # 下一个周一才切到新的一周
        self.assertEqual(
            fz97.calc_window(dt.date(2026, 12, 28)),
            ("2026-12-21", "2026-12-27"),
        )
        # 跨年周：2026-12-28 ~ 2027-01-03
        self.assertEqual(
            fz97.calc_window(dt.date(2027, 1, 3)),
            ("2026-12-21", "2026-12-27"),
        )
        self.assertEqual(
            fz97.calc_window(dt.date(2027, 1, 4)),
            ("2026-12-28", "2027-01-03"),
        )

    def test_implied_run_date(self):
        self.assertEqual(
            fz97.implied_run_date("2026-12-14", "2026-12-20"),
            dt.date(2026, 12, 21),
        )

    def test_period_tag(self):
        self.assertEqual(fz97.period_tag("2026-12-14", "2026-12-20"), "20261214-1220")
        self.assertEqual(fz97.period_tag("2026-12-28", "2027-01-03"), "20261228-0103")
        self.assertEqual(fz97.period_tag("2026-01-26", "2026-02-01"), "20260126-0201")

    def test_filenames_follow_requirement(self):
        start, end = "2026-12-14", "2026-12-20"
        names = [report_filename(s, start, end) for s in REPORTS]
        self.assertEqual(
            names,
            [
                "投诉量率20261214-1220.xls",
                "投诉分类20261214-1220.xls",
                "投诉环节20261214-1220.xls",
                "处理机构前十20261214-1220.xls",
                "收寄机构前十20261214-1220.xls",
                "投递机构前十20261214-1220.xls",
                "特快时限投诉量率20261214-1220.xls",
                "特快时限投诉环节20261214-1220.xls",
                "特快时限处理机构前十20261214-1220.xls",
                "特快时限收寄机构前十20261214-1220.xls",
                "特快时限投递机构前十20261214-1220.xls",
                "特快时限运输机构前十20261214-1220.xls",
            ],
        )

    def test_mail_subjects_and_attachments(self):
        start, end = "2026-12-14", "2026-12-20"
        self.assertEqual(
            mail_subject("1", start, end),
            "服务质量部每周RPA取数- 20261214-1220",
        )
        self.assertEqual(
            mail_subject("2", start, end),
            "服务质量部每周RPA取数（时限）- 20261214-1220",
        )
        self.assertEqual(len(mail_attachment_names("1", start, end)), 6)
        self.assertEqual(len(mail_attachment_names("2", start, end)), 6)
        self.assertTrue(mail_attachment_names("1", start, end)[0].startswith("投诉量率"))
        self.assertTrue(
            mail_attachment_names("2", start, end)[0].startswith("特快时限投诉量率")
        )


class TestReportSpecs(unittest.TestCase):
    def test_twelve_reports_groups_and_keys(self):
        self.assertEqual([s.key for s in REPORTS], [str(i) for i in range(1, 13)])
        self.assertEqual([s.key for s in MAIL_GROUPS[0].report_specs], list("123456"))
        self.assertEqual(
            [s.key for s in MAIL_GROUPS[1].report_specs],
            ["7", "8", "9", "10", "11", "12"],
        )
        self.assertTrue(all(s.group == 1 for s in REPORTS[:6]))
        self.assertTrue(all(s.group == 2 for s in REPORTS[6:]))

    def test_reportlets_and_titles(self):
        self.assertEqual(
            REPORTS_BY_KEY["1"].reportlet,
            "dutyreport/report_mail_duty_complain/report_mail_duty_comp_prov.cpt",
        )
        self.assertEqual(
            REPORTS_BY_KEY["2"].reportlet,
            "dutyreport/report_duty_cause_point/report_duty_cause_points_classify.cpt",
        )
        self.assertIn("report_duty_leg_prov.cpt", REPORTS_BY_KEY["3"].reportlet)
        self.assertIn("report_duty_dept_rank.cpt", REPORTS_BY_KEY["4"].reportlet)
        self.assertEqual(REPORTS_BY_KEY["1"].sheet_title, "客户投诉情况表")
        self.assertEqual(REPORTS_BY_KEY["2"].sheet_title, "客户投诉分类表")
        self.assertEqual(REPORTS_BY_KEY["3"].sheet_title, "投诉环节细分表")
        self.assertEqual(REPORTS_BY_KEY["4"].sheet_title, "生产机构排名表")
        # 表7/8 与表1/3 同 reportlet，表9-12 与表4-6 同 reportlet
        self.assertEqual(REPORTS_BY_KEY["7"].reportlet, REPORTS_BY_KEY["1"].reportlet)
        self.assertEqual(REPORTS_BY_KEY["8"].reportlet, REPORTS_BY_KEY["3"].reportlet)

    def test_group1_all_and_external(self):
        for spec in REPORTS[:6]:
            self.assertEqual(spec.appeal_type, "all")
            self.assertEqual(spec.dimension_second, "")
        self.assertEqual(REPORTS_BY_KEY["4"].duty_link, "CL_1")
        self.assertEqual(REPORTS_BY_KEY["5"].duty_link, "LS_1")
        self.assertEqual(REPORTS_BY_KEY["6"].duty_link, "TD_1")
        self.assertEqual(REPORTS_BY_KEY["1"].duty_link, "")
        self.assertEqual(REPORTS_BY_KEY["2"].duty_link, "")

    def test_group2_timelimit_and_express(self):
        for spec in REPORTS[6:]:
            self.assertEqual(spec.appeal_type, "timelimit")
            self.assertEqual(spec.dimension_second, "9")
        self.assertEqual(
            [REPORTS_BY_KEY[k].duty_link for k in ("9", "10", "11", "12")],
            ["CL_1", "LS_1", "TD_1", "YS_1"],
        )
        self.assertEqual(REPORTS_BY_KEY["7"].duty_link, "")
        self.assertEqual(REPORTS_BY_KEY["8"].duty_link, "")

    def test_ticket_from_external_codes(self):
        for spec in REPORTS:
            codes = re.findall(r"'(\d+)'", spec.ticket_from1)
            self.assertEqual(len(codes), 11, spec.key)
            self.assertEqual(
                set(codes),
                {"16", "17", "18", "21", "42", "46", "50", "51", "53", "54", "60"},
                spec.key,
            )

    def test_filter_fields_from_recording(self):
        fields1 = {f["name"]: f for f in filter_fields(REPORTS_BY_KEY["1"], "2026-12-14", "2026-12-20")}
        self.assertEqual(fields1["BEGIN_DATE"]["value"], "2026-12-14")
        self.assertEqual(fields1["END_DATE"]["value"], "2026-12-20")
        self.assertEqual(fields1["TICKET_FROM"]["value"], ["out_complain"])
        self.assertEqual(fields1["APPEAL_TYPE"]["value"], "all")
        self.assertEqual(fields1["DIMENSION_FIRST"]["value"], "1")
        self.assertEqual(fields1["DIMENSION_SECOND"]["value"], [])
        self.assertNotIn("DUTY_LINK", fields1)

        fields4 = {f["name"]: f for f in filter_fields(REPORTS_BY_KEY["4"], "2026-12-14", "2026-12-20")}
        self.assertEqual(fields4["DUTY_LINK"]["value"], ["CL_1"])
        self.assertEqual(fields4["APPEAL_TYPE"]["value"], "all")

        fields9 = {f["name"]: f for f in filter_fields(REPORTS_BY_KEY["9"], "2026-12-14", "2026-12-20")}
        self.assertEqual(fields9["APPEAL_TYPE"]["value"], "timelimit")
        self.assertEqual(fields9["DIMENSION_SECOND"]["value"], ["9"])
        self.assertEqual(fields9["DUTY_LINK"]["value"], ["CL_1"])

        fields12 = {f["name"]: f for f in filter_fields(REPORTS_BY_KEY["12"], "2026-12-14", "2026-12-20")}
        self.assertEqual(fields12["DUTY_LINK"]["value"], ["YS_1"])

    def test_report_page_url(self):
        url = report_page_url(
            "http://host:8012", REPORTS_BY_KEY["1"].reportlet, "E1", "tok-123"
        )
        self.assertTrue(url.startswith("http://host:8012/webroot/ReportServer?"))
        self.assertIn("reportlet=dutyreport/", url)
        self.assertIn("userId=E1", url)
        self.assertIn("auth_token=tok-123", url)


class TestDiskPlan(unittest.TestCase):
    def test_no_history_runs_only_current_window(self):
        with tempfile.TemporaryDirectory() as work:
            today = dt.date(2026, 12, 21)  # 周一
            self.assertEqual(
                plan_auto_backfill_periods(work, today=today),
                [("2026-12-14", "2026-12-20")],
            )
            # 非周一、无历史：也固定跑“上周一~上周日”（不是滚动 T-7~T-1）
            for day in (22, 24, 27):
                self.assertEqual(
                    plan_auto_backfill_periods(work, today=dt.date(2026, 12, day)),
                    [("2026-12-14", "2026-12-20")],
                    day,
                )
            # 2026-12-28 周一才需要 12-21~12-27
            self.assertEqual(
                plan_auto_backfill_periods(work, today=dt.date(2026, 12, 28)),
                [("2026-12-21", "2026-12-27")],
            )

    def test_after_success_same_week_nothing_to_do(self):
        with tempfile.TemporaryDirectory() as work:
            _touch_period(work, "2026-12-14", "2026-12-20")
            self.assertTrue(reports_complete(work, "2026-12-14", "2026-12-20"))
            self.assertEqual(
                complete_periods_on_disk(work), {("2026-12-14", "2026-12-20")}
            )
            # 同一自然周内的周二~周日仍是同一窗口，不该重复下载
            for day in (22, 23, 24, 25, 26, 27):
                self.assertEqual(
                    plan_auto_backfill_periods(work, today=dt.date(2026, 12, day)),
                    [],
                    day,
                )
            # 下周一才需要新窗口
            self.assertEqual(
                plan_auto_backfill_periods(work, today=dt.date(2026, 12, 28)),
                [("2026-12-21", "2026-12-27")],
            )

    def test_backfill_only_missing_mondays_in_lookback(self):
        with tempfile.TemporaryDirectory() as work:
            _touch_period(work, "2026-11-30", "2026-12-06")
            today = dt.date(2026, 12, 21)  # 周一；近窗 12-12..12-21
            self.assertEqual(
                plan_auto_backfill_periods(work, today=today),
                [("2026-12-07", "2026-12-13"), ("2026-12-14", "2026-12-20")],
            )

    def test_missing_one_table_is_not_complete(self):
        with tempfile.TemporaryDirectory() as work:
            _touch_period(work, "2026-12-14", "2026-12-20", keys=("1", "2"))
            self.assertFalse(reports_complete(work, "2026-12-14", "2026-12-20"))
            missing = [s.key for s in missing_report_specs(work, "2026-12-14", "2026-12-20")]
            self.assertEqual(len(missing), 10)
            self.assertNotIn("1", missing)
            self.assertEqual(
                plan_auto_backfill_periods(work, today=dt.date(2026, 12, 21)),
                [("2026-12-14", "2026-12-20")],
            )

    def test_xlsx_alias_is_accepted(self):
        with tempfile.TemporaryDirectory() as work:
            _touch_period(work, "2026-12-14", "2026-12-20")
            folder = os.path.join(work, "2026-12-14_2026-12-20")
            spec1 = REPORTS_BY_KEY["1"]
            old = os.path.join(folder, report_filename(spec1, "2026-12-14", "2026-12-20"))
            new = os.path.splitext(old)[0] + ".xlsx"
            os.replace(old, new)
            self.assertTrue(reports_complete(work, "2026-12-14", "2026-12-20"))
            self.assertEqual(existing_report_path(work, "2026-12-14", "2026-12-20", spec1), new)

    def test_mail_markers_incremental(self):
        with tempfile.TemporaryDirectory() as work:
            start, end = "2026-12-14", "2026-12-20"
            _touch_period(work, start, end)
            self.assertEqual(mail_done_groups(work, start, end), set())
            mark_mail_done(work, start, end, "1", subject="s1")
            self.assertEqual(mail_done_groups(work, start, end), {1})
            self.assertFalse(is_mail_done(work, start, end))
            self.assertEqual(plan_intranet_periods(work, today=dt.date(2026, 12, 22)), [(start, end)])
            self.assertEqual(plan_mail_periods(work, today=dt.date(2026, 12, 22)), [(start, end)])
            mark_mail_done(work, start, end, "2", subject="s2")
            self.assertTrue(is_mail_done(work, start, end))
            self.assertEqual(plan_intranet_periods(work, today=dt.date(2026, 12, 22)), [])
            self.assertEqual(plan_mail_periods(work, today=dt.date(2026, 12, 22)), [])
            # 记录在磁盘上（json）
            payload = json.loads(
                open(os.path.join(work, "%s_%s" % (start, end), ".mail_done.json"), encoding="utf-8").read()
            )
            self.assertEqual(set(payload["groups"]), {"1", "2"})
            self.assertEqual(payload["groups"]["1"]["subject"], "s1")

    def test_load_pipeline_and_latest(self):
        with tempfile.TemporaryDirectory() as work:
            self.assertIsNone(latest_complete_period(work))
            with self.assertRaises(FileNotFoundError):
                load_pipeline_from_disk(work)
            _touch_period(work, "2026-12-07", "2026-12-13")
            _touch_period(work, "2026-12-14", "2026-12-20")
            self.assertEqual(
                latest_complete_period(work), ("2026-12-14", "2026-12-20")
            )
            pipeline = load_pipeline_from_disk(work)
            self.assertTrue(pipeline["ok"])
            self.assertEqual(pipeline["start"], "2026-12-14")
            self.assertEqual(sorted(pipeline["results"], key=int), [str(i) for i in range(1, 13)])
            self.assertEqual(pipeline["missing"], [])
            # 缺表时 ok=False + missing 清单（不抛异常）
            os.remove(
                os.path.join(
                    work,
                    "2026-12-14_2026-12-20",
                    report_filename("3", "2026-12-14", "2026-12-20"),
                )
            )
            pipeline = load_pipeline_from_disk(
                work, date_range=("2026-12-14", "2026-12-20")
            )
            self.assertFalse(pipeline["ok"])
            self.assertEqual(pipeline["missing"], ["3"])
            # 未指定区间时只挑“完整”的最新区间，所以会回到上一个完整周
            self.assertEqual(
                load_pipeline_from_disk(work)["start"], "2026-12-07"
            )


class TestConfigAndRunner(unittest.TestCase):
    def test_config_for_entry(self):
        with tempfile.TemporaryDirectory() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "目标邮箱": ["target@example.com"],
                "发件邮箱": [{"address": "s@example.com", "password": "x"}],
                "登录信息": [{"平台地址": "", "用户编号": "u1", "用户密码": "p1"}],
                "start_date": "2026-12-14",
                "end_date": "2026-12-20",
            }
            cfg = config_for_entry("intranet", params)
            self.assertEqual(cfg.work_dir, os.path.join(tmp, "FZ-97"))
            self.assertEqual(cfg.target_emails, ("target@example.com",))
            self.assertEqual(cfg.user_id, "u1")
            self.assertEqual(cfg.password, "p1")
            self.assertEqual(cfg.base_url, fz97.DEFAULT_BASE_URL)
            self.assertTrue(cfg.send_mail)
            self.assertTrue(fz97.manual_date_range(cfg))
            self.assertEqual(fz97.resolve_date_range(cfg), ("2026-12-14", "2026-12-20"))
            cfg_report = config_for_entry("report", params)
            self.assertFalse(cfg_report.send_mail)

    def test_config_manual_pair_validation(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = IntranetConfig(work_dir=tmp, start_date="2026-12-14")
            with self.assertRaises(ValueError):
                fz97.manual_date_range(cfg)
            cfg = IntranetConfig(
                work_dir=tmp, start_date="2026-12-20", end_date="2026-12-14"
            )
            with self.assertRaises(ValueError):
                fz97.resolve_date_range(cfg)

    def test_unknown_entry(self):
        with self.assertRaises(ValueError):
            config_for_entry("nope", {})

    def test_step_codes_resolve(self):
        from sudi_rpa.runner import resolve_step_code

        self.assertEqual(resolve_step_code("FZ-97-1"), ("FZ-97", "intranet"))
        self.assertEqual(resolve_step_code("FZ-97-1-1"), ("FZ-97", "report"))
        self.assertEqual(resolve_step_code("FZ-97-1-2"), ("FZ-97", "mail"))
        self.assertEqual(resolve_step_code("FZ-97"), ("FZ-97", "intranet"))
        self.assertEqual(fz97.resolve_entry_nums(1), "intranet")
        self.assertEqual(fz97.resolve_entry_nums(1, 1), "report")
        self.assertEqual(fz97.resolve_entry_nums(1, 2), "mail")

    def test_plan_work_items_manual_and_no_history(self):
        with tempfile.TemporaryDirectory() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "目标邮箱": ["target@example.com"],
                "发件邮箱": [{"address": "s@example.com", "password": "x"}],
                "登录信息": [{"用户编号": "u", "用户密码": "p"}],
                "start_date": "2026-12-14",
                "end_date": "2026-12-20",
            }
            items = fz97.plan_work_items("intranet", params)
            self.assertEqual(items, [{"start_date": "2026-12-14", "end_date": "2026-12-20"}])
            self.assertEqual(fz97.plan_work_items("report", params), items)
            # 手工 mail 入口也会列出该区间
            self.assertEqual(fz97.plan_work_items("mail", params), items)

            params_no_date = dict(params)
            params_no_date["start_date"] = ""
            params_no_date["end_date"] = ""
            expected = fz97.calc_window(dt.date.today())
            self.assertEqual(
                fz97.plan_work_items("intranet", params_no_date),
                [{"start_date": expected[0], "end_date": expected[1]}],
            )


# ============================================================================
# 假 webClient：用内存里的 xlsx 模拟 FZ-97 录制页面（JS 契约级测试）
# ============================================================================
class FakeWebClient:
    def __init__(self, *, invalid_for: dict[str, str] | None = None):
        self.opened: list[str] = []
        self.current_reportlet = ""
        self.last_cfg: dict | None = None
        self.net = {"installed": True, "started": 0, "active": 0}
        self.slot: dict | None = None
        self.b64 = ""
        self.export_calls: list[str] = []
        self.fail_export_keys = dict(invalid_for or {})
        self.script_calls: list[str] = []

    def open(self, url: str) -> None:
        self.opened.append(url)
        query = urllib.parse.urlparse(url).query
        self.current_reportlet = urllib.parse.parse_qs(query).get("reportlet", [""])[0]
        self.slot = None
        self.net = {"installed": True, "started": 0, "active": 0}

    def _spec_from_cfg(self) -> tuple[object, str, str]:
        cfg = self.last_cfg or {}
        values = {f["name"]: f["value"] for f in cfg.get("fields", [])}
        start = values["BEGIN_DATE"]
        end = values["END_DATE"]
        for spec in REPORTS:
            if spec.reportlet != self.current_reportlet:
                continue
            if spec.appeal_type != values.get("APPEAL_TYPE"):
                continue
            second = list(values.get("DIMENSION_SECOND") or [])
            if second != ([spec.dimension_second] if spec.dimension_second else []):
                continue
            duty = list(values.get("DUTY_LINK") or [])
            if spec.duty_link:
                if duty != [spec.duty_link]:
                    continue
            elif duty:
                continue
            return spec, start, end
        raise AssertionError("无法根据参数识别表: %r" % (values,))

    def execute_script(self, script: str):
        self.script_calls.append(script[:80])
        if "localStorage.getItem('loginInfo')" in script:
            return json.dumps({"token": "tok", "userId": "U1"})
        if "getParamEl" in script and "pe.getWidgetByName" in script:
            return json.dumps(
                {
                    "ok": True,
                    "url": "http://example.invalid/webroot/ReportServer?reportlet="
                    + self.current_reportlet
                    + "&userId=U1",
                    "title": self.current_reportlet.rsplit("/", 1)[-1].replace(".cpt", ""),
                    "sid": "SID-TEST",
                    "winType": "self",
                }
            )
        if "var cfg = " in script and "cfg.fields" in script:
            marker = "var cfg = "
            a = script.index(marker) + len(marker)
            b = script.index(";\n    var fields = cfg.fields", a)
            self.last_cfg = json.loads(script[a:b])
            self.net = {"installed": True, "started": 1, "active": 0}
            return json.dumps(
                {
                    "ok": True,
                    "triggered": "parameterCommit",
                    "fields": [
                        {"name": f["name"], "ok": True, "value": f["value"]}
                        for f in self.last_cfg["fields"]
                    ],
                    "net": self.net,
                }
            )
        if script == JS_NET_STATUS:
            return json.dumps(self.net)
        if script == JS_PICK_LOGIN_SESSION:
            return json.dumps({"token": "tok", "userId": "U1"})
        if "window.top.__RPA97DL = {state:'pending'}" in script:
            spec, start, end = self._spec_from_cfg()
            self.export_calls.append(spec.key)
            if self.fail_export_keys.get(spec.key, 0) > 0:
                self.fail_export_keys[spec.key] -= 1
                raise RuntimeError("模拟导出失败")
            data = _xlsx_bytes(start, end, spec.sheet_title)
            self.b64 = base64.b64encode(data).decode("ascii")
            self.slot = {
                "state": "done",
                "bytes": len(data),
                "sid": "SID-TEST",
                "b64len": str(len(self.b64)),
            }
            return "started"
        if script == JS_POLL_SLOT:
            return json.dumps(self.slot or {})
        if "String(d.b64 || '').slice(" in script:
            m = re.search(r"\.slice\((\d+), \d+ \+ (\d+)\)", script)
            assert m, script
            off, ln = int(m.group(1)), int(m.group(2))
            return self.b64[off:off + ln]
        if script == JS_CLEAR_SLOT:
            return "OK"
        raise AssertionError("未知脚本: %r" % script[:120])


class TestRestoreQualityHome(unittest.TestCase):
    """任务结束回主页面：壳通用 logout 才能点到头像→退出登录。"""

    def test_restore_waits_for_avatar_and_menubar(self):
        from sudi_rpa.scenarios.fz_97 import _page

        class Wc:
            def __init__(self):
                self.opened = []
                self.calls = 0

            def open(self, url):
                self.opened.append(url)

            def execute_script(self, script):
                self.calls += 1
                return "YES" if self.calls >= 2 else "NO"

        wc = Wc()
        with mock.patch(
            "sudi_rpa.platforms.quality_platform.HOME_PAGE",
            "http://home.invalid/frameWork/#/login",
        ):
            ok = _page.restore_quality_home(
                wc, timeout_s=1, poll_interval=0.001, log=lambda *a, **k: None
            )
        self.assertTrue(ok)
        self.assertEqual(wc.opened, ["http://home.invalid/frameWork/#/login"])
        self.assertGreaterEqual(wc.calls, 2)

    def test_restore_failure_never_breaks_business_result(self):
        from sudi_rpa.scenarios.fz_97 import _page

        class Wc:
            def open(self, url):
                raise RuntimeError("navigation failed")

        self.assertFalse(
            _page.restore_quality_home(
                Wc(), timeout_s=0.1, poll_interval=0.001, log=lambda *a, **k: None
            )
        )


class TestValidateAndFakeExport(unittest.TestCase):
    def test_validate_real_sample(self):
        sample = os.path.join(
            os.path.dirname(__file__),
            "..", "..", "..", "source_documents", "8483-FZ97",
            "网络录制及下载文件", "表1.xlsx",
        )
        # 样例（在仓库里）存在时校验；缺失时跳过，不依赖需求资料目录
        if not os.path.isfile(sample):
            self.skipTest("需求样例不存在")
        data = open(sample, "rb").read()
        validate_report_bytes(data, REPORTS_BY_KEY["1"], "2026-12-16", "2026-12-22")
        with self.assertRaises(ValueError):
            validate_report_bytes(data, REPORTS_BY_KEY["1"], "2026-12-14", "2026-12-20")
        with self.assertRaises(ValueError):
            validate_report_bytes(data, REPORTS_BY_KEY["2"], "2026-12-16", "2026-12-22")
        with self.assertRaises(ValueError):
            validate_report_bytes(b"not-a-zip", REPORTS_BY_KEY["1"], "2026-12-16", "2026-12-22")

    def test_run_pipeline_with_fake_webclient(self):
        from sudi_rpa.scenarios.fz_97._page import run_pipeline

        wc = FakeWebClient()
        with tempfile.TemporaryDirectory() as work:
            start, end = "2026-12-14", "2026-12-20"
            result = run_pipeline(
                work,
                base_url="http://example.invalid",
                user_id="U1",
                date_range=(start, end),
                web_client=wc,
                wait_after_commit=0.01,
                retry_pause=0,
                query_quiet_s=0.01,
                query_poll_interval=0.005,
                log=lambda *a, **k: None,
            )
            self.assertTrue(result["ok"], result["errors"])
            self.assertEqual(len(result["results"]), 12)
            self.assertEqual(result["errors"], {})
            self.assertTrue(reports_complete(work, start, end))
            # 12 张都通过真实验证器（生成的是带标题和日期的真 xlsx）
            for spec in REPORTS:
                path = result["results"][spec.key]["path"]
                self.assertTrue(os.path.isfile(path), path)
                self.assertTrue(path.endswith(".xls"), path)
            # 同一 reportlet 连续的表复用页面：1(comp)、2(classify)、3(leg)、4(rank)、
            # 7(comp)、8(leg)、9(rank) → 共打开 7 次
            opened = [urllib.parse.unquote(u) for u in wc.opened]
            self.assertEqual(len(opened), 7, opened)
            self.assertIn("report_mail_duty_comp_prov", opened[0])
            self.assertIn("report_duty_cause_points_classify", opened[1])
            self.assertIn("report_duty_leg_prov", opened[2])
            self.assertIn("report_duty_dept_rank", opened[3])
            self.assertIn("report_mail_duty_comp_prov", opened[4])
            self.assertIn("report_duty_leg_prov", opened[5])
            self.assertIn("report_duty_dept_rank", opened[6])
            # 已有文件再跑：不触达页面
            wc2 = FakeWebClient()
            again = run_pipeline(
                work,
                base_url="http://example.invalid",
                user_id="U1",
                date_range=(start, end),
                web_client=wc2,
                wait_after_commit=0.01,
                retry_pause=0,
                query_quiet_s=0.01,
                query_poll_interval=0.005,
                log=lambda *a, **k: None,
            )
            self.assertTrue(again["ok"])
            self.assertEqual(wc2.opened, [])
            self.assertEqual(wc2.export_calls, [])

    def test_download_retries_three_times(self):
        from sudi_rpa.scenarios.fz_97._page import download_report

        wc = FakeWebClient(invalid_for={"1": 99})
        with tempfile.TemporaryDirectory() as folder:
            with self.assertRaises(RuntimeError) as ctx:
                download_report(
                    wc,
                    REPORTS_BY_KEY["1"],
                    "2026-12-14",
                    "2026-12-20",
                    folder,
                    base_url="http://example.invalid",
                    user_id="U1",
                    max_retry=3,
                    retry_pause=0,
                    wait_after_commit=0.01,
                    query_quiet_s=0.01,
                    query_poll_interval=0.005,
                    log=lambda *a, **k: None,
                )
            self.assertIn("连续 3 次", str(ctx.exception))
            self.assertEqual(wc.export_calls, ["1", "1", "1"])
            self.assertFalse(
                os.path.exists(os.path.join(folder, report_filename("1", "2026-12-14", "2026-12-20")))
            )

    def test_download_retry_then_success(self):
        from sudi_rpa.scenarios.fz_97._page import download_report

        wc = FakeWebClient(invalid_for={"1": 2})  # 前两次失败、第三次成功
        with tempfile.TemporaryDirectory() as folder:
            path = download_report(
                wc,
                REPORTS_BY_KEY["1"],
                "2026-12-14",
                "2026-12-20",
                folder,
                base_url="http://example.invalid",
                user_id="U1",
                max_retry=3,
                retry_pause=0,
                wait_after_commit=0.01,
                query_quiet_s=0.01,
                query_poll_interval=0.005,
                log=lambda *a, **k: None,
            )
            self.assertTrue(os.path.isfile(path))
            self.assertEqual(wc.export_calls, ["1", "1", "1"])


# ============================================================================
# 发信 / 端到端内网
# ============================================================================
class FakeMailClient:
    def __init__(self, *, fail_subjects: set[str] | None = None):
        self.sent: list[dict] = []
        self.fail_subjects = set(fail_subjects or ())

    def send(self, subject, body_text="", attachments=None, to=None, **kwargs):
        if subject in self.fail_subjects:
            raise RuntimeError("模拟 SMTP 失败: " + subject)
        self.sent.append(
            {
                "subject": subject,
                "body_text": body_text,
                "attachments": list(attachments or []),
                "to": list(to or []),
            }
        )
        return list(to or [])


class TestIntranetMailing(unittest.TestCase):
    def _write_all(self, cfg, start, end):
        folder = _touch_period(
            cfg.work_dir, start, end, keys=tuple(s.key for s in REPORTS)
        )
        return folder

    def test_full_download_then_two_emails(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        mail = FakeMailClient()
        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp)
            start, end = cfg.start_date, cfg.end_date
            calls = []

            def fake_pipeline(work_dir, **kwargs):
                calls.append(kwargs)
                self._write_all(cfg, start, end)
                return {
                    "ok": True,
                    "start": start,
                    "end": end,
                    "results": {s.key: {} for s in REPORTS},
                    "errors": {},
                    "work_dir": cfg.work_dir,
                    "period_dir": os.path.join(cfg.work_dir, start + "_" + end),
                }

            with mock.patch.object(_intranet, "reports_run_pipeline", fake_pipeline), mock.patch.object(
                _intranet, "make_mail_client", return_value=mail
            ), mock.patch.object(_intranet, "ensure_logged_in") as login, mock.patch.object(
                _intranet, "restore_quality_home"
            ) as restore:
                outcomes = fz97.run_intranet(cfg)
            self.assertEqual(len(outcomes), 1)
            o = outcomes[0]
            self.assertTrue(o["ok"], o)
            self.assertEqual(o["code"], "success")
            self.assertEqual(o["ferry_count"], 2)
            self.assertEqual(o["ferry_status"], "sent")
            self.assertEqual(o["start_date"], start)
            self.assertEqual(o["end_date"], end)
            subjects = json.loads(o["ferry_subjects_json"])
            self.assertEqual(
                subjects,
                [
                    "服务质量部每周RPA取数- 20261214-1220",
                    "服务质量部每周RPA取数（时限）- 20261214-1220",
                ],
            )
            self.assertEqual(len(mail.sent), 2)
            self.assertEqual(
                mail.sent[0]["subject"], "服务质量部每周RPA取数- 20261214-1220"
            )
            self.assertEqual(len(mail.sent[0]["attachments"]), 6)
            self.assertEqual(len(mail.sent[1]["attachments"]), 6)
            self.assertEqual(
                [os.path.basename(p) for p in mail.sent[0]["attachments"]],
                list(mail_attachment_names("1", start, end)),
            )
            self.assertEqual(
                [os.path.basename(p) for p in mail.sent[1]["attachments"]],
                list(mail_attachment_names("2", start, end)),
            )
            self.assertEqual(mail.sent[0]["to"], ["target@example.com"])
            self.assertEqual(mail.sent[1]["to"], ["target@example.com"])
            self.assertTrue(is_mail_done(cfg.work_dir, start, end))
            self.assertTrue(login.called)
            self.assertTrue(calls)
            # 取数用过浏览器登录 → 结束前必须回主页面，壳 logout 才能点头像退出
            restore.assert_called_once()

            # 第二次运行：全齐 → 不发信、不再下载、skipped
            mail2 = FakeMailClient()
            with mock.patch.object(_intranet, "reports_run_pipeline") as p2, mock.patch.object(
                _intranet, "make_mail_client", return_value=mail2
            ):
                outcomes2 = fz97.run_intranet(cfg)
            self.assertFalse(p2.called)
            self.assertEqual(mail2.sent, [])
            self.assertEqual(len(outcomes2), 1)
            self.assertTrue(outcomes2[0]["ok"])
            self.assertEqual(outcomes2[0]["ferry_count"], 0)
            self.assertEqual(outcomes2[0]["ferry_status"], "skipped")

    def test_only_missing_mail_group_is_sent(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp)
            start, end = cfg.start_date, cfg.end_date
            self._write_all(cfg, start, end)
            mark_mail_done(cfg.work_dir, start, end, "1", subject="s1")
            mail = FakeMailClient()
            with mock.patch.object(_intranet, "make_mail_client", return_value=mail), mock.patch.object(
                _intranet, "ensure_logged_in"
            ) as login, mock.patch.object(_intranet, "reports_run_pipeline") as pipe:
                outcomes = fz97.run_intranet(cfg)
            self.assertFalse(login.called)
            self.assertFalse(pipe.called)
            self.assertEqual(len(mail.sent), 1)
            self.assertEqual(mail.sent[0]["subject"], "服务质量部每周RPA取数（时限）- 20261214-1220")
            self.assertTrue(outcomes[0]["ok"])
            self.assertEqual(outcomes[0]["ferry_count"], 1)
            self.assertTrue(is_mail_done(cfg.work_dir, start, end))

    def test_download_failure_sends_no_mail_and_no_alarm(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp)
            start, end = cfg.start_date, cfg.end_date

            def fake_pipeline(work_dir, **kwargs):
                # 只成功 1/2，缺表（模拟单表三次重试后仍失败）
                _touch_period(cfg.work_dir, start, end, keys=("1", "2"))
                return {
                    "ok": False,
                    "start": start,
                    "end": end,
                    "results": {"1": {}, "2": {}},
                    "errors": {"3": "连续 3 次下载失败：timeout"},
                    "work_dir": cfg.work_dir,
                    "period_dir": os.path.join(cfg.work_dir, start + "_" + end),
                }

            with mock.patch.object(_intranet, "reports_run_pipeline", fake_pipeline), mock.patch.object(
                _intranet, "make_mail_client"
            ) as mail_factory, mock.patch.object(_intranet, "ensure_logged_in"), mock.patch.object(
                _intranet, "restore_quality_home"
            ):
                outcomes = fz97.run_intranet(cfg)
            self.assertFalse(mail_factory.called)  # 失败不发邮件、也不发预警邮件
            self.assertEqual(len(outcomes), 1)
            o = outcomes[0]
            self.assertFalse(o["ok"])
            self.assertEqual(o["code"], "platform_error")
            self.assertEqual(o["ferry_count"], 0)
            self.assertIn("3", o["errors_json"])
            self.assertFalse(is_mail_done(cfg.work_dir, start, end))

    def test_mail_failure_marker_and_partial_retry(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp)
            start, end = cfg.start_date, cfg.end_date
            self._write_all(cfg, start, end)
            fail_subject = "服务质量部每周RPA取数（时限）- 20261214-1220"
            mail = FakeMailClient(fail_subjects={fail_subject})
            with mock.patch.object(_intranet, "make_mail_client", return_value=mail):
                outcomes = fz97.run_intranet(cfg)
            o = outcomes[0]
            self.assertFalse(o["ok"])
            self.assertEqual(o["code"], "mail_error")
            self.assertEqual(o["ferry_count"], 1)
            self.assertEqual(o["ferry_status"], "failed")
            self.assertEqual(mail_done_groups(cfg.work_dir, start, end), {1})
            self.assertFalse(is_mail_done(cfg.work_dir, start, end))

            mail2 = FakeMailClient()
            with mock.patch.object(_intranet, "make_mail_client", return_value=mail2):
                outcomes2 = fz97.run_intranet(cfg)
            self.assertTrue(outcomes2[0]["ok"])
            self.assertEqual(outcomes2[0]["ferry_count"], 1)
            self.assertEqual(len(mail2.sent), 1)
            self.assertEqual(mail2.sent[0]["subject"], fail_subject)
            self.assertTrue(is_mail_done(cfg.work_dir, start, end))

    def test_login_error_propagates(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp)
            with mock.patch.object(
                _intranet, "quality_login", return_value=False
            ):
                with self.assertRaises(LoginError):
                    _intranet.ensure_logged_in(cfg)

    def test_compat_exports_old_core_fallbacks(self):
        from sudi_rpa.scenarios.fz_97 import _compat

        self.assertTrue(issubclass(_compat.LoginError, Exception))
        self.assertTrue(callable(_compat.quality_login))
        self.assertEqual(_compat.QUALITY_LOGIN_KIND, "quality_platform")
        self.assertTrue(str(_compat.quality_home_page()).startswith("http"))

    def test_shared_login_session_skips_login(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp, login_session={"by_login_kind": {"quality_platform": True}})
            with mock.patch.object(_intranet, "quality_login") as ql:
                _intranet.ensure_logged_in(cfg)
            self.assertFalse(ql.called)

    def test_login_success_marks_session_for_runner_logout(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            session = {"by_login_kind": {}}
            cfg = _make_config(tmp, login_session=session)
            with mock.patch.object(_intranet, "quality_login", return_value=True) as ql:
                _intranet.ensure_logged_in(cfg)
            self.assertTrue(ql.called)
            # runner.execute_step 会据此给出 login_kinds=["quality_platform"]，
            # 壳随后调 sudi_rpa.logout → quality_platform.logout（头像→退出登录）
            self.assertTrue(session["by_login_kind"]["quality_platform"])

    def test_run_report_manual_downloads_without_mail(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp, entry="report", send_mail=False)
            start, end = cfg.start_date, cfg.end_date

            def fake_pipeline(work_dir, **kwargs):
                _touch_period(cfg.work_dir, start, end)
                return {
                    "ok": True,
                    "start": start,
                    "end": end,
                    "results": {s.key: {} for s in REPORTS},
                    "errors": {},
                    "work_dir": cfg.work_dir,
                    "period_dir": os.path.join(cfg.work_dir, start + "_" + end),
                }

            with mock.patch.object(_intranet, "reports_run_pipeline", fake_pipeline), mock.patch.object(
                _intranet, "ensure_logged_in"
            ), mock.patch.object(_intranet, "restore_quality_home"), mock.patch.object(
                _intranet, "make_mail_client"
            ) as mail_factory:
                outcomes = fz97.run_report(cfg)
            self.assertEqual(len(outcomes), 1)
            self.assertTrue(outcomes[0]["ok"])
            self.assertEqual(outcomes[0]["ferry_count"], 0)
            self.assertFalse(mail_factory.called)

    def test_run_mail_only_and_skipped(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp, entry="mail", send_mail=True)
            start, end = cfg.start_date, cfg.end_date
            self._write_all(cfg, start, end)
            mail = FakeMailClient()
            with mock.patch.object(_intranet, "make_mail_client", return_value=mail):
                outcomes = fz97.run_mail(cfg)
            self.assertEqual(len(outcomes), 1)
            self.assertTrue(outcomes[0]["ok"])
            self.assertEqual(len(mail.sent), 2)
            mail2 = FakeMailClient()
            with mock.patch.object(_intranet, "make_mail_client", return_value=mail2):
                outcomes2 = fz97.run_mail(cfg)
            self.assertTrue(outcomes2[0]["ok"])
            self.assertEqual(outcomes2[0]["code"], "skipped")
            self.assertEqual(mail2.sent, [])

    def test_run_mail_no_data_is_config_error(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(
                tmp, entry="mail", start_date="", end_date="", send_mail=True
            )
            with mock.patch.object(_intranet, "make_mail_client") as mail_factory:
                outcomes = fz97.run_mail(cfg)
            self.assertFalse(mail_factory.called)
            self.assertFalse(outcomes[0]["ok"])
            self.assertEqual(outcomes[0]["code"], "config_error")

    def test_no_target_email_skips_mail_in_intranet(self):
        from sudi_rpa.scenarios.fz_97 import _intranet

        with tempfile.TemporaryDirectory() as tmp:
            cfg = _make_config(tmp, target_emails=(), send_mail=False)
            start, end = cfg.start_date, cfg.end_date
            self._write_all(cfg, start, end)
            with mock.patch.object(_intranet, "make_mail_client") as mail_factory:
                outcomes = fz97.run_intranet(cfg)
            self.assertTrue(outcomes[0]["ok"])
            self.assertEqual(outcomes[0]["ferry_status"], "skipped")
            self.assertFalse(mail_factory.called)


if __name__ == "__main__":
    unittest.main()
