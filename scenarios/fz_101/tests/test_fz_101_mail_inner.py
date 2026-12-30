# -*- coding: utf-8 -*-
"""FZ-101 发邮件、内网模板/合并、邮箱收件、最终摆渡测试。"""
from __future__ import annotations

import io
import json
import os
import shutil
import tempfile
import types
import unittest
import uuid
import zipfile
from unittest import mock

import openpyxl

from sudi_rpa.scenarios.fz_101 import _ferry, _intranet, _platform
from sudi_rpa.scenarios.fz_101._config import (
    ExtranetConfig,
    IntranetConfig,
    config_for_entry,
)
from sudi_rpa.scenarios.fz_101._const import (
    FERRY_KEY,
    FEISHU_MESSAGE,
    TABLE1_OUTPUT_HEADERS,
    TABLE2_OUTPUT_HEADERS,
)
from sudi_rpa.scenarios.fz_101._disk import (
    date_dir,
    ferry_done_path,
    input_dir,
    intranet_mail_done_path,
    result1_name,
    result2_name,
)
from sudi_rpa.scenarios.fz_101._extranet_mail import (
    mail_subject,
    send_results_mail,
)
from sudi_rpa.scenarios.fz_101._feishu import FeishuClient
from sudi_rpa.scenarios.fz_101._ferry import ferry_feishu, run_ferry
from sudi_rpa.scenarios.fz_101._platform import (
    JS_OP_CLEAR,
    JS_OP_DOWNLOAD,
    JS_OP_LIST_TASKS,
    JS_OP_POLL,
    JS_OP_READ_B64,
    JS_OP_UPLOAD,
    platform_query_and_download,
    build_upload_template,
    extract_xlsx_from_zip_bytes,
    merge_query_into_result,
    validate_query_xlsx,
)


def _new_dir(prefix):
    path = os.path.join(tempfile.gettempdir(), prefix + uuid.uuid4().hex)
    os.makedirs(path, exist_ok=True)
    return path


def _write_xlsx(path, headers, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(list(headers))
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    wb.close()
    return path


def _result1_rows():
    return [
        ["9301675268851", "7677556991136383259", "邮政快递包裹", "2026-12-21",
         "2026-08-24 19:22:47", "2026-12-21 18:10:11", "虚假签收", "未解决",
         "物流商举证无效", "否", "已完成已签收材料分类"],
        ["9301675268852", "7677556991136383260", "邮政快递包裹", "2026-12-21",
         "2026-08-24 19:22:48", "2026-12-21 18:10:12", "虚假签收", "未解决",
         "物流商举证无效", "否", "已完成已签收材料分类"],
    ]


def _result2_rows():
    return [
        [9359060986059, "7719753968787849491", "2026-12-21 00:00:00",
         "2026-12-21 12:28:43", "派送地址错误", "邮政快递包裹", "否", "是"],
        [9359060986060, "7719753968787849492", "2026-12-21 00:00:00",
         "2026-12-21 12:29:43", "派送地址错误", "邮政快递包裹", "是", "是"],
    ]


def _write_result_files(folder, data_date="2026-12-21"):
    p1 = _write_xlsx(
        os.path.join(folder, result1_name(data_date)),
        TABLE1_OUTPUT_HEADERS,
        _result1_rows(),
    )
    p2 = _write_xlsx(
        os.path.join(folder, result2_name(data_date)),
        TABLE2_OUTPUT_HEADERS,
        _result2_rows(),
    )
    return p1, p2


def _write_query_xlsx(path, include_all=True):
    headers = [
        "邮件号", "抖音工单号", "收寄省", "收寄市", "收寄区",
        "收寄网点机构", "收寄网点机构机构编码",
    ]
    rows = [
        ["9301675268851", "7677556991136383259", "广东省", "广州市", "海珠区",
         "广州市南区江海揽投部", "51038006"],
        ["7677556991136383260", "7677556991136383260", "广东省", "广州市", "海珠区",
         "广州市南区江海揽投部", "51038006"],
    ]
    if include_all:
        rows[1][0] = "9301675268852"
    rows.append(
        [9359060986059, "7719753968787849491", "北京市", "北京市", "海淀区",
         "北京海淀揽投部", "100080"]
    )
    rows.append(
        [9359060986060, "7719753968787849492", "北京市", "北京市", "海淀区",
         "北京海淀揽投部", "100080"]
    )
    return _write_xlsx(path, headers, rows)


class FakeMail:
    def __init__(self):
        self.sent = []
        self.summaries = []
        self.attachment_files = {}

    def send(self, subject, body_text="", attachments=None, to=None, **kwargs):
        self.sent.append(
            {
                "subject": subject,
                "body_text": body_text,
                "attachments": list(attachments or []),
                "to": list(to or []),
            }
        )
        return list(to or [])

    def list_uid_summaries(self, **kwargs):
        return list(self.summaries)

    def fetch_uid_attachments(self, uid, save_dir, mailbox="INBOX"):
        os.makedirs(save_dir, exist_ok=True)
        paths = []
        for name, source in self.attachment_files.get(str(uid), {}).items():
            target = os.path.join(save_dir, name)
            shutil.copyfile(source, target)
            paths.append(target)
        return paths


class FZ101MailTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_dir("fz101_mail_")
        self.work_dir = os.path.join(self.tmp, "FZ-101")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_outer_mail_send_and_idempotent(self):
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        r1, r2 = _write_result_files(folder)
        config = ExtranetConfig(
            base_dir=self.tmp,
            work_dir=self.work_dir,
            mail={
                "address": "sender@example.com",
                "password": "pwd",
                "smtp_host": "mail.ems.com.cn",
                "smtp_port": 465,
                "smtp_security": "ssl",
            },
            target_emails=("inner@example.com",),
            send_mail=True,
            retries=1,
            retry_delay=0,
        )
        fake = FakeMail()
        result = send_results_mail(
            config, folder, "2026-12-21", mail_client=fake
        )
        self.assertTrue(result["ok"], result)
        self.assertEqual(result["status"], "sent")
        self.assertEqual(len(fake.sent), 1)
        sent = fake.sent[0]
        self.assertEqual(sent["subject"], mail_subject("2026-12-21"))
        self.assertEqual(sent["attachments"], [r1, r2])
        self.assertEqual(sent["to"], ["inner@example.com"])
        self.assertTrue(os.path.isfile(intranet_mail_done_path(folder)))
        skipped = send_results_mail(
            config, folder, "2026-12-21", mail_client=fake
        )
        self.assertEqual(skipped["status"], "skipped")
        self.assertEqual(len(fake.sent), 1)

    def test_outer_config_mail_params(self):
        config = config_for_entry(
            "extranet",
            {
                "基础文件夹路径": self.tmp,
                "邮箱账号": "sender@example.com",
                "邮箱密码": "pwd",
                "目标邮箱": ["inner@example.com"],
            },
        )
        self.assertIsInstance(config, ExtranetConfig)
        self.assertEqual(config.target_emails, ("inner@example.com",))
        self.assertTrue(config.send_mail)
        self.assertEqual(config.mail["address"], "sender@example.com")
        self.assertEqual(config.mail["smtp_host"], "mail.ems.com.cn")
        self.assertEqual(config.mail["smtp_port"], 465)
        self.assertEqual(config.mail["smtp_security"], "ssl")
        self.assertEqual(config.mail["imap_host"], "mail.ems.com.cn")
        self.assertEqual(config.mail["imap_port"], 993)
        self.assertEqual(config.mail["imap_security"], "ssl")

    def test_outer_mail_config_forces_smtp_465_even_if_old_default_wrong(self):
        broken = {
            "address": "sender@example.com",
            "password": "pwd",
            "smtp_host": "mail.ems.com.cn",
            "smtp_port": 993,
            "smtp_security": "ssl",
            "imap_host": "mail.ems.com.cn",
            "imap_port": 993,
            "imap_security": "ssl",
        }
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._config.build_mail",
            return_value=broken,
        ):
            config = config_for_entry(
                "extranet",
                {
                    "基础文件夹路径": self.tmp,
                    "邮箱账号": "sender@example.com",
                    "邮箱密码": "pwd",
                },
            )
        self.assertEqual(config.mail["smtp_port"], 465)
        self.assertEqual(config.mail["smtp_security"], "ssl")
        self.assertEqual(config.mail["imap_port"], 993)
        # 旧流程参数里显式写错的 SMTP 993 也纠正
        legacy = config_for_entry(
            "extranet",
            {
                "基础文件夹路径": self.tmp,
                "邮箱账号": "sender@example.com",
                "邮箱密码": "pwd",
                "发件邮箱": {
                    "smtp_host": "mail.ems.com.cn",
                    "smtp_port": 993,
                    "imap_host": "mail.ems.com.cn",
                    "imap_port": 993,
                },
            },
        )
        self.assertEqual(legacy.mail["smtp_port"], 465)
        self.assertEqual(legacy.mail["smtp_security"], "ssl")

    def test_outer_mail_defaults_to_sender_when_target_empty(self):
        config = config_for_entry(
            "extranet",
            {
                "基础文件夹路径": self.tmp,
                "邮箱账号": "sender@example.com",
                "邮箱密码": "pwd",
            },
        )
        self.assertEqual(config.target_emails, ("sender@example.com",))
        self.assertTrue(config.send_mail)
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        _write_result_files(folder)
        fake = FakeMail()
        result = send_results_mail(
            config, folder, "2026-12-21", mail_client=fake
        )
        self.assertTrue(result["ok"], result)
        self.assertEqual(fake.sent[0]["to"], ["sender@example.com"])

    def test_outer_mail_missing_attachment_fails(self):
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        config = ExtranetConfig(
            base_dir=self.tmp,
            work_dir=self.work_dir,
            mail={"address": "sender@example.com", "password": "pwd"},
            target_emails=("inner@example.com",),
            send_mail=True,
            retries=1,
            retry_delay=0,
        )
        result = send_results_mail(config, folder, "2026-12-21")
        self.assertFalse(result["ok"])
        self.assertFalse(os.path.isfile(intranet_mail_done_path(folder)))


class FZ101InnerDataTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_dir("fz101_inner_")
        self.work_dir = os.path.join(self.tmp, "FZ-101")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_template_headers_and_rows(self):
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        r1, _r2 = _write_result_files(folder)
        template = os.path.join(self.tmp, "upload_template.xlsx")
        info = build_upload_template(r1, template)
        self.assertEqual(info["rows"], 2)
        wb = openpyxl.load_workbook(template)
        ws = wb.worksheets[0]
        self.assertEqual([c.value for c in ws[1]], ["邮件号", "抖音工单号"])
        self.assertEqual([ws.cell(2, 1).value, ws.cell(2, 2).value],
                         ["9301675268851", "7677556991136383259"])
        self.assertEqual(ws.cell(2, 1).number_format, "@")
        wb.close()

    def test_merge_appends_query_columns_and_counts(self):
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        r1, _r2 = _write_result_files(folder)
        query = _write_query_xlsx(os.path.join(self.tmp, "query.xlsx"))
        out = os.path.join(self.tmp, "merged.xlsx")
        info = merge_query_into_result(r1, query, out)
        self.assertEqual(info["total"], 2)
        self.assertEqual(info["matched"], 2)
        wb = openpyxl.load_workbook(out)
        ws = wb.worksheets[0]
        headers = [cell.value for cell in ws[1]]
        self.assertEqual(
            headers,
            TABLE1_OUTPUT_HEADERS + [
                "收寄省", "收寄市", "收寄区", "收寄网点机构",
                "收寄网点机构机构编码",
            ],
        )
        self.assertEqual(ws.cell(2, len(TABLE1_OUTPUT_HEADERS) + 1).value, "广东省")
        self.assertEqual(ws.cell(2, len(TABLE1_OUTPUT_HEADERS) + 5).value, "51038006")
        self.assertEqual(ws.cell(2, 1).value, "9301675268851")
        wb.close()

    def test_merge_unmatched_row_gets_blank_query_columns(self):
        folder = date_dir(self.work_dir, "2026-12-21")
        os.makedirs(folder, exist_ok=True)
        r1, _r2 = _write_result_files(folder)
        query = _write_query_xlsx(os.path.join(self.tmp, "query_bad.xlsx"), include_all=False)
        out = os.path.join(self.tmp, "merged_bad.xlsx")
        info = merge_query_into_result(r1, query, out)
        self.assertEqual(info["matched"], 1)
        self.assertEqual(info["unmatched"], 1)
        wb = openpyxl.load_workbook(out)
        ws = wb.worksheets[0]
        self.assertIn(ws.cell(3, len(TABLE1_OUTPUT_HEADERS) + 1).value, (None, ""))
        wb.close()

    def test_extract_nested_zip_and_validate_query_xlsx(self):
        query = _write_query_xlsx(os.path.join(self.tmp, "query.xlsx"))
        with open(query, "rb") as stream:
            xlsx_bytes = stream.read()
        inner = io.BytesIO()
        with zipfile.ZipFile(inner, "w") as zf:
            zf.writestr("inner_query.xlsx", xlsx_bytes)
        outer = io.BytesIO()
        with zipfile.ZipFile(outer, "w") as zf:
            zf.writestr("nested.zip", inner.getvalue())
        found = extract_xlsx_from_zip_bytes(outer.getvalue())
        self.assertEqual(len(found), 1)
        recovered = os.path.join(self.tmp, "recovered.xlsx")
        with open(recovered, "wb") as stream:
            stream.write(found[0][1])
        info = validate_query_xlsx(recovered)
        self.assertEqual(info["row_count"], 4)

    def test_platform_query_and_download_orchestration(self):
        query = _write_query_xlsx(os.path.join(self.tmp, "query_platform.xlsx"))
        with open(query, "rb") as stream:
            xlsx_bytes = stream.read()
        inner = io.BytesIO()
        with zipfile.ZipFile(inner, "w") as zf:
            zf.writestr("result.xlsx", xlsx_bytes)
        outer = io.BytesIO()
        with zipfile.ZipFile(outer, "w") as zf:
            zf.writestr("task.zip", inner.getvalue())
        import base64
        b64 = base64.b64encode(outer.getvalue()).decode("ascii")

        class FakeWebClient:
            def __init__(self):
                self.op = None
                self.uploaded = False

            def execute_script(self, script, *args):
                if script == JS_OP_UPLOAD:
                    self.uploaded = True
                    self.op = {
                        "state": "done",
                        "status": 200,
                        "text": '{"code":0,"msg":null,"data":"提交成功"}',
                    }
                    return "started"
                if script == JS_OP_LIST_TASKS:
                    records = [
                        {
                            "id": "OLD", "taskId": "OLD_TASK",
                            "taskName": "旧任务", "executeStatus": "30",
                        }
                    ]
                    if self.uploaded:
                        records.insert(0, {
                            "id": "NEW", "taskId": "NEW_TASK",
                            "taskName": "新任务", "executeStatus": "30",
                            "executeStatusName": "已导出",
                        })
                    self.op = {
                        "state": "done",
                        "status": 200,
                        "text": json.dumps(
                            {"code": 0, "msg": None, "data": {"records": records}},
                            ensure_ascii=False,
                        ),
                    }
                    return "started"
                if script == JS_OP_DOWNLOAD:
                    self.op = {
                        "state": "done",
                        "bytes": len(outer.getvalue()),
                        "b64": b64,
                    }
                    return "started"
                if script == JS_OP_POLL:
                    if self.op and self.op.get("b64") is not None:
                        return json.dumps({
                            "state": self.op.get("state"),
                            "has_b64": True,
                            "b64len": str(len(self.op.get("b64") or "")),
                            "bytes": self.op.get("bytes") or 0,
                        })
                    return json.dumps(self.op or {"state": "none"})
                if script == JS_OP_READ_B64:
                    start, length = int(args[0]), int(args[1])
                    return (self.op or {}).get("b64", "")[start:start + length]
                if script == JS_OP_CLEAR:
                    self.op = None
                    return "OK"
                return "started"

        upload = _write_xlsx(
            os.path.join(self.tmp, "upload.xlsx"),
            ["邮件号", "抖音工单号"],
            [["9301675268851", "7677556991136383259"]],
        )
        q_dir = os.path.join(self.tmp, "platform_query")
        info = platform_query_and_download(
            FakeWebClient(),
            "token",
            upload,
            q_dir,
            label="1",
            retries=1,
            retry_delay=0,
            poll_interval=0.01,
            timeout_s=5,
        )
        self.assertEqual(info["task_name"], "新任务")
        self.assertTrue(os.path.isfile(info["query_path"]))
        self.assertEqual(validate_query_xlsx(info["query_path"])["row_count"], 4)


class FZ101RestoreHomeTests(unittest.TestCase):
    def test_restore_quality_home_polls_until_ready(self):
        calls = {"open": [], "script": 0}

        class FakeWebClient:
            def open(self, url):
                calls["open"].append(url)

            def execute_script(self, script, *args):
                calls["script"] += 1
                return "NO" if calls["script"] == 1 else "YES"

        with mock.patch.object(
            _platform, "resolve_web_client", return_value=FakeWebClient()
        ):
            ok = _platform.restore_quality_home(timeout_s=2, poll_interval=0.01)
        self.assertTrue(ok)
        self.assertTrue(calls["open"])
        self.assertIn("frameWork", calls["open"][0])
        self.assertGreaterEqual(calls["script"], 2)
        # 同时要求头像与菜单出现，否则壳 logout 会跳过
        self.assertIn("(a && m)", _platform.JS_PLATFORM_READY)


class FZ101FerryRunTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_dir("fz101_ferry_")
        self.work = os.path.join(self.tmp, "work")
        cfg_path = os.path.join(self.tmp, "feishu_config.json")
        with open(cfg_path, "w", encoding="utf-8") as stream:
            json.dump(
                {
                    FERRY_KEY: {
                        "app_id": "cli_test",
                        "app_secret": "secret",
                        "chat_id": "oc_test",
                        "群聊名": "全国业务对接群",
                    }
                },
                stream,
                ensure_ascii=False,
            )

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _params(self):
        return {
            "基础文件夹路径": self.work,
            "邮箱账号": "outer@example.com",
            "邮箱密码": "pwd",
            "扫描上限": 100,
            "配置路径": self.tmp,
        }

    def test_run_ferry_requires_mail_credentials(self):
        outcomes = run_ferry({"邮箱账号": "", "邮箱密码": ""})
        self.assertEqual(len(outcomes), 1)
        self.assertFalse(outcomes[0]["ok"])
        self.assertEqual(outcomes[0]["code"], "config_error")
        self.assertIn("邮箱账号为空", outcomes[0]["message"])

    def test_ferry_parse_iso_and_rfc_dates(self):
        from sudi_rpa.scenarios.fz_101._ferry import _parse_mail_day

        self.assertEqual(
            _parse_mail_day("2026-12-28").isoformat(), "2026-12-28"
        )
        self.assertEqual(
            _parse_mail_day("Mon, 28 Dec 2026 10:00:00 +0800").isoformat(),
            "2026-12-28",
        )

    def test_run_ferry_limits_pipeline_to_fz101(self):
        captured = {}

        def fake_process_mailbox(**kwargs):
            captured.update(kwargs)
            return {
                "ok": True,
                "pushed": ["P1"],
                "downloaded": [],
                "skipped": ["S1"],
                "errors": [],
            }

        params = self._params()
        with mock.patch(
            "sudi_rpa.extranet_pipeline.process_mailbox",
            side_effect=fake_process_mailbox,
        ):
            outcomes = run_ferry(params)
        self.assertEqual(captured.get("demand_allow"), {"FZ-101"})
        self.assertEqual(captured.get("work_base"), self.work)
        self.assertEqual(captured.get("scan_limit"), 100)
        self.assertTrue(captured.get("push_feishu"))
        self.assertEqual(captured.get("mail", {}).get("address"), "outer@example.com")
        self.assertEqual(captured.get("mail", {}).get("imap_host"), "mail.ems.com.cn")
        self.assertEqual(len(outcomes), 1)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        self.assertEqual(outcomes[0]["code"], "success")
        self.assertIn("推送 1", outcomes[0]["message"])

    def test_run_ferry_falls_back_for_old_pipeline_signature(self):
        class FakeMsg:
            def __init__(self, subject):
                self.subject = subject
                self.body_text = (
                    "[FERRY_META]\nkind=feishu\n[/FERRY_META]\n固定话术"
                )
                self.date = "Mon, 28 Dec 2026 10:00:00 +0800"
                self.message_id = "<m1@example.com>"

            def attachment_payload_digest(self):
                return "digest-1"

        messages = {
            "101": FakeMsg(
                "[FZ-101][未解决明细][2026-12-28~2026-12-28][FEISHU]"
            ),
            "102": FakeMsg("[FZ-84][A][2026-12-28~2026-12-28][FEISHU]"),
        }

        class FakeClient:
            def list_uid_summaries(self, **kwargs):
                self.kwargs = kwargs
                return [
                    types.SimpleNamespace(
                        uid="101",
                        message_id="<m1@example.com>",
                        date="Mon, 28 Dec 2026 10:00:00 +0800",
                    ),
                    types.SimpleNamespace(
                        uid="102",
                        message_id="<m2@example.com>",
                        date="Mon, 28 Dec 2026 10:00:00 +0800",
                    ),
                ]

            def fetch_by_uid(self, uid):
                return messages[uid]

            def fetch_uid_attachments(self, uid, save_dir):
                os.makedirs(save_dir, exist_ok=True)
                path = os.path.join(save_dir, "r1.xlsx")
                with open(path, "wb") as stream:
                    stream.write(b"x")
                return [path]

        def old_process_mailbox(
            *, mail, work_base="", scan_limit=500, push_feishu=True,
            demand_allow=None,
        ):
            raise AssertionError("old pipeline should not be called")

        client = FakeClient()
        with mock.patch(
            "sudi_rpa.extranet_pipeline.process_mailbox",
            old_process_mailbox,
        ), mock.patch(
            "sudi_rpa.toolkit.make_mail_client", return_value=client
        ), mock.patch.object(
            _ferry, "ferry_feishu", return_value={"group_name": "全国业务对接群"}
        ) as send:
            outcomes = run_ferry(self._params())
        send.assert_called_once()
        self.assertEqual(
            send.call_args.kwargs["subject"],
            "[FZ-101][未解决明细][2026-12-28~2026-12-28][FEISHU]",
        )
        self.assertIn("固定话术", send.call_args.kwargs["body"])
        self.assertEqual(len(outcomes), 1)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        self.assertIn("推送 1", outcomes[0]["message"])
        # 已处理台账写入后重复运行不重发
        with mock.patch(
            "sudi_rpa.extranet_pipeline.process_mailbox",
            old_process_mailbox,
        ), mock.patch(
            "sudi_rpa.toolkit.make_mail_client", return_value=client
        ), mock.patch.object(
            _ferry, "ferry_feishu", return_value={"group_name": "全国业务对接群"}
        ) as send_again:
            again = run_ferry(self._params())
        send_again.assert_not_called()
        self.assertTrue(again[0]["ok"], again[0])
        self.assertIn("跳过 1", again[0]["message"])


class FZ101InnerFlowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_dir("fz101_flow_")
        self.work_dir = os.path.join(self.tmp, "FZ-101")
        self.data_date = "2026-12-21"
        self.input_source = _new_dir("fz101_inputs_")
        self.r1, self.r2 = _write_result_files(self.input_source, self.data_date)
        self.query = _write_query_xlsx(os.path.join(self.tmp, "query_flow.xlsx"))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
        shutil.rmtree(self.input_source, ignore_errors=True)

    def _config(self, **kwargs):
        values = dict(
            entry="intranet",
            base_dir=self.tmp,
            work_dir=self.work_dir,
            fetch_mail={"address": "in@example.com", "password": "p", "imap_host": "x"},
            mail={
                "address": "out@example.com",
                "password": "p",
                "smtp_host": "10.3.15.204",
                "smtp_port": 25,
                "smtp_security": "none",
            },
            target_emails=("outer@example.com",),
            run_date="2026-12-28",
            retries=1,
            retry_delay=0,
        )
        values.update(kwargs)
        return IntranetConfig(**values)

    def test_email_discovery_download_and_full_inner_flow(self):
        fake_mail = FakeMail()
        fake_mail.summaries = [
            types.SimpleNamespace(
                uid="101",
                subject="[FZ-101][RESULT][2026-12-21]",
                date="2026-12-28 10:00:00",
                message_id="<m1@example.com>",
            )
        ]
        fake_mail.attachment_files = {
            "101": {
                os.path.basename(self.r1): self.r1,
                os.path.basename(self.r2): self.r2,
            }
        }
        config = self._config()

        class FakeSessionClient:
            pass

        def fake_platform_query(wc, token, upload_path, q_dir, **kwargs):
            # 返回预制的查询结果，同时校验上传模板存在
            self.assertTrue(os.path.isfile(upload_path))
            os.makedirs(q_dir, exist_ok=True)
            target = os.path.join(q_dir, "查询结果%s.xlsx" % kwargs.get("label", "1"))
            shutil.copyfile(self.query, target)
            return {
                "query_path": target,
                "zip_path": "",
                "task_name": "抖音逆向邮件查询_test",
                "task_id": "T1",
                "record_id": "R1",
                "rows": 4,
                "headers": [],
            }

        with mock.patch.object(_intranet, "make_mail_client", return_value=fake_mail), \
             mock.patch.object(_intranet, "ensure_platform_logged_in"), \
             mock.patch.object(_intranet, "resolve_web_client", return_value=FakeSessionClient()), \
             mock.patch.object(_intranet, "pick_platform_session", return_value={"token": "tok", "userId": "u", "origin": "http://x"}), \
             mock.patch.object(_intranet, "platform_query_and_download", side_effect=fake_platform_query), \
             mock.patch.object(_intranet, "restore_quality_home") as restore_home:
            outcomes = _intranet.run_intranet(config)
        restore_home.assert_called_once_with(web_client=None)
        self.assertEqual(len(outcomes), 1, outcomes)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        folder = date_dir(self.work_dir, self.data_date)
        self.assertTrue(os.path.isfile(os.path.join(folder, result1_name(self.data_date))))
        self.assertTrue(os.path.isfile(os.path.join(folder, result2_name(self.data_date))))
        self.assertTrue(os.path.isfile(ferry_done_path(folder)))
        self.assertTrue(os.path.isfile(os.path.join(input_dir(folder), os.path.basename(self.r1))))
        # 最终邮件
        self.assertEqual(len(fake_mail.sent), 1)
        sent = fake_mail.sent[0]
        self.assertEqual(
            sent["subject"],
            "[FZ-101][未解决明细][2026-12-21~2026-12-21][FEISHU]",
        )
        self.assertIn(FEISHU_MESSAGE, sent["body_text"])
        self.assertEqual(len(sent["attachments"]), 2)
        self.assertEqual(sent["to"], ["outer@example.com"])
        # 合并列存在
        wb = openpyxl.load_workbook(sent["attachments"][0])
        ws = wb.worksheets[0]
        headers = [c.value for c in ws[1]]
        self.assertIn("收寄省", headers)
        self.assertIn("收寄网点机构机构编码", headers)
        wb.close()
        # 第二次自动运行：已摆渡，无待处理
        with mock.patch.object(_intranet, "make_mail_client", return_value=fake_mail):
            again = _intranet.run_intranet(config)
        self.assertEqual(again, [])

    def test_manual_date_uses_local_input_when_no_mail(self):
        folder = date_dir(self.work_dir, self.data_date)
        inner = input_dir(folder)
        os.makedirs(inner, exist_ok=True)
        shutil.copyfile(self.r1, os.path.join(inner, os.path.basename(self.r1)))
        shutil.copyfile(self.r2, os.path.join(inner, os.path.basename(self.r2)))
        config = self._config(
            data_date=self.data_date,
            fetch_mail={},
        )

        def fake_platform_query(wc, token, upload_path, q_dir, **kwargs):
            os.makedirs(q_dir, exist_ok=True)
            target = os.path.join(q_dir, "查询结果%s.xlsx" % kwargs.get("label", "1"))
            shutil.copyfile(self.query, target)
            return {
                "query_path": target,
                "zip_path": "",
                "task_name": "t",
                "task_id": "t",
                "record_id": "r",
                "rows": 4,
                "headers": [],
            }

        fake_mail = FakeMail()
        with mock.patch.object(_intranet, "make_mail_client", return_value=fake_mail), \
             mock.patch.object(_intranet, "ensure_platform_logged_in"), \
             mock.patch.object(_intranet, "resolve_web_client", return_value=object()), \
             mock.patch.object(_intranet, "pick_platform_session", return_value={"token": "tok", "userId": "u", "origin": "http://x"}), \
             mock.patch.object(_intranet, "platform_query_and_download", side_effect=fake_platform_query), \
             mock.patch.object(_intranet, "restore_quality_home") as restore_home:
            outcomes = _intranet.run_intranet(config)
        restore_home.assert_called_once_with(web_client=None)
        self.assertEqual(len(outcomes), 1)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        self.assertEqual(len(fake_mail.sent), 1)

    def test_ferry_feishu_sends_text_and_files(self):
        cfg_path = os.path.join(self.tmp, "feishu_config.json")
        with open(cfg_path, "w", encoding="utf-8") as stream:
            json.dump(
                {
                    FERRY_KEY: {
                        "app_id": "cli_x",
                        "app_secret": "secret",
                        "chat_id": "oc_x",
                        "群聊名": "全国业务对接群",
                    }
                },
                stream,
                ensure_ascii=False,
            )
        fake_files = [self.r1, self.r2]
        calls = []

        class FakeIm:
            def send_text(self, text):
                calls.append(("text", text))

            def send_file(self, path):
                calls.append(("file", path))

        fake_feishu = types.SimpleNamespace(im=FakeIm())
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._ferry.make_feishu",
            return_value=fake_feishu,
        ):
            result = ferry_feishu(
                subject="[FZ-101][未解决明细][2026-12-21~2026-12-21][FEISHU]",
                body=FEISHU_MESSAGE,
                files=fake_files,
                config_path=cfg_path,
            )
        self.assertEqual(result["group_name"], "全国业务对接群")
        self.assertEqual(calls[0], ("text", FEISHU_MESSAGE))
        self.assertEqual([c[1] for c in calls[1:]], fake_files)
        with self.assertRaises(FileNotFoundError):
            with mock.patch(
                "sudi_rpa.scenarios.fz_101._ferry.make_feishu",
                return_value=fake_feishu,
            ):
                ferry_feishu(
                    body="x",
                    files=[os.path.join(self.tmp, "nope.xlsx")],
                    config_path=cfg_path,
                )


class FZ101StepCodeTests(unittest.TestCase):
    def test_step_code_and_entries(self):
        from sudi_rpa.scenarios import fz_101

        self.assertEqual(fz_101.STEP_CODES.get("FZ-101-1"), "intranet")
        self.assertIn("intranet", fz_101.NEEDS_BROWSER_ENTRIES)
        self.assertEqual(
            fz_101.FERRY_KEY, "FZ101抖音正向工单未解决明细下发RPA"
        )
        self.assertRegex(fz_101.FERRY_MAIL_EARLIEST, r"^\d{4}-\d{2}-\d{2}$")


if __name__ == "__main__":
    unittest.main()
