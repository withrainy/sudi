# -*- coding: utf-8 -*-
"""FZ-101 外网获取整理单测（不访问真实飞书/网络）。"""
from __future__ import annotations

import datetime as dt
import io
import json
import os
import shutil
import tempfile
import unittest
import uuid
from unittest import mock

import openpyxl

from sudi_rpa.scenarios.fz_101._clean import (
    read_table1,
    read_table2,
    write_table1_result,
    write_table2_result,
)
from sudi_rpa.scenarios.fz_101._config import ExtranetConfig
from sudi_rpa.scenarios.fz_101._dates import date_label, ymd_from_compact
from sudi_rpa.scenarios.fz_101._disk import (
    date_dir,
    is_ready,
    plan_config_items,
    result1_name,
    result2_name,
    write_meta,
    write_ready,
)
from sudi_rpa.scenarios.fz_101._extranet import run_extranet
from sudi_rpa.scenarios.fz_101._feishu import (
    FeishuClient,
    FeishuError,
    extract_table1_candidates,
    fetch_sheet_workbook_by_date,
    select_table1_candidate,
)

TABLE1_HEADERS = [
    "处理方快递商",
    "工单完结时间",
    "工单创建时间",
    "工单完结时间",
    "工单ID",
    "运单ID",
    "三级工单名称",
    "解决结果-来源质检",
    "解决类型",
    "未解决原因描述",
    "是否重复进线标识",
    "是否物流商超时标识",
    "AI校验思考过程",
]

TABLE2_HEADERS = [
    "导出时间",
    "工单完结时间",
    "工单创建时间",
    "工单ID",
    "运单ID",
    "三级工单名称",
    "处理方快递商",
    "工单客观规则信号",
    "是否72小时内再次进线",
    "工单客观解决率_催物流",
    "工单客观解决率_派送错误地址",
    "工单客观解决率_催派送",
]


def _write_workbook(path, sheets):
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets:
        worksheet = workbook.create_sheet(title=title)
        for row in rows:
            worksheet.append(list(row))
    workbook.save(path)
    workbook.close()
    return path


def _new_temp_dir(prefix):
    path = os.path.join(tempfile.gettempdir(), prefix + uuid.uuid4().hex)
    os.makedirs(path, exist_ok=True)
    return path


def _table1_source(path):
    rows = [
        TABLE1_HEADERS,
        [
            "邮政快递包裹",
            "2026-12-21",
            "2026-10-07 20:34:12",
            "2026-12-21 11:07:25",
            "7693902987030249757",
            "9389564320353",
            "虚假签收",
            "已解决",
            "售后/补发兜底解决",
            "NULL",
            0,
            0,
            "NULL",
        ],
        [
            "邮政快递包裹",
            "2026-12-21",
            "2026-10-14 15:27:01",
            "2026-12-21 11:13:19",
            "7696421556335264042",
            "9322257285354",
            "虚假签收",
            "未解决",
            "NULL",
            "物流商举证无效",
            0,
            1,
            "已完成已退回材料分类",
        ],
        [
            "邮政快递包裹",
            "2026-12-21",
            "2026-10-14 15:27:01",
            "2026-12-21 11:13:19",
            "7696421556335264043",
            "9322257285355",
            "催派件",
            "未解决",
            "NULL",
            "NULL",
            1,
            0,
            "无",
        ],
    ]
    return _write_workbook(path, [("Sheet1", rows)])


def _table2_source(path):
    newest = [
        TABLE2_HEADERS,
        ["12.28", dt.datetime(2026, 12, 20), dt.datetime(2026, 12, 20, 9), "1", 9350000000001, "派送地址错误", "邮政快递包裹", 1, 0, None, None, 1],
    ]
    older = [
        TABLE2_HEADERS,
        # 保留：再次进线=1（客观信号=1 也保留）
        ["12.21", dt.datetime(2026, 12, 21), dt.datetime(2026, 12, 21, 8), "7719753968787849491", 9359060986059, "派送地址错误", "邮政快递包裹", 1, 1, None, None, 1],
        # 保留：再次进线=0 且 客观信号=0
        ["12.21", dt.datetime(2026, 12, 21), dt.datetime(2026, 12, 21, 12), "7719781443119186176", 9354604073359, "派送地址错误", "邮政快递包裹", 0, 0, None, None, 1],
        # 排除：再次进线=0 但 客观信号=1
        ["12.21", dt.datetime(2026, 12, 21), dt.datetime(2026, 12, 21, 13), "7719377106056151322", 9354604073360, "派送地址错误", "邮政快递包裹", 1, 0, None, None, 1],
        # 保留：再次进线=1 且 客观信号=0
        ["12.21", dt.datetime(2026, 12, 21), dt.datetime(2026, 12, 21, 14), "7719776470536765706", 9354604073361, "催派件", "邮政快递包裹", 0, 1, None, None, 1],
        # 排除：日期不同
        ["12.21", dt.datetime(2026, 12, 20), dt.datetime(2026, 12, 20, 14), "7719776470536765707", 9354604073362, "催派件", "邮政快递包裹", 0, 0, None, None, 1],
    ]
    return _write_workbook(
        path,
        [
            ("派送地址错误（12.21-25）", older),
            ("派送地址错误（12.28-31）", newest),
            ("签收未收到", [["导出时间"], ["12.21"]]),
        ],
    )


def _interactive_message(message_id, create_time, send_url, file_name):
    card = {
        "body": {
            "elements": [
                {
                    "tag": "column_set",
                    "columns": [
                        {
                            "elements": [
                                {
                                    "tag": "button",
                                    "text": {"content": "查看数据明细"},
                                    "multi_url": {
                                        "url": send_url,
                                        "pc_url": send_url,
                                    },
                                }
                            ]
                        }
                    ],
                }
            ]
        }
    }
    return {
        "message_id": message_id,
        "msg_type": "interactive",
        "create_time": str(create_time),
        "body": {"content": json.dumps(card, ensure_ascii=False)},
    }


def _ms(day: str, hour: int = 23, minute: int = 30) -> int:
    value = dt.datetime.strptime(day, "%Y-%m-%d").replace(hour=hour, minute=minute)
    tz = dt.timezone(dt.timedelta(hours=8))
    return int(value.replace(tzinfo=tz).timestamp() * 1000)


class FZ101CleanTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_temp_dir("fz101_test_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_table1_clean_and_output(self):
        src = _table1_source(os.path.join(self.tmp, "table1.xlsx"))
        result = read_table1(src)
        self.assertEqual(result["data_date"], "2026-12-21")
        self.assertEqual(result["total"], 3)
        self.assertEqual(result["row_count"], 2)
        self.assertEqual(result["rows"][0][0], 9322257285354)
        self.assertEqual(result["rows"][0][1], "7696421556335264042")
        self.assertEqual(result["rows"][0][9], "否")
        self.assertEqual(result["rows"][1][9], "是")
        self.assertEqual(result["rows"][1][2], "邮政快递包裹")

        dest = os.path.join(self.tmp, "result1.xlsx")
        write_table1_result(dest, result)
        workbook = openpyxl.load_workbook(dest)
        worksheet = workbook.worksheets[0]
        headers = [cell.value for cell in worksheet[1]]
        self.assertEqual(
            headers,
            [
                "邮件号", "工单号", "处理方快递商", "工单完结时间",
                "工单创建时间", "工单完结时间", "三级工单名称",
                "解决结果-来源质检", "未解决原因描述", "是否重复进线标识",
                "AI校验思考过程",
            ],
        )
        mail_cell = worksheet.cell(row=2, column=1)
        self.assertEqual(mail_cell.value, 9322257285354)
        self.assertEqual(mail_cell.number_format, "0")
        self.assertEqual(worksheet.cell(row=2, column=2).value, "7696421556335264042")
        self.assertEqual(worksheet.max_row, 3)
        workbook.close()

    def test_table2_clean_selects_latest_matching_sheet_and_filters(self):
        src = _table2_source(os.path.join(self.tmp, "table2.xlsx"))
        result = read_table2(src, "2026-12-21")
        self.assertEqual(result["sheet"], "派送地址错误（12.21-25）")
        self.assertEqual(result["matched"], 4)
        self.assertEqual(result["row_count"], 3)
        ids = [row[1] for row in result["rows"]]
        self.assertEqual(
            ids,
            [
                "7719753968787849491",
                "7719781443119186176",
                "7719776470536765706",
            ],
        )
        first = result["rows"][0]
        self.assertEqual(first[0], 9359060986059)
        self.assertEqual(first[6], "是")
        self.assertEqual(first[7], "是")
        second = result["rows"][1]
        self.assertEqual(second[6], "否")
        self.assertEqual(second[7], "否")

        dest = os.path.join(self.tmp, "result2.xlsx")
        write_table2_result(dest, result)
        workbook = openpyxl.load_workbook(dest)
        worksheet = workbook.worksheets[0]
        self.assertEqual(
            [cell.value for cell in worksheet[1]],
            [
                "邮件号", "工单号", "工单完结时间", "工单创建时间",
                "三级工单名称", "处理方快递商", "工单客观规则信号",
                "是否72小时内再次进线",
            ],
        )
        self.assertEqual(worksheet.max_row, 4)
        self.assertEqual(worksheet.cell(row=2, column=1).value, 9359060986059)
        self.assertIsInstance(worksheet.cell(row=2, column=3).value, dt.datetime)
        workbook.close()

        with self.assertRaises(ValueError):
            read_table2(src, "2026-12-30")

    def test_date_label(self):
        self.assertEqual(date_label("2026-12-21"), "12月21日")
        self.assertEqual(date_label("2026-01-05"), "1月5日")
        self.assertEqual(ymd_from_compact("20261221"), "2026-12-21")


class FZ101FeishuMessageTests(unittest.TestCase):
    def test_extract_and_select_latest_version(self):
        url_old = "https://lf3-static.bytednsdoc.com/obj/x/邮政正向20261221工单履约解决率明细.xlsx"
        url_new = "https://lf3-static.bytednsdoc.com/obj/x/邮政正向20261221工单履约解决率明细.xlsx?version=2"
        messages = [
            _interactive_message("m1", _ms("2026-12-27", 22, 0), url_old, "old"),
            _interactive_message("m2", _ms("2026-12-27", 23, 50), url_new, "new"),
            _interactive_message("m0", _ms("2026-12-26", 23, 0), url_old, "old"),
            {
                "message_id": "t1",
                "msg_type": "text",
                "create_time": str(_ms("2026-12-27", 23, 59)),
                "body": {"content": '{"text":"hello"}'},
            },
        ]
        candidates = extract_table1_candidates(messages)
        self.assertEqual(len(candidates), 3)
        picked = select_table1_candidate(candidates, message_date="2026-12-27")
        self.assertEqual(picked["message_id"], "m2")
        self.assertEqual(picked["url"], url_new)
        picked_manual = select_table1_candidate(candidates, data_date="2026-12-21")
        self.assertEqual(picked_manual["message_id"], "m2")
        self.assertIsNone(
            select_table1_candidate(candidates, message_date="2026-12-25")
        )

    def test_fallback_sheets_api_builds_workbook(self):
        class FakeClient:
            def get_spreadsheet_meta(self, token):
                return {
                    "sheets": [
                        {"index": 0, "sheetId": "s1", "title": "派送地址错误（旧）", "rowCount": 3},
                        {"index": 1, "sheetId": "s2", "title": "派送地址错误（新）", "rowCount": 4},
                    ]
                }

            def get_sheet_values(self, token, sheet_id, row_count, col_end="I"):
                if sheet_id == "s1":
                    return [["导出时间", "工单完结时间"], [12.1, 46300]]
                return [
                    ["导出时间", "工单完结时间", "工单创建时间", "工单ID", "运单ID", "三级工单名称", "处理方快递商", "工单客观规则信号", "是否72小时内再次进线"],
                    [12.21, 46372, 46372.5, "7719753968787849491", 9359060986059, "派送地址错误", "邮政快递包裹", 0, 0],
                    [12.21, 46371, 46371.5, "7719753968787849492", 9359060986060, "派送地址错误", "邮政快递包裹", 1, 0],
                ]

        folder = _new_temp_dir("fz101_fb_")
        path = os.path.join(folder, "fallback.xlsx")
        try:
            info = fetch_sheet_workbook_by_date(FakeClient(), "token", "2026-12-16", path)
            self.assertEqual(info["sheet"], "派送地址错误（新）")
            result = read_table2(path, "2026-12-16")
            self.assertEqual(result["sheet"], "派送地址错误（新）")
            self.assertEqual(result["matched"], 1)
            self.assertIsInstance(result["rows"][0][2], dt.datetime)
        finally:
            shutil.rmtree(folder, ignore_errors=True)


class FZ101PlanAndRunTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _new_temp_dir("fz101_run_")
        self.work_dir = os.path.join(self.tmp, "FZ-101")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _config(self, **kwargs):
        values = dict(
            base_dir=self.tmp,
            work_dir=self.work_dir,
            run_date="2026-12-28",
            retries=1,
            retry_delay=0,
        )
        values.update(kwargs)
        return ExtranetConfig(**values)

    def _make_history(self, message_date, data_date="2026-12-21"):
        folder = date_dir(self.work_dir, data_date)
        os.makedirs(folder, exist_ok=True)
        for name in (result1_name(data_date), result2_name(data_date)):
            with open(os.path.join(folder, name), "wb") as stream:
                stream.write(b"x")
        write_meta(folder, {"data_date": data_date, "message_date": message_date})
        write_ready(folder, data_date)

    def test_plan_manual_and_auto(self):
        config = self._config()
        planned = plan_config_items(config)
        self.assertEqual(len(planned), 1)
        self.assertEqual(planned[0]["message_date"], "2026-12-27")
        self.assertFalse(planned[0]["manual"])

        manual = plan_config_items(self._config(data_date="2026-12-21"))
        self.assertEqual(manual, [
            {"data_date": "2026-12-21", "message_date": "", "manual": True}
        ])

        self._make_history("2026-12-27", "2026-12-21")
        planned = plan_config_items(self._config())
        # 有历史后近 10 日窗口补缺口（12-18 ~ 12-26）
        self.assertEqual(len(planned), 9)
        self.assertEqual(planned[0]["message_date"], "2026-12-18")
        self.assertEqual(planned[-1]["message_date"], "2026-12-26")

    def test_standard_planner_and_step_code(self):
        from sudi_rpa.scenarios import fz_101

        self.assertEqual(fz_101.STEP_CODES.get("FZ-101-1"), "intranet")
        items = fz_101.plan_work_items(
            "extranet",
            {"基础文件夹路径": self.tmp, "运行日期": "2026-12-28"},
        )
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["message_date"], "2026-12-27")

    def test_full_run_auto_and_idempotent(self):
        table1_fixture = _table1_source(os.path.join(self.tmp, "fixture1.xlsx"))
        table2_fixture = _table2_source(os.path.join(self.tmp, "fixture2.xlsx"))

        class FakeClient:
            def list_chat_messages(self, chat_id, page_size=50, max_pages=6):
                return [
                    _interactive_message(
                        "m1",
                        _ms("2026-12-27", 23, 48),
                        "https://lf3-static.bytednsdoc.com/obj/x/邮政正向20261221工单履约解决率明细.xlsx",
                        "table1",
                    )
                ]

            def download_url(self, url, save_path):
                shutil.copyfile(table1_fixture, save_path)
                return save_path

            def get_wiki_node(self, token):
                return {"obj_token": "sheet-token"}

            def export_sheet(self, token, save_path, **kwargs):
                shutil.copyfile(table2_fixture, save_path)
                return save_path

        config = self._config()
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._extranet._build_client",
            return_value=(FakeClient(), "oc_test", {}),
        ):
            outcomes = run_extranet(config)
        self.assertEqual(len(outcomes), 1)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        self.assertEqual(outcomes[0]["code"], "success")
        folder = date_dir(self.work_dir, "2026-12-21")
        self.assertTrue(is_ready(self.work_dir, "2026-12-21"))
        self.assertTrue(os.path.isfile(os.path.join(folder, result1_name("2026-12-21"))))
        self.assertTrue(os.path.isfile(os.path.join(folder, result2_name("2026-12-21"))))
        self.assertTrue(os.path.isfile(os.path.join(folder, "邮政正向20261221工单履约解决率明细.xlsx")))
        self.assertTrue(os.path.isfile(os.path.join(folder, "邮政未解决明细.xlsx")))
        self.assertEqual(
            result1_name("2026-12-21"),
            "抖音正向业务12月21日未解决工单明细（签收未收到&虚假签收）.xlsx",
        )
        self.assertEqual(
            result2_name("2026-12-21"),
            "抖音正向业务12月21日未解决工单明细（派送地址错误&催派送）.xlsx",
        )
        # 第二次自动运行：已处理，无需执行（返回空）
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._extranet._build_client",
            return_value=(FakeClient(), "oc_test", {}),
        ):
            again = run_extranet(config)
        self.assertEqual(again, [])

    def test_table1_retry_three_times(self):
        table1_fixture = _table1_source(os.path.join(self.tmp, "fixture1.xlsx"))
        table2_fixture = _table2_source(os.path.join(self.tmp, "fixture2.xlsx"))

        class FlakyClient:
            def __init__(self):
                self.downloads = 0

            def list_chat_messages(self, chat_id, page_size=50, max_pages=6):
                return [
                    _interactive_message(
                        "m1",
                        _ms("2026-12-27", 23, 48),
                        "https://lf3-static.bytednsdoc.com/obj/x/邮政正向20261221工单履约解决率明细.xlsx",
                        "table1",
                    )
                ]

            def download_url(self, url, save_path):
                self.downloads += 1
                if self.downloads < 3:
                    raise RuntimeError("网络抖动")
                shutil.copyfile(table1_fixture, save_path)
                return save_path

            def get_wiki_node(self, token):
                return {"obj_token": "sheet-token"}

            def export_sheet(self, token, save_path, **kwargs):
                shutil.copyfile(table2_fixture, save_path)
                return save_path

        client = FlakyClient()
        config = self._config(retries=3)
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._extranet._build_client",
            return_value=(client, "oc_test", {}),
        ):
            outcomes = run_extranet(config)
        self.assertTrue(outcomes[0]["ok"], outcomes[0])
        self.assertEqual(client.downloads, 3)

    def test_table1_failure_message_has_date_and_file(self):
        class FailingClient:
            def list_chat_messages(self, chat_id, page_size=50, max_pages=6):
                return [
                    _interactive_message(
                        "m1",
                        _ms("2026-12-27", 23, 48),
                        "https://lf3-static.bytednsdoc.com/obj/x/邮政正向20261221工单履约解决率明细.xlsx",
                        "table1",
                    )
                ]

            def download_url(self, url, save_path):
                raise FeishuError("下载看板文件失败：HTTP 403")

        config = self._config(retries=1)
        with mock.patch(
            "sudi_rpa.scenarios.fz_101._extranet._build_client",
            return_value=(FailingClient(), "oc_test", {}),
        ):
            outcomes = run_extranet(config)
        self.assertEqual(len(outcomes), 1)
        self.assertFalse(outcomes[0]["ok"])
        message = outcomes[0]["message"]
        self.assertIn("表1", message)
        self.assertIn("message_date=2026-12-27", message)
        self.assertIn("file=邮政正向20261221工单履约解决率明细.xlsx", message)
        self.assertIn("HTTP 403", message)


class FZ101DownloadTests(unittest.TestCase):
    class FakeResponse:
        def __init__(self, status=200, body=b"", headers=None):
            self.status_code = status
            self._body = body
            self.headers = headers or {}
            self._raw = io.BytesIO(body)
            self.closed = False

        @property
        def raw(self):
            return self._raw

        def iter_content(self, chunk_size=65536):
            for index in range(0, len(self._body), chunk_size):
                yield self._body[index:index + chunk_size]

        def close(self):
            self.closed = True

    class FakeSession:
        def __init__(self, responses):
            self.responses = list(responses)
            self.calls = []

        def get(self, url, **kwargs):
            self.calls.append((url, kwargs))
            response = self.responses.pop(0)
            if isinstance(response, Exception):
                raise response
            return response

    def _client(self, responses):
        client = FeishuClient(
            "app", "secret", session=self.FakeSession(responses)
        )
        client._token = "tok"
        return client

    def _download(self, client):
        folder = _new_temp_dir("fz101_download_")
        self.addCleanup(shutil.rmtree, folder, True)
        path = os.path.join(folder, "file.xlsx")
        url = (
            "https://lf3-static.bytednsdoc.com/obj/eden-cn/plmbznuhd/"
            "邮政正向20261221工单履约解决率明细.xlsx"
        )
        return url, path

    def test_download_url_anonymous_first_with_browser_headers(self):
        session = self.FakeSession([self.FakeResponse(200, b"xlsx-bytes")])
        client = FeishuClient("app", "secret", session=session)
        client._token = "tok"
        url, path = self._download(client)
        client.download_url(url, path)
        self.assertEqual(session.calls[0][1]["headers"].get("Authorization"), None)
        self.assertIn("Mozilla", session.calls[0][1]["headers"]["User-Agent"])
        self.assertEqual(session.calls[0][1]["headers"]["Referer"], "https://www.feishu.cn/")
        with open(path, "rb") as stream:
            self.assertEqual(stream.read(), b"xlsx-bytes")

    def test_download_url_retries_with_auth_on_403(self):
        session = self.FakeSession([
            self.FakeResponse(403, b"forbidden"),
            self.FakeResponse(200, b"xlsx-bytes"),
        ])
        client = FeishuClient("app", "secret", session=session)
        client._token = "tok"
        url, path = self._download(client)
        client.download_url(url, path)
        self.assertEqual(len(session.calls), 2)
        self.assertEqual(
            session.calls[1][1]["headers"].get("Authorization"), "Bearer tok"
        )
        self.assertTrue(os.path.isfile(path))

    def test_download_url_403_reports_url_and_body(self):
        session = self.FakeSession([
            self.FakeResponse(403, b"blocked by proxy", {"Server": "proxy"}),
            self.FakeResponse(403, b"blocked by proxy", {"Server": "proxy"}),
        ])
        client = FeishuClient("app", "secret", session=session)
        client._token = "tok"
        url, path = self._download(client)
        with self.assertRaises(FeishuError) as ctx:
            client.download_url(url, path)
        message = str(ctx.exception)
        self.assertIn("HTTP 403", message)
        self.assertIn("host=lf3-static.bytednsdoc.com", message)
        self.assertIn("file=邮政正向20261221工单履约解决率明细.xlsx", message)
        self.assertIn("body=blocked by proxy", message)
        self.assertIn("Server=proxy", message)


if __name__ == "__main__":
    unittest.main()
