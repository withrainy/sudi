# -*- coding: utf-8 -*-
"""GN-96-2 边际贡献客户明细报表单测（不访问真实平台）。"""
from __future__ import annotations

import glob
import json
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from pathlib import Path
from unittest import mock
from urllib.parse import parse_qsl

from openpyxl import Workbook

from sudi_rpa.platforms.ems_postage.const import LOGIN_PAGE
from sudi_rpa.platforms.xinyidai.runtime import set_root_dir
from sudi_rpa.scenarios.gn_96._config import config_for_entry
from sudi_rpa.scenarios.gn_96._const import (
    DEMAND,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_96._margin_config import MarginConfig
from sudi_rpa.scenarios.gn_96._margin_const import (
    MARGIN_FILE_TEMPLATE,
    MARGIN_TABLE_BY_INDEX,
    MARGIN_TABLE_BY_KEY,
    MARGIN_TABLE_COUNT,
    MARGIN_TABLE_SPECS,
    RPT_DIM_FIELDS,
    RPT_IDX_FIELDS,
    MarginTableSpec,
)
from sudi_rpa.scenarios.gn_96._margin_disk import (
    clear_scene_outputs,
    is_valid_table_xlsx,
    margin_root_for_base,
    missing_tables,
    report_month_compact,
    state_dir,
    table_alias,
    table_file_name,
    table_path,
    table_paths,
    tables_complete,
    validate_table_xlsx,
)
from sudi_rpa.scenarios.gn_96._margin_export import (
    OfflineTask,
    build_offline_payload,
    decide_task_action,
    download_margin_tables,
    find_matching_tasks,
    matches_task_alias,
    offline_list_url,
    parse_task_list,
    parse_task_page_size,
    parse_task_total,
)
from sudi_rpa.scenarios.gn_96._margin_handler import Gn96MarginHandler
from sudi_rpa.scenarios.gn_96._margin_intranet import (
    plan_need_browser,
    run_margin,
)

_ROOT = Path(__file__).resolve().parents[3]
_SOURCE = _ROOT / "source_documents" / "8478-GN96-2" / "网络录制及下载文件"
_TRIGGER_HAR = _SOURCE / "10.3.51.209（触发下载）.har"
_LIST_HAR = _SOURCE / "10.2.194.235离线下载列表.har"
_DATA_DATE = "2026-11-01"
_INFO = {"rpt_id": "643", "user_id": "5735", "item_code": "zfgl"}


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


def _write_fake_margin_xlsx(
    path: str, spec: MarginTableSpec, data_date: str
) -> None:
    """生成能通过 GN-96-2 校验的最小 xlsx（数据1 + 参数）。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "数据1"
    ws.append(["机构", "客户", "产品种类", "量收", "损益"])
    ws.append(
        [
            "客户名称",
            "客户代码",
            "业务收入(不含税)",
            "边际贡献额",
            "业务量",
        ]
    )
    ws.append(["某客户", "C1", 100.0, 20.0, 3])
    params = wb.create_sheet("参数")
    month = report_month_compact(data_date, spec.year_offset)
    params.append(["机构", "中国"])
    params.append(["产品种类", spec.product_name])
    params.append(["起始时间", month])
    params.append(["结束时间", month])
    wb.save(path)
    wb.close()


def _write_all_margin_tables(work_dir: str, data_date: str) -> list[str]:
    paths = table_paths(work_dir, data_date)
    for spec, path in zip(MARGIN_TABLE_SPECS, paths):
        _write_fake_margin_xlsx(path, spec, data_date)
    return paths


class TestMarginRegistrationAndSpecs(unittest.TestCase):
    def test_registration(self):
        self.assertEqual(DEMAND, "GN-96")
        self.assertEqual(STEP_CODES["GN-96-2"], "margin")
        self.assertEqual(resolve_entry_nums(2), "margin")
        from sudi_rpa import runner

        self.assertEqual(
            runner.resolve_step_code("GN-96-2"), ("GN-96", "margin")
        )

    def test_specs_order_and_products(self):
        self.assertEqual(MARGIN_TABLE_COUNT, 12)
        self.assertEqual(
            [s.index for s in MARGIN_TABLE_SPECS], list(range(1, 13))
        )
        self.assertEqual(
            [s.product_name for s in MARGIN_TABLE_SPECS[:5]],
            [
                "国内特快专递",
                "快递包裹",
                "国内即日专递",
                "国内标准快递",
                "国内电商标快",
            ],
        )
        self.assertEqual(
            [s.product_codes for s in MARGIN_TABLE_SPECS[:5]],
            [("51",), ("58",), ("62",), ("63",), ("64",)],
        )
        self.assertEqual(
            [s.product_codes for s in MARGIN_TABLE_SPECS[5:10]],
            [("51",), ("58",), ("62",), ("63",), ("64",)],
        )
        self.assertTrue(all(s.year_offset == 0 for s in MARGIN_TABLE_SPECS[:5]))
        self.assertTrue(
            all(s.year_offset == -1 for s in MARGIN_TABLE_SPECS[5:10])
        )
        self.assertEqual(MARGIN_TABLE_SPECS[10].product_codes, ("51", "62", "63", "64"))
        self.assertEqual(
            MARGIN_TABLE_SPECS[10].product_name,
            "国内特快专递,国内即日专递,国内标准快递,国内电商标快",
        )
        self.assertEqual(MARGIN_TABLE_SPECS[10].year_offset, 0)
        self.assertEqual(MARGIN_TABLE_SPECS[11].year_offset, -1)
        self.assertEqual(
            MARGIN_TABLE_SPECS[10].product_codes, MARGIN_TABLE_SPECS[11].product_codes
        )
        self.assertNotIn("58", MARGIN_TABLE_SPECS[10].product_codes)

    def test_file_names_match_requirement(self):
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[1], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内特快专递_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[2], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_快递包裹_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[3], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内即日专递_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[4], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内标准快递_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[5], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内电商标快_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[6], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内特快专递_202511.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[10], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内电商标快_202511.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[11], _DATA_DATE),
            "边际贡献客户明细报表_合并汇总_202611.xlsx",
        )
        self.assertEqual(
            table_file_name(MARGIN_TABLE_BY_INDEX[12], _DATA_DATE),
            "边际贡献客户明细报表_合并汇总_202511.xlsx",
        )
        self.assertEqual(
            table_alias(MARGIN_TABLE_BY_INDEX[1], _DATA_DATE),
            "边际贡献客户明细报表_单项业务_国内特快专递_202611",
        )
        self.assertEqual(
            MARGIN_FILE_TEMPLATE.format(
                file_label="合并汇总", yyyymm="202611"
            ),
            "边际贡献客户明细报表_合并汇总_202611.xlsx",
        )
        names = [table_file_name(s, _DATA_DATE) for s in MARGIN_TABLE_SPECS]
        self.assertEqual(len(set(names)), 12)

    def test_output_root_and_margin_config(self):
        with _temp_dir() as root:
            self.assertEqual(
                margin_root_for_base(root),
                os.path.join(
                    root,
                    "RPA",
                    "CRM客户明细表",
                    "边际贡献客户明细报表",
                ),
            )
            config = config_for_entry(
                "margin",
                {
                    "基础文件夹路径": root,
                    "登录信息": [
                        {"用户编号": "00062616", "用户密码": "secret"}
                    ],
                    "目标邮箱": ["ops@example.com"],
                    "发件邮箱": [{"address": "sender@example.com"}],
                },
            )
            self.assertIsInstance(config, MarginConfig)
            self.assertEqual(
                config.work_dir,
                os.path.join(
                    root,
                    "RPA",
                    "CRM客户明细表",
                    "边际贡献客户明细报表",
                ),
            )
            self.assertEqual(config.user_id, "00062616")
            self.assertEqual(config.password, "secret")
            self.assertEqual(config.home_page, LOGIN_PAGE)
            self.assertEqual(config.target_emails, ("ops@example.com",))
            self.assertTrue(config.send_mail)

    def test_runner_plan_step_uses_postage_browser_url(self):
        from sudi_rpa import runner
        from sudi_rpa.platforms.crm.const import HOME_PAGE as CRM_HOME_PAGE

        with _temp_dir() as root:
            plan = runner.plan_step(
                "GN-96-2",
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
            plan_1 = runner.plan_step(
                "GN-96-1",
                {"基础文件夹路径": root, "数据日期": "2026-10-01"},
            )
        self.assertTrue(plan["continue"])
        self.assertTrue(plan["need_browser"])
        self.assertEqual(plan["browser_url"], LOGIN_PAGE)
        self.assertEqual(plan["steps"][0]["entry"], "margin")
        self.assertEqual(plan_1["browser_url"], CRM_HOME_PAGE)


class TestMarginPayloadAndParsing(unittest.TestCase):
    def test_build_offline_payload(self):
        spec = MARGIN_TABLE_BY_INDEX[1]
        payload = build_offline_payload(
            spec, _DATA_DATE, rpt_id="643", user_id="5735", item_code="zfgl"
        )
        self.assertEqual(len(payload), 44)
        self.assertEqual(payload["hid_clctOrgCode"], "'100000'")
        self.assertEqual(payload["clctOrgCodeId"], "中国")
        self.assertEqual(payload["hid_productCode"], "'51'")
        self.assertEqual(payload["productCodeId"], "国内特快专递")
        self.assertEqual(payload["monthCode_start"], "2026-11")
        self.assertEqual(payload["monthCode_end"], "2026-11")
        self.assertEqual(payload["rptId"], "643")
        self.assertEqual(payload["userId"], "5735")
        self.assertEqual(payload["itemCode"], "zfgl")
        self.assertEqual(
            payload["aliasRptName"],
            "边际贡献客户明细报表_单项业务_国内特快专递_202611",
        )
        self.assertEqual(payload["formatType"], "0.0001")
        self.assertEqual(payload["nullField"], "NULL")
        self.assertEqual(payload["rptIdx"], ",".join(RPT_IDX_FIELDS))
        self.assertEqual(payload["rptDim"], ",".join(RPT_DIM_FIELDS))
        self.assertEqual(payload["cust_grade"], "")
        self.assertEqual(payload["is_agriculture_prd"], "")

    def test_build_offline_payload_yoy_and_combined(self):
        yoy = build_offline_payload(
            MARGIN_TABLE_BY_INDEX[6], _DATA_DATE,
            user_id="5735",
        )
        self.assertEqual(yoy["monthCode_start"], "2025-11")
        self.assertEqual(yoy["monthCode_end"], "2025-11")
        self.assertEqual(yoy["hid_productCode"], "'51'")
        self.assertEqual(
            yoy["aliasRptName"],
            "边际贡献客户明细报表_单项业务_国内特快专递_202511",
        )
        combined = build_offline_payload(
            MARGIN_TABLE_BY_INDEX[11], _DATA_DATE,
            user_id="5735",
        )
        self.assertEqual(combined["hid_productCode"], "'51','62','63','64'")
        self.assertEqual(
            combined["productCodeId"],
            "国内特快专递,国内即日专递,国内标准快递,国内电商标快",
        )
        self.assertEqual(
            combined["aliasRptName"],
            "边际贡献客户明细报表_合并汇总_202611",
        )
        combined_yoy = build_offline_payload(
            MARGIN_TABLE_BY_INDEX[12], _DATA_DATE,
            user_id="5735",
        )
        self.assertEqual(combined_yoy["monthCode_start"], "2025-11")

    @unittest.skipUnless(_TRIGGER_HAR.is_file(), "缺少触发下载 HAR")
    def test_payload_matches_recorded_har(self):
        har = json.loads(_TRIGGER_HAR.read_text(encoding="utf-8-sig"))
        mapping = {
            "表3": "single_jiri",
            "表4": "single_standard",
            "表5": "single_ecommerce",
            "表11": "combined",
        }
        checked = 0
        for entry in har["log"]["entries"]:
            req = entry["request"]
            if "offLineDownLoad" not in req["url"]:
                continue
            recorded = dict(
                parse_qsl(req["postData"]["text"], keep_blank_values=True)
            )
            alias = recorded["aliasRptName"]
            key = next(
                value for marker, value in mapping.items()
                if alias.endswith("-" + marker)
            )
            ours = build_offline_payload(
                MARGIN_TABLE_BY_KEY[key],
                _DATA_DATE,
                rpt_id=recorded["rptId"],
                user_id=recorded["userId"],
                item_code=recorded["itemCode"],
            )
            for name, value in recorded.items():
                if name == "aliasRptName":
                    continue
                self.assertEqual(ours.get(name), value, (key, name))
            self.assertEqual(set(ours), set(recorded))
            checked += 1
        self.assertEqual(checked, 4)

    def test_parse_recorded_task_list(self):
        if not _LIST_HAR.is_file():
            self.skipTest("缺少离线下载列表 HAR")
        har = json.loads(_LIST_HAR.read_text(encoding="utf-8-sig"))
        text = har["log"]["entries"][62]["response"]["content"]["text"]
        tasks = parse_task_list(text)
        self.assertEqual(len(tasks), 10)
        self.assertEqual(parse_task_total(text), 2509)
        self.assertEqual(parse_task_page_size(text), 10)
        by_name = {task.filename: task for task in tasks}
        ready = next(
            task for name, task in by_name.items()
            if "表3_5735_" in name
        )
        self.assertEqual(ready.status, "已下载")
        self.assertEqual(ready.sid, "368452")
        running = next(
            task for name, task in by_name.items()
            if "表11_5735_" in name
        )
        self.assertEqual(running.status, "下载中")
        self.assertEqual(running.sid, "")
        failed = next(
            task for name, task in by_name.items()
            if "表8_5735_" in name
        )
        self.assertEqual(failed.status, "下载失败")
        self.assertIn("下载无数据", failed.description)

    def test_parse_small_task_list_fixture(self):
        alias = "边际贡献客户明细报表_单项业务_国内特快专递_202611"
        html = f"""
        <html><body>
        <form id="form"><input name="fileName"></form>
        <table><tr>
          <th>编号</th><th>文件名</th><th>任务状态</th><th>失效时间</th>
          <th>下载进度(%)</th><th>创建时间</th><th>完成时间</th>
          <th>描述</th><th>管理</th>
        </tr>
        <tr><td>1</td><td>{alias}_5735_20261230113301.xlsx</td>
          <td><span>已下载</span></td><td>2027-01-06</td><td>100.0</td>
          <td>2026-12-30 11:33:01</td><td>2026-12-30 11:34:01</td><td></td>
          <td><input type="button" value="下载" onclick="download(1001)"/></td></tr>
        <tr><td>2</td><td>{alias}_5735_20261230113302.xlsx</td>
          <td><span>下载中</span></td><td>2027-01-06</td><td>50.0</td>
          <td>2026-12-30 11:33:02</td><td></td><td></td>
          <td><input type="button" value="下载" class="disable"/></td></tr>
        </table>
        <script>$("#pagion").ui_pn({{count:2,size:10,page:1}});</script>
        </body></html>
        """
        tasks = parse_task_list(html)
        self.assertEqual(len(tasks), 2)
        self.assertEqual(tasks[0].status, "已下载")
        self.assertEqual(tasks[0].sid, "1001")
        self.assertEqual(tasks[1].status, "下载中")
        self.assertEqual(tasks[1].sid, "")
        self.assertEqual(parse_task_total(html), 2)
        self.assertEqual(parse_task_page_size(html), 10)

    def test_alias_matching_and_action(self):
        alias = table_alias(MARGIN_TABLE_BY_INDEX[1], _DATA_DATE)
        good = alias + "_5735_20261230113301.xlsx"
        self.assertTrue(matches_task_alias(good, alias, "5735"))
        self.assertFalse(matches_task_alias(good, alias, "9999"))
        self.assertFalse(matches_task_alias(good.replace(".xlsx", ".xls"), alias, "5735"))
        self.assertFalse(
            matches_task_alias(
                table_alias(MARGIN_TABLE_BY_INDEX[2], _DATA_DATE)
                + "_5735_20261230113301.xlsx",
                alias,
                "5735",
            )
        )
        ready_old = OfflineTask(
            seq=1, filename=good, status="已下载", sid="11",
            created_at="2026-12-30 11:00:00",
        )
        ready_new = OfflineTask(
            seq=2, filename=good, status="已下载", sid="22",
            created_at="2026-12-30 12:00:00",
        )
        running = OfflineTask(
            seq=3, filename=good, status="下载中",
        )
        failed = OfflineTask(
            seq=4, filename=good, status="下载失败",
            description="下载无数据",
        )
        action, task = decide_task_action([ready_old, ready_new, running, failed])
        self.assertEqual(action, "download")
        self.assertIsNotNone(task)
        self.assertEqual(task.sid, "22")
        self.assertEqual(decide_task_action([running])[0], "wait")
        self.assertEqual(decide_task_action([failed])[0], "trigger")
        self.assertEqual(decide_task_action([])[0], "trigger")

    def test_offline_list_url(self):
        url = offline_list_url(_INFO)
        self.assertIn("10.3.51.208:8002/pcsChild/task/list?", url)
        self.assertIn("itemCode=zfgl", url)
        self.assertIn("alos_userId=5735", url)

    def test_find_matching_tasks_filters_and_pages(self):
        alias = table_alias(MARGIN_TABLE_BY_INDEX[1], _DATA_DATE)
        good = OfflineTask(
            seq=2, filename=alias + "_5735_20261230113301.xlsx",
            status="已下载", sid="22",
        )
        other = OfflineTask(
            seq=3, filename=alias + "_9999_20261230113301.xlsx",
            status="已下载", sid="33",
        )
        page1 = ([other], 20, 10)
        page2 = ([good], 20, 10)
        with mock.patch(
            "sudi_rpa.scenarios.gn_96._margin_export.list_tasks_page",
            side_effect=[page1, page2],
        ) as lister:
            result = find_matching_tasks(alias, _INFO)
        self.assertEqual(lister.call_count, 2)
        self.assertEqual([t.sid for t in result], ["22"])


class TestMarginValidationAndFiles(unittest.TestCase):
    def test_fake_xlsx_validation(self):
        with _temp_dir() as folder:
            spec = MARGIN_TABLE_BY_INDEX[1]
            path = table_path(folder, spec, _DATA_DATE)
            _write_fake_margin_xlsx(path, spec, _DATA_DATE)
            self.assertTrue(is_valid_table_xlsx(path, spec, _DATA_DATE))
            self.assertFalse(
                is_valid_table_xlsx(path, MARGIN_TABLE_BY_INDEX[2], _DATA_DATE)
            )
            self.assertFalse(
                is_valid_table_xlsx(path, spec, "2026-12-01")
            )
            reasons = validate_table_xlsx(
                path, MARGIN_TABLE_BY_INDEX[2], _DATA_DATE
            )
            self.assertTrue(any("产品种类" in reason for reason in reasons))
            with open(path, "wb") as handle:
                handle.write(b"not a zip")
            self.assertFalse(is_valid_table_xlsx(path, spec, _DATA_DATE))
            self.assertFalse(
                is_valid_table_xlsx(
                    os.path.join(folder, "missing.xlsx"), spec, _DATA_DATE
                )
            )

    def test_real_sample_workbook_validation(self):
        if not _SOURCE.is_dir():
            self.skipTest("缺少 GN96-2 录制目录")
        for index, pattern in (
            (3, "*表3_*.xlsx"),
            (4, "*表4_*.xlsx"),
            (5, "*表5_*.xlsx"),
        ):
            paths = glob.glob(str(_SOURCE / pattern))
            if not paths:
                continue
            self.assertEqual(
                validate_table_xlsx(
                    paths[0], MARGIN_TABLE_BY_INDEX[index], _DATA_DATE
                ),
                [],
                pattern,
            )

    def test_tables_complete_and_missing(self):
        with _temp_dir() as root:
            paths = _write_all_margin_tables(root, _DATA_DATE)
            self.assertTrue(tables_complete(root, _DATA_DATE))
            self.assertEqual(missing_tables(root, _DATA_DATE), [])
            os.remove(paths[0])
            self.assertFalse(tables_complete(root, _DATA_DATE))
            self.assertEqual(
                [s.key for s in missing_tables(root, _DATA_DATE)],
                [MARGIN_TABLE_BY_INDEX[1].key],
            )

    def test_clear_scene_outputs_for_manual_rerun(self):
        with _temp_dir() as root:
            paths = _write_all_margin_tables(root, _DATA_DATE)
            other = "2026-12-01"
            other_paths = _write_all_margin_tables(root, other)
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
                self.assertFalse(os.path.exists(flags[(_DATA_DATE, name)]))
                self.assertTrue(os.path.exists(flags[(other, name)]))
            self.assertFalse(os.path.exists(paths[0]))
            self.assertTrue(os.path.isfile(other_paths[0]))
            self.assertTrue(tables_complete(root, other))

    def test_margin_handler_mail_is_reminder_only(self):
        with _temp_dir() as root:
            _write_all_margin_tables(root, _DATA_DATE)
            handler = Gn96MarginHandler(
                data_date=_DATA_DATE,
                recipients=["ops@example.com"],
                work_dir=root,
            )
            self.assertTrue(handler.is_download_complete(_DATA_DATE))
            result = handler._generate_report(
                state_dir(root, _DATA_DATE), _DATA_DATE
            )
            self.assertIsNone(result["output_path"])
            self.assertIn("12", result["messages"]["summary_message"])
            self.assertEqual(
                handler._mail_attachments(state_dir(root, _DATA_DATE), _DATA_DATE),
                [],
            )
            self.assertEqual(
                handler._mail_title(_DATA_DATE),
                "【边际贡献客户明细报表 2026年11月】",
            )
            body = handler._mail_body(_DATA_DATE)
            self.assertIn("共 12 个文件", body)
            self.assertIn("不附带文件", body)
            self.assertIn(root, body)
            self.assertIn(os.path.join(root, "2026-11"), body)
            self.assertIn(
                "边际贡献客户明细报表_合并汇总_202611.xlsx", body
            )
            self.assertIn(
                "边际贡献客户明细报表_单项业务_国内电商标快_202511.xlsx",
                body,
            )
            set_root_dir(root)
            fake = {"sent": ["ops@example.com"], "failed": []}
            with mock.patch(
                "sudi_rpa.platforms.xinyidai.handler_base.notify",
                return_value=fake,
            ) as notify:
                status = handler.send_mail(_DATA_DATE)
            self.assertEqual(status, "sent")
            payload = notify.call_args.args[0]
            self.assertEqual(payload["file_list"], [])
            self.assertEqual(payload["msg"], body)

    def test_output_is_separated_by_report_month(self):
        with _temp_dir() as root:
            spec = MARGIN_TABLE_BY_INDEX[1]
            yoy = MARGIN_TABLE_BY_INDEX[6]
            nov = table_path(root, spec, "2026-11-01")
            nov_yoy = table_path(root, yoy, "2026-11-01")
            dec = table_path(root, spec, "2026-12-01")
            self.assertEqual(os.path.dirname(nov), os.path.join(root, "2026-11"))
            self.assertEqual(
                os.path.dirname(nov_yoy), os.path.join(root, "2026-11")
            )
            self.assertEqual(
                os.path.dirname(dec), os.path.join(root, "2026-12")
            )
            self.assertNotEqual(os.path.dirname(nov), os.path.dirname(dec))

    def test_download_margin_tables_reuses_ready_and_triggers_missing(self):
        with _temp_dir() as root:
            spec_ready = MARGIN_TABLE_BY_INDEX[1]
            spec_new = MARGIN_TABLE_BY_INDEX[11]
            # 其它 10 张先写好，使 missing 恰为这两张。
            for spec in MARGIN_TABLE_SPECS:
                if spec.key in (spec_ready.key, spec_new.key):
                    continue
                _write_fake_margin_xlsx(
                    table_path(root, spec, _DATA_DATE), spec, _DATA_DATE
                )
            alias_ready = table_alias(spec_ready, _DATA_DATE)
            alias_new = table_alias(spec_new, _DATA_DATE)
            triggered = {"new": False}

            def fake_find(alias, info):
                if alias == alias_ready:
                    return [
                        OfflineTask(
                            seq=10,
                            filename=alias_ready
                            + "_5735_20261230113301.xlsx",
                            status="已下载",
                            sid="111",
                            created_at="2026-12-30 11:33:01",
                        )
                    ]
                if alias == alias_new and triggered["new"]:
                    return [
                        OfflineTask(
                            seq=11,
                            filename=alias_new
                            + "_5735_20261230120000.xlsx",
                            status="已下载",
                            sid="222",
                            created_at="2026-12-30 12:00:00",
                        )
                    ]
                return []

            def fake_download(task, spec, data_date, dest):
                _write_fake_margin_xlsx(dest, spec, data_date)
                return dest

            def fake_trigger(info, spec, data_date, alias):
                self.assertEqual(spec.key, spec_new.key)
                self.assertEqual(alias, alias_new)
                self.assertTrue(triggered["new"] is False)
                triggered["new"] = True
                return {"status": 1}

            with mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export.open_offline_page",
                return_value={},
            ) as open_offline, mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export.open_report_page",
                return_value=dict(_INFO),
            ) as open_report, mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export.find_matching_tasks",
                side_effect=fake_find,
            ) as finder, mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export.download_task_file",
                side_effect=fake_download,
            ) as downloader, mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export._trigger_with_retry",
                side_effect=fake_trigger,
            ) as triggerer:
                paths = download_margin_tables(
                    _DATA_DATE, root, info=dict(_INFO)
                )
            self.assertTrue(triggered["new"])
            self.assertEqual(len(paths), 12)
            self.assertTrue(tables_complete(root, _DATA_DATE))
            self.assertEqual(triggerer.call_count, 1)
            self.assertEqual(open_report.call_count, 1)
            self.assertGreaterEqual(open_offline.call_count, 2)
            self.assertEqual(downloader.call_count, 2)
            self.assertEqual(
                sorted(call.args[0].sid for call in downloader.call_args_list),
                ["111", "222"],
            )
            self.assertGreaterEqual(finder.call_count, 3)

    def test_download_margin_tables_skips_when_all_valid(self):
        with _temp_dir() as root:
            _write_all_margin_tables(root, _DATA_DATE)
            with mock.patch(
                "sudi_rpa.scenarios.gn_96._margin_export.open_offline_page"
            ) as open_offline:
                paths = download_margin_tables(
                    _DATA_DATE, root, info=dict(_INFO)
                )
            self.assertEqual(len(paths), 12)
            open_offline.assert_not_called()

    def test_run_margin_marks_ready_when_files_complete_without_browser(self):
        import datetime as dt

        from sudi_rpa.scenarios.gn_96._disk import (
            report_month_start_for_run,
        )

        with _temp_dir() as root:
            latest = report_month_start_for_run(dt.date.today()).strftime(
                "%Y-%m-%d"
            )
            # 手工数据日期会强制重做，这里直接用默认报告月（不带 数据日期）。
            config = config_for_entry("margin", {"基础文件夹路径": root})
            _write_all_margin_tables(config.work_dir, latest)
            self.assertFalse(
                plan_need_browser("margin", {"基础文件夹路径": root})
            )
            outcomes = run_margin(config)
            self.assertEqual(len(outcomes), 1)
            self.assertTrue(outcomes[0]["ok"], outcomes[0].get("message"))
            self.assertIn("GN-96-2 完成", outcomes[0]["message"])
            self.assertEqual(outcomes[0]["ferry_status"], "skipped")


if __name__ == "__main__":
    unittest.main()
