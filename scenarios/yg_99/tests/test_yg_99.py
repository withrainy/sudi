# -*- coding: utf-8 -*-
"""YG-99 日期、落盘、取数表单、结果工作簿、通报文字与预警忽略（离线，不碰浏览器）。"""
from __future__ import annotations

import datetime as dt
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch

import openpyxl

from sudi_rpa.scenarios.yg_99._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_99._const import (
    DEMAND,
    PROVINCES,
    RESULT_TITLE,
    SCENE_NAME,
    STAGE_TARGETS,
    STEP_CODES,
    TABLE_CITY,
    TABLE_KINDS,
    TABLE_ORG,
    TABLE_PROVINCE_T1,
    TABLE_PROVINCE_T2,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_99._disk import (
    clear_scene_outputs,
    data_date_for_run,
    notice_path,
    plan_data_dates,
    previous_date,
    result_file_name,
    result_path,
    scene_day_dir,
    table_file_name,
    table_path,
    table_query_date,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_99._export import (
    export_form,
    export_tables,
    result_form,
)
from sudi_rpa.scenarios.yg_99._handler import Yg99Handler
from sudi_rpa.scenarios.yg_99._intranet import run_intranet
from sudi_rpa.scenarios.yg_99._report import (
    build_notice,
    build_report_from_folder,
    build_result_workbook,
    load_stage_targets,
    read_city_table,
    read_notice_text,
    read_org_table,
    read_province_table,
    short_province,
    validate_raw_table,
    validate_result_workbook,
)

_DATE = "2026-12-23"  # 2026-12-24 运行时的 t-1（对应录制下载文件）
_SOURCE = os.path.abspath(
    os.path.join(
        os.path.dirname(__file__),
        "..",
        "..",
        "..",
        "source_documents",
        "8482-YG99",
    )
)
_DOWNLOAD_DIR = os.path.join(_SOURCE, "网络录制及下载文件")
_SAMPLE_FILES = {
    TABLE_PROVINCE_T1: os.path.join(_DOWNLOAD_DIR, "表1.xls"),
    TABLE_PROVINCE_T2: os.path.join(_DOWNLOAD_DIR, "表2.xls"),
    TABLE_CITY: os.path.join(_DOWNLOAD_DIR, "表3.xls"),
    TABLE_ORG: os.path.join(_DOWNLOAD_DIR, "表4.xls"),
}
_SAMPLES_AVAILABLE = all(
    os.path.isfile(path) for path in _SAMPLE_FILES.values()
)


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


def _copy_current_tables(folder: str, data_date: str = _DATE) -> None:
    os.makedirs(folder, exist_ok=True)
    for kind, source in _SAMPLE_FILES.items():
        shutil.copyfile(source, table_path(folder, data_date, kind))


class TestDatesAndPlan(unittest.TestCase):
    def test_constants_and_numeric_fallback(self):
        self.assertEqual(DEMAND, "YG-99")
        self.assertEqual(SCENE_NAME, "违规投交包裹柜自提点邮件统计表取数")
        self.assertEqual(STEP_CODES["YG-99"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertIsNone(resolve_entry_nums(0))

    def test_date_helpers(self):
        self.assertEqual(yyyymmdd(_DATE), "20261223")
        self.assertEqual(
            data_date_for_run(dt.date(2026, 12, 24)), "2026-12-23"
        )
        self.assertEqual(previous_date("2026-01-01"), "2025-12-31")
        self.assertEqual(table_query_date(_DATE, TABLE_PROVINCE_T1), _DATE)
        self.assertEqual(
            table_query_date(_DATE, TABLE_PROVINCE_T2), "2026-12-22"
        )
        self.assertEqual(table_query_date(_DATE, TABLE_CITY), _DATE)
        self.assertEqual(table_query_date(_DATE, TABLE_ORG), _DATE)

    def test_file_names_follow_requirement(self):
        self.assertEqual(
            table_file_name(_DATE, TABLE_PROVINCE_T1),
            "违规投交包裹柜自提点邮件统计表（省维度t-1）20261223.xls",
        )
        self.assertEqual(
            table_file_name(_DATE, TABLE_PROVINCE_T2),
            "违规投交包裹柜自提点邮件统计表（省维度t-2）20261223.xls",
        )
        self.assertEqual(
            table_file_name(_DATE, TABLE_CITY),
            "违规投交包裹柜自提点邮件统计表（地市维度）20261223.xls",
        )
        self.assertEqual(
            table_file_name(_DATE, TABLE_ORG),
            "违规投交包裹柜自提点邮件统计表（机构维度）20261223.xls",
        )
        self.assertEqual(
            result_file_name(_DATE),
            "违规投交包裹柜自提点邮件统计_20261223.xlsx",
        )

    def test_plan_no_history_only_runs_latest_once(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)),
                ["2026-12-23"],
            )

    def test_plan_backfills_missing_days(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            for day in ("2026-12-20", "2026-12-22"):
                ready_dir = scene_day_dir(config.work_dir, day)
                os.makedirs(ready_dir, exist_ok=True)
                Path(ready_dir, "ready.flag").write_text("ready", encoding="utf-8")
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)),
                ["2026-12-21", "2026-12-23"],
            )

    def test_plan_all_ready_returns_empty(self):
        with _temp_dir() as root:
            config = config_for_entry("intranet", {"基础文件夹路径": root})
            day = dt.date(2026, 12, 14)
            while day <= dt.date(2026, 12, 23):
                ready_dir = scene_day_dir(config.work_dir, day.isoformat())
                os.makedirs(ready_dir, exist_ok=True)
                Path(ready_dir, "ready.flag").write_text("ready", encoding="utf-8")
                day += dt.timedelta(days=1)
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)), []
            )

    def test_manual_dates_sorted_and_deduped(self):
        with _temp_dir() as root:
            params = {
                "基础文件夹路径": root,
                "数据日期": "2026-12-23,2026-12-20；2026-12-23",
            }
            config = config_for_entry("intranet", params)
            self.assertEqual(
                plan_data_dates(config, today=dt.date(2026, 12, 24)),
                ["2026-12-20", "2026-12-23"],
            )

    def test_unknown_entry_rejected(self):
        with self.assertRaises(ValueError):
            config_for_entry("other", {})

    def test_clear_scene_outputs_keeps_unrelated_files(self):
        with _temp_dir() as folder:
            for kind in TABLE_KINDS:
                Path(table_path(folder, _DATE, kind)).write_text(
                    "x", encoding="utf-8"
                )
            for path in (
                result_path(folder, _DATE),
                notice_path(folder),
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
            clear_scene_outputs(folder, _DATE)
            self.assertTrue(keep.is_file())
            self.assertFalse(os.path.exists(os.path.join(folder, ".mail_sent")))
            for path in (
                result_path(folder, _DATE),
                notice_path(folder),
                os.path.join(folder, "ready.flag"),
                os.path.join(folder, "processed.flag"),
                os.path.join(folder, "downloaded.flag"),
            ):
                self.assertFalse(os.path.exists(path))
            for kind in TABLE_KINDS:
                self.assertFalse(
                    os.path.exists(table_path(folder, _DATE, kind))
                )


class TestConfig(unittest.TestCase):
    def test_config_parses_parameters_and_default_org(self):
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
            config.work_dir, os.path.join(r"D:\RPA", "YG-99")
        )
        self.assertEqual(config.root_dir, r"D:\RPA")
        self.assertEqual(config.user_id, "user")
        self.assertEqual(config.password, "pwd")
        self.assertEqual(config.org_code, "00003500")
        self.assertEqual(config.data_dates, ("2026-12-23",))
        self.assertEqual(
            config.target_emails, ("a@example.com", "b@example.com")
        )
        self.assertTrue(config.send_mail)
        self.assertEqual(config.mail, {"SMTP主机": "smtp.example.com"})

    def test_config_allows_org_override_and_injected_targets(self):
        params = {
            "基础文件夹路径": r"D:\RPA",
            "登录信息": [
                {"用户编号": "u", "用户密码": "p", "机构代码": "00003500"}
            ],
            "_target_emails": ["x@example.com"],
        }
        config = config_for_entry("intranet", params)
        self.assertEqual(config.org_code, "00003500")
        self.assertEqual(config.target_emails, ("x@example.com",))
        params["org_code"] = "00009999"
        self.assertEqual(
            config_for_entry("intranet", params).org_code, "00009999"
        )


class TestExportForms(unittest.TestCase):
    def test_result_form_province_t1_matches_har(self):
        form = result_form(_DATE, TABLE_PROVINCE_T1)
        self.assertEqual(form["buOrgCode"], "00003500")
        self.assertEqual(form["orgLevel"], "02")
        self.assertEqual(form["statisticsDateStart"], "20261223")
        self.assertEqual(form["statisticsDateEnd"], "20261223")
        self.assertEqual(form["tjrqStart"], "2026-12-23")
        self.assertEqual(form["dateEnd"], "2026-12-23")
        self.assertEqual(form["monthdateStart"], "2026-11")
        self.assertEqual(form["yeardateStart"], "2025")
        self.assertEqual(form["yjzl"], ["402", "400", "403", "404"])
        self.assertEqual(form["statisticsLevel"], "03")
        self.assertEqual(form["selfType"], "2")
        self.assertEqual(form["statisticsType"], "2")
        self.assertEqual(form["isDetail"], "1")
        self.assertEqual(form["isShowCompany"], "0")
        self.assertEqual(form["reportType"], "1")
        self.assertNotIn("cityOrgCode", form)

    def test_result_form_t2_uses_previous_day(self):
        form = result_form(_DATE, TABLE_PROVINCE_T2)
        self.assertEqual(form["statisticsDateStart"], "20261222")
        self.assertEqual(form["tjrqStart"], "2026-12-22")
        self.assertEqual(form["statisticsLevel"], "03")
        self.assertEqual(form["monthdateStart"], "2026-11")

    def test_result_form_city_and_org_hierarchy_fields(self):
        city = result_form(_DATE, TABLE_CITY)
        self.assertEqual(city["statisticsLevel"], "04")
        self.assertEqual(city["cityOrgCode"], "")
        self.assertNotIn("districtOrgCode", city)
        org = result_form(_DATE, TABLE_ORG)
        self.assertEqual(org["statisticsLevel"], "06")
        self.assertEqual(org["districtOrgCode"], "")
        self.assertEqual(org["code"], "")

    def test_export_form_fields(self):
        for kind, level in (
            (TABLE_PROVINCE_T1, "03"),
            (TABLE_PROVINCE_T2, "03"),
            (TABLE_CITY, "04"),
            (TABLE_ORG, "06"),
        ):
            form = export_form(_DATE, kind)
            self.assertEqual(form["statisticsLevel"], level)
            self.assertEqual(form["yjzl"], "402,400,403,404")
            self.assertEqual(form["statisticsType"], "2")
            self.assertEqual(form["reportType"], "1")
            self.assertEqual(form["isDetail"], "1")
            self.assertEqual(form["isShowCompany"], "0")
            self.assertEqual(form["selfType"], "2")
            self.assertEqual(form["isDate"], "0")
            self.assertNotIn("buOrgCode", form)
        self.assertEqual(
            export_form(_DATE, TABLE_PROVINCE_T2)["statisticsDateStart"],
            "20261222",
        )
        self.assertEqual(
            export_form(_DATE, TABLE_PROVINCE_T1)["tjrqEnd"], "2026-12-23"
        )

    def test_single_table_retry_three_times(self):
        from sudi_rpa.scenarios.yg_99 import _export

        with _temp_dir() as folder:
            with patch(
                "sudi_rpa.scenarios.yg_99._export._export_once",
                side_effect=RuntimeError("boom"),
            ) as export_mock, patch(
                "sudi_rpa.scenarios.yg_99._export.time.sleep"
            ), patch(
                "sudi_rpa.scenarios.yg_99._export.RETRY_PAUSE_SEC", 0
            ):
                with self.assertRaises(RuntimeError):
                    _export._download_with_retry(
                        _DATE, TABLE_PROVINCE_T1, folder
                    )
            self.assertEqual(export_mock.call_count, 3)

    def test_single_table_retry_recovers_on_third_attempt(self):
        from sudi_rpa.scenarios.yg_99 import _export

        with _temp_dir() as folder:
            with patch(
                "sudi_rpa.scenarios.yg_99._export._export_once",
                side_effect=[RuntimeError("a"), RuntimeError("b"), None],
            ) as export_mock, patch(
                "sudi_rpa.scenarios.yg_99._export.time.sleep"
            ), patch(
                "sudi_rpa.scenarios.yg_99._export.is_valid_download_file",
                return_value=True,
            ), patch(
                "sudi_rpa.scenarios.yg_99._export.validate_raw_table",
                return_value=[],
            ):
                dest = _export._download_with_retry(
                    _DATE, TABLE_PROVINCE_T1, folder
                )
            self.assertEqual(export_mock.call_count, 3)
            self.assertEqual(dest, table_path(folder, _DATE, TABLE_PROVINCE_T1))

    def test_export_tables_skips_all_valid_without_browser(self):
        with _temp_dir() as folder:
            with patch(
                "sudi_rpa.scenarios.yg_99._export.validate_raw_table",
                return_value=[],
            ), patch(
                "sudi_rpa.scenarios.yg_99._export._open_list_page"
            ) as open_mock:
                paths = export_tables(_DATE, folder)
            open_mock.assert_not_called()
            self.assertEqual(
                [os.path.basename(path) for path in paths],
                [table_file_name(_DATE, kind) for kind in TABLE_KINDS],
            )


@unittest.skipUnless(_SAMPLES_AVAILABLE, "缺少 source_documents 12/23 下载样例")
class TestReportCurrentData(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._tmp_ctx = _temp_dir()
        cls.parent = cls._tmp_ctx.__enter__()
        cls.day_dir = scene_day_dir(cls.parent, _DATE)
        _copy_current_tables(cls.day_dir)
        cls.result = build_report_from_folder(cls.day_dir, _DATE)
        cls.wb = openpyxl.load_workbook(
            cls.result.output_path, data_only=False
        )
        cls.ws = cls.wb.worksheets[0]

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()
        cls._tmp_ctx.__exit__(None, None, None)

    def test_raw_tables_validate_and_complete(self):
        for kind in TABLE_KINDS:
            path = table_path(self.day_dir, _DATE, kind)
            self.assertEqual(validate_raw_table(path, kind, _DATE), [])
        self.assertTrue(tables_complete(self.day_dir, _DATE))
        # 日期不符要能被发现（表1 是 12/23，按 12/24 校验应报统计日期不符）
        reasons = validate_raw_table(
            table_path(self.day_dir, _DATE, TABLE_PROVINCE_T1),
            TABLE_PROVINCE_T1,
            "2026-12-24",
        )
        self.assertTrue(any("统计日期不符" in item for item in reasons))

    def test_loaded_stage_targets_from_template(self):
        targets = load_stage_targets()
        self.assertEqual(len(targets), 31)
        self.assertEqual(sum(targets.values()), 9040)
        self.assertEqual(targets["浙江"], 1500)
        self.assertEqual(targets["广东"], 1500)
        self.assertEqual(targets["西藏"], 40)

    def test_stats_and_rankings(self):
        stats = self.result.stats
        self.assertEqual(stats["province_rows"], 31)
        self.assertEqual(stats["total_current"], 16137)
        self.assertEqual(stats["total_previous"], 15437)
        self.assertEqual(stats["total_diff"], 700)
        self.assertEqual(stats["total_target"], 9040)
        self.assertEqual(
            stats["top_province"],
            ["广东", "浙江", "江苏", "河北", "福建", "安徽", "湖北", "河南", "重庆", "湖南"],
        )
        self.assertEqual(
            stats["top_city"],
            [
                "浙江杭州市",
                "江苏苏州市",
                "广东深圳市",
                "广东广州市",
                "福建泉州市",
                "湖北武汉市",
                "湖南长沙市",
                "浙江嘉兴市",
                "河南郑州市",
                "四川成都市",
            ],
        )
        self.assertEqual(
            stats["top_org"][:5],
            [
                "湖北省武汉市江岸多福路揽投部",
                "广东省深圳市前海诺德揽投部",
                "浙江省杭州市拱墅北湖墅专业揽投部",
                "浙江省杭州市拱墅北祥符专业揽投部",
                "天津市津南区双港直投中心",
            ],
        )

    def test_notice_five_parts(self):
        self.assertEqual(
            self.result.part1,
            "【运营管理部—特快邮件擅自投交自提点】\n"
            "2026年12月23日，全网特快邮件擅自投交自提点邮件共计16137件，"
            "环比昨日增加700件。",
        )
        self.assertEqual(
            self.result.part2,
            "❗❗❗特快擅自投交自提点突出省份："
            "广东（2000件）、浙江（1811件）、江苏（1369件）、河北（712件）、"
            "福建（661件）、安徽（636件）、湖北（626件）、河南（571件）、"
            "重庆（565件）、湖南（544件）；",
        )
        self.assertEqual(
            self.result.part3,
            "❗❗❗特快擅自投交自提点突出地市："
            "浙江杭州市（730件）、江苏苏州市（482件）、广东深圳市（397件）、"
            "广东广州市（396件）、福建泉州市（333件）、湖北武汉市（317件）、"
            "湖南长沙市（251件）、浙江嘉兴市（208件）、河南郑州市（203件）、"
            "四川成都市（188件）；",
        )
        self.assertEqual(
            self.result.part4,
            "❗❗❗特快擅自投交自提点突出机构："
            "湖北省武汉市江岸多福路揽投部（110件）、广东省深圳市前海诺德揽投部（99件）、"
            "浙江省杭州市拱墅北湖墅专业揽投部（91件）、浙江省杭州市拱墅北祥符专业揽投部（61件）、"
            "天津市津南区双港直投中心（45件）、广东省揭阳市城区火车站揽投部（39件）、"
            "浙江省杭州市西湖北蒋村专业揽投部（36件）、浙江省杭州市钱塘高沙专业揽投部（30件）、"
            "重庆市大渡口区九宫庙揽投部（29件）、四川省成都市吉瑞三路揽投部（29件）；",
        )
        self.assertEqual(
            self.result.part5,
            "请广东、浙江、江苏、河北、福建、安徽、湖北、河南、重庆、湖南等省终端管理组"
            "要针对特快邮件不预约、不上门、虚假签收等违规问题，重点督办问题机构规范投递作业，"
            "特快邮件要严格落实电话预约，按址投递，揽投员日常要及时接听客户电话，"
            "按客户要求处理投递邮件，确保投递服务质量。",
        )
        self.assertEqual(
            self.result.notice_text,
            "\n".join(
                [
                    self.result.part1,
                    self.result.part2,
                    self.result.part3,
                    self.result.part4,
                    self.result.part5,
                ]
            ),
        )
        self.assertNotIn("预警", self.result.notice_text)

    def test_city_ranking_excludes_municipalities(self):
        cities = read_city_table(table_path(self.day_dir, _DATE, TABLE_CITY))
        self.assertEqual(len(cities), 363)
        for name in ("北京市", "上海市", "天津市", "重庆市"):
            self.assertNotIn(name, [item.city for item in cities[:0]])
        from sudi_rpa.scenarios.yg_99._report import _top_city_items

        for name, _qty in _top_city_items(cities):
            for municipality in ("北京", "上海", "天津", "重庆"):
                self.assertFalse(name.startswith(municipality))

    def test_workbook_layout_and_stage_targets(self):
        ws = self.ws
        self.assertEqual(ws["A1"].value, RESULT_TITLE)
        self.assertEqual(ws["B2"].value, "省份")
        self.assertEqual(ws["C2"].value, "12月23日")
        self.assertEqual(ws["D2"].value, "12月22日")
        self.assertEqual(ws["E2"].value, "环比")
        self.assertEqual(ws["F2"].value, "阶段目标")
        self.assertEqual(ws["G2"].value, "距阶段目标差")
        self.assertEqual(ws.max_row, 35)
        self.assertEqual(ws.max_column, 7)
        self.assertEqual(
            sorted(str(item) for item in ws.merged_cells.ranges),
            ["A1:G1", "A35:G35"],
        )
        # 31 省按 t-1 降序，序号 1..31。
        values = []
        for index, row in enumerate(range(3, 34), start=1):
            self.assertEqual(ws.cell(row, 1).value, index)
            self.assertIn(ws.cell(row, 2).value, [short_province(p) for p in PROVINCES])
            values.append(ws.cell(row, 3).value)
            self.assertIsInstance(ws.cell(row, 3).value, int)
            self.assertIsInstance(ws.cell(row, 4).value, int)
            self.assertEqual(ws.cell(row, 5).value, "=C%d-D%d" % (row, row))
            self.assertEqual(ws.cell(row, 7).value, "=C%d-F%d" % (row, row))
            target = ws.cell(row, 6).value
            self.assertEqual(target, STAGE_TARGETS[ws.cell(row, 2).value])
        self.assertEqual(values, sorted(values, reverse=True))
        self.assertEqual(ws["A3"].value, 1)
        self.assertEqual(ws["B3"].value, "广东")
        self.assertEqual(ws["C3"].value, 2000)
        self.assertEqual(ws["D3"].value, 1678)
        self.assertEqual(ws["F3"].value, 1500)
        self.assertEqual(ws["B4"].value, "浙江")
        self.assertEqual(ws["C4"].value, 1811)
        self.assertEqual(ws["D4"].value, 1628)
        self.assertEqual(ws["F4"].value, 1500)
        # 阶段目标随省份移动：广西在模板中排第 20，现数据下仍取 140。
        guangxi_row = next(
            row for row in range(3, 34) if ws.cell(row, 2).value == "广西"
        )
        self.assertEqual(ws.cell(guangxi_row, 6).value, 140)
        # 北京/上海等地同理。
        for row in range(3, 34):
            province = ws.cell(row, 2).value
            if province == "北京":
                self.assertEqual(ws.cell(row, 6).value, 160)
            if province == "西藏":
                self.assertEqual(ws.cell(row, 6).value, 40)

    def test_total_row_and_formulas(self):
        ws = self.ws
        self.assertEqual(ws["A34"].value, "合计")
        self.assertIsNone(ws["B34"].value)
        self.assertEqual(ws["C34"].value, 16137)
        self.assertEqual(ws["D34"].value, 15437)
        self.assertEqual(ws["E34"].value, "=C34-D34")
        self.assertEqual(ws["F34"].value, 9040)
        self.assertEqual(ws["G34"].value, "=C34-F34")
        self.assertEqual(sum(ws.cell(r, 3).value for r in range(3, 34)), 16137)
        self.assertEqual(sum(ws.cell(r, 4).value for r in range(3, 34)), 15437)
        self.assertEqual(sum(ws.cell(r, 6).value for r in range(3, 34)), 9040)
        self.assertTrue(str(ws["A35"].value).startswith("路径："))

    def test_workbook_style_and_validation(self):
        ws = self.ws
        self.assertEqual(ws["A1"].font.name, "微软雅黑")
        self.assertEqual(ws["A1"].font.sz, 14)
        self.assertTrue(ws["A1"].font.b)
        self.assertEqual(ws["A2"].fill.fill_type, "solid")
        self.assertEqual(ws["C3"].border.left.style, "thin")
        self.assertEqual(ws.column_dimensions["G"].width, 22.3666666666667)
        self.assertEqual(validate_result_workbook(self.result.output_path, _DATE), [])
        bad = validate_result_workbook(self.result.output_path, "2026-12-24")
        self.assertTrue(bad)
        self.assertTrue(
            any("日期表头不符" in item for item in bad)
        )

    def test_build_notice_from_paths_and_result_file_alias(self):
        tables = {
            kind: table_path(self.day_dir, _DATE, kind) for kind in TABLE_KINDS
        }
        self.assertEqual(
            build_notice(_DATE, tables), self.result.notice_text
        )
        another_root = self.parent + "_alias"
        try:
            os.makedirs(another_root)
            day_dir = os.path.join(another_root, _DATE)
            _copy_current_tables(day_dir)
            output = build_result_workbook(day_dir, _DATE)
            self.assertEqual(output, result_path(day_dir, _DATE))
            self.assertTrue(os.path.isfile(output))
        finally:
            shutil.rmtree(another_root, ignore_errors=True)

    def test_validate_raw_helpers_read_tables(self):
        t1 = read_province_table(
            table_path(self.day_dir, _DATE, TABLE_PROVINCE_T1)
        )
        t2 = read_province_table(
            table_path(self.day_dir, _DATE, TABLE_PROVINCE_T2)
        )
        self.assertEqual(len(t1), 31)
        self.assertEqual(len(t2), 31)
        self.assertEqual(sum(row.violation for row in t1), 16137)
        self.assertEqual(sum(row.violation for row in t2), 15437)
        cities = read_city_table(table_path(self.day_dir, _DATE, TABLE_CITY))
        orgs = read_org_table(table_path(self.day_dir, _DATE, TABLE_ORG))
        self.assertEqual(len(cities), 363)
        self.assertGreater(len(orgs), 28000)
        self.assertEqual(
            next(row for row in orgs if row.org_name.startswith("武汉市江岸") and row.violation == 110).display,
            "湖北省武汉市江岸多福路揽投部",
        )


@unittest.skipUnless(_SAMPLES_AVAILABLE, "缺少 source_documents 12/23 下载样例")
class TestHandlerMail(unittest.TestCase):
    def test_process_writes_result_notice_and_mail_parts(self):
        with _temp_dir() as work_dir:
            day_dir = scene_day_dir(work_dir, _DATE)
            _copy_current_tables(day_dir)
            handler = Yg99Handler(
                data_date=_DATE,
                recipients=["x@example.com"],
                work_dir=work_dir,
            )
            self.assertTrue(handler.is_download_complete(_DATE))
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
                "运营管理部—违规投交包裹柜自提点（2026年12月23日）",
            )
            attachments = handler._mail_attachments(day_dir, _DATE)
            self.assertEqual(
                [os.path.basename(path) for path in attachments],
                [result_file_name(_DATE)]
                + [table_file_name(_DATE, kind) for kind in TABLE_KINDS],
            )
            # 第二个 handler 模拟 processed.flag 已存在后的补发邮件：仍能回读正文。
            resend = Yg99Handler(
                data_date=_DATE,
                recipients=["x@example.com"],
                work_dir=work_dir,
            )
            self.assertEqual(resend._mail_body(_DATE), body)
            self.assertIsNone(resend.process_result["output_path"])


class TestIgnoreWarningMail(unittest.TestCase):
    def test_failure_returns_outcome_and_sends_no_warning_mail(self):
        with _temp_dir() as base:
            work_dir = os.path.join(base, "YG-99")
            config = IntranetConfig(
                work_dir=work_dir,
                root_dir=base,
                data_dates=(_DATE,),
                target_emails=("x@example.com",),
                send_mail=True,
            )
            with patch(
                "sudi_rpa.scenarios.yg_99._intranet.ensure_logged_in",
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


if __name__ == "__main__":
    unittest.main()
