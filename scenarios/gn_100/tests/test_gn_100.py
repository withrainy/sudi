# -*- coding: utf-8 -*-
"""GN-100 量收日报（日期规划 / 页面导出表读取 / 月度累计结果表）。"""
from __future__ import annotations

import datetime as dt
import json
import os
import shutil
import unittest
import uuid
from contextlib import contextmanager
from unittest.mock import patch

import openpyxl

from sudi_rpa import contracts
from sudi_rpa.scenarios.gn_100 import (
    FERRY_KEY,
    FERRY_MAIL_EARLIEST,
    ferry_feishu,
)
from sudi_rpa.scenarios.gn_100._config import config_for_entry
from sudi_rpa.scenarios.gn_100._const import (
    DATA1,
    DATA2,
    ORG_CODE,
    STEP_CODES,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.gn_100._disk import (
    date_cn,
    find_previous_result,
    is_ready,
    plan_data_dates,
    raw_path,
    result_file_name,
    result_path,
    run_date_for_data_date,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_100._handler import Gn100Handler
from sudi_rpa.scenarios.gn_100._image import result_sheet_and_range
from sudi_rpa.scenarios.gn_100._page import (
    build_query_config,
    extract_access_url,
    report_url,
)
from sudi_rpa.scenarios.gn_100._report import (
    build_result_file,
    display_values,
    raw_files_complete,
    read_raw_xlsx,
    template_path,
)

_ROOT = os.path.abspath(
    os.path.join(os.path.dirname(os.path.realpath(__file__)), "..", "..", "..")
)
_BASE = os.path.join(
    _ROOT,
    "source_documents",
    "8476-GN100",
    "网络录制及下载文件",
)
_XLSX1 = os.path.join(_BASE, "业务分析-基本分析报表-按产品-日报-全国.xlsx")
_XLSX2 = os.path.join(_BASE, "业务分析-基本分析报表-按产品-日报-全国 (1).xlsx")
_HOP1_HAR = os.path.join(_BASE, "10.4.188.1（第一跳）.har")
_SAMPLE_AVAILABLE = os.path.isfile(_XLSX1) and os.path.isfile(_XLSX2)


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


class TestDatesAndPlan(unittest.TestCase):
    def test_step_codes(self):
        self.assertEqual(STEP_CODES["GN-100"], "intranet")
        self.assertEqual(resolve_entry_nums(1), "intranet")
        self.assertEqual(ORG_CODE, "00003500")

    def test_report_url_carries_viewlet_and_user_code(self):
        url = report_url("zhouyuan777")
        self.assertEqual(
            url,
            "http://10.2.99.234:8800/webroot/decision/view/report"
            "?viewlet=ycyt_ls%2Fls_ywfx_base_analysis_day.cpt"
            "&user_code=zhouyuan777",
        )

    @unittest.skipUnless(os.path.isfile(_HOP1_HAR), "缺少第一跳录制文件")
    def test_first_hop_extract_access_url(self):
        with open(_HOP1_HAR, "r", encoding="utf-8") as handle:
            har = json.load(handle)
        text = har["log"]["entries"][0]["response"]["content"]["text"]
        url = extract_access_url(text)
        self.assertTrue(url.startswith("http://10.5.136.19//?"))
        self.assertIn("jdptOrgCode=00003500", url)
        self.assertIn("jdptSign=", url)

    def test_result_names_use_run_day(self):
        self.assertEqual(run_date_for_data_date("2026-12-20"), "2026-12-21")
        self.assertEqual(date_cn("2026-12-21"), "12月21日")
        self.assertEqual(
            result_file_name(DATA1, "2026-12-20"),
            "1.特快业务TOP8省量收日通报（12月21日）.xlsx",
        )
        self.assertEqual(
            result_file_name(DATA2, "2026-12-20"),
            "2.快包TOP6省份量价表（12月21日）.xlsx",
        )

    def test_result_image_range_from_templates(self):
        self.assertEqual(
            result_sheet_and_range(template_path(DATA1)),
            ("展示表（新）", "C4:V38"),
        )
        self.assertEqual(
            result_sheet_and_range(template_path(DATA2)),
            ("展示表（新）", "C4:Q38"),
        )

    def test_plan_no_history_only_latest(self):
        with _temp_dir() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "登录信息": [
                    {
                        "用户编号": "zhouyuan777",
                        "用户密码": "pwd",
                        "机构代码": "00003500",
                    }
                ],
                "目标邮箱": ["a@b.com"],
            }
            config = config_for_entry("intranet", params)
            self.assertEqual(config.user_id, "zhouyuan777")
            self.assertEqual(config.report_user_code, "zhouyuan777")
            self.assertEqual(config.org_code, "00003500")
            dates = plan_data_dates(
                config, today=dt.date(2026, 12, 21)
            )
            self.assertEqual(dates, ["2026-12-20"])

    def test_plan_backfill_missing_days(self):
        with _temp_dir() as tmp:
            params = {"基础文件夹路径": tmp}
            config = config_for_entry("intranet", params)
            ready_dir = scene_day_dir(config.work_dir, "2026-12-18")
            os.makedirs(ready_dir, exist_ok=True)
            open(os.path.join(ready_dir, "ready.flag"), "w").close()
            self.assertTrue(is_ready(config.work_dir, "2026-12-18"))
            dates = plan_data_dates(
                config, today=dt.date(2026, 12, 21)
            )
            self.assertEqual(dates, ["2026-12-19", "2026-12-20"])

    def test_plan_manual_sorted(self):
        with _temp_dir() as tmp:
            params = {
                "基础文件夹路径": tmp,
                "数据日期": "2026-12-20,2026-12-19",
            }
            config = config_for_entry("intranet", params)
            dates = plan_data_dates(
                config, today=dt.date(2026, 12, 21)
            )
            self.assertEqual(dates, ["2026-12-19", "2026-12-20"])

    def test_previous_month_base_skipped(self):
        with _temp_dir() as tmp:
            day19 = scene_day_dir(tmp, "2026-11-30")
            os.makedirs(day19, exist_ok=True)
            path = result_path(day19, DATA1, "2026-11-30")
            with open(path, "wb") as handle:
                handle.write(b"x")
            self.assertIsNone(
                find_previous_result(tmp, DATA1, "2026-12-01")
            )


class TestQueryConfig(unittest.TestCase):
    def test_filter_values(self):
        cfg1 = build_query_config("2026-12-20", DATA1)
        self.assertEqual(cfg1["start"], "2026-12-20")
        self.assertEqual(cfg1["end"], "2026-12-20")
        self.assertEqual(cfg1["display"], "区划")
        self.assertEqual(cfg1["district"], ["100000"])
        self.assertEqual(cfg1["district_lvl"], "prov")
        self.assertEqual(cfg1["dynamic_index"], ["1", "2"])
        self.assertEqual(cfg1["prod_class"], [
            "CP070101-P",
            "CP070103",
            "CP070104",
            "CP070105",
        ])
        self.assertEqual(
            cfg1["prod_class_name"], "特快专递汇总,标准快递,电商标快,即日专递"
        )
        cfg2 = build_query_config("2026-12-20", DATA2)
        self.assertEqual(cfg2["prod_class"], ["CP070102"])
        self.assertEqual(cfg2["prod_class_name"], "快递包裹")


class TestFerryFeishu(unittest.TestCase):
    def test_mail_subject_and_body_for_extranet_pipeline(self):
        with _temp_dir() as tmp:
            handler = Gn100Handler(
                data_date="2026-12-20",
                work_dir=tmp,
                recipients=["a@b.com"],
            )
            title = handler._mail_title("2026-12-20")
            parsed = contracts.parse_ferry_subject(title)
            self.assertEqual(parsed.get("demand"), "GN-100")
            self.assertEqual(parsed.get("module"), "量收日报")
            self.assertEqual(parsed.get("period"), "2026-12-20~2026-12-20")
            body = handler._mail_body("2026-12-20")
            self.assertIn(contracts.FERRY_META_BEGIN, body)
            content = contracts.strip_ferry_meta(body)
            self.assertIn(
                result_file_name(DATA1, "2026-12-20"), content
            )

    def test_ferry_feishu_sends_result_attachments(self):
        class FakeIm:
            def __init__(self):
                self.texts = []
                self.files = []
                self.images = []

            def send_text(self, text):
                self.texts.append(text)

            def send_file(self, path):
                self.files.append(path)

            def send_image(self, path):
                self.images.append(path)

        class FakeFeishu:
            def __init__(self):
                self.im = FakeIm()

        with _temp_dir() as tmp:
            path1 = os.path.join(tmp, "1.特快业务TOP8省量收日通报（12月21日）.xlsx")
            path2 = os.path.join(tmp, "2.快包TOP6省份量价表（12月21日）.xlsx")
            for path in (path1, path2):
                with open(path, "wb") as handle:
                    handle.write(b"xlsx")
            fake = FakeFeishu()
            cfg = {
                "key": FERRY_KEY,
                "group_name": "量收日报群",
                "config_path": os.path.join(tmp, "feishu_config.json"),
            }
            png1 = os.path.splitext(path1)[0] + ".png"
            png2 = os.path.splitext(path2)[0] + ".png"
            with (
                patch(
                    "sudi_rpa.scenarios.gn_100._ferry.resolve_feishu_by_key",
                    return_value=cfg,
                ),
                patch(
                    "sudi_rpa.scenarios.gn_100._ferry.credentials_ok",
                    return_value=True,
                ),
                patch(
                    "sudi_rpa.scenarios.gn_100._ferry.make_feishu",
                    return_value=fake,
                ),
                patch(
                    "sudi_rpa.scenarios.gn_100._ferry.xlsx_data_area_to_png",
                    side_effect=lambda p: os.path.splitext(p)[0] + ".png",
                ),
            ):
                result = ferry_feishu(
                    subject="[GN-100][量收日报][2026-12-20~2026-12-20][FEISHU]",
                    body="量收日报结果",
                    files=[path1, path2],
                    config_path=cfg["config_path"],
                )
            self.assertEqual(result["key"], FERRY_KEY)
            self.assertEqual(result["group_name"], "量收日报群")
            self.assertEqual(result["files"], [png1, png2])
            self.assertEqual(result["source_files"], [path1, path2])
            self.assertEqual(fake.im.texts, ["量收日报结果"])
            self.assertEqual(fake.im.files, [])
            self.assertEqual(fake.im.images, [png1, png2])
            self.assertRegex(FERRY_MAIL_EARLIEST, r"^\d{4}-\d{2}-\d{2}$")

    def test_ferry_feishu_requires_attachments(self):
        with _temp_dir() as tmp:
            with patch(
                "sudi_rpa.scenarios.gn_100._ferry.resolve_feishu_by_key",
                return_value={
                    "key": FERRY_KEY,
                    "group_name": "",
                    "config_path": os.path.join(tmp, "feishu_config.json"),
                },
            ), patch(
                "sudi_rpa.scenarios.gn_100._ferry.credentials_ok",
                return_value=True,
            ):
                with self.assertRaises(ValueError):
                    ferry_feishu(body="无附件", files=[])


@unittest.skipUnless(_SAMPLE_AVAILABLE, "缺少 GN100 录制导出 Excel 样本")
class TestSampleDataAndReport(unittest.TestCase):
    def _raw1(self):
        raw = read_raw_xlsx(_XLSX1, DATA1, "2026-12-20")
        self.assertIn("特快专递汇总", raw["products"])
        return raw

    def _raw2(self):
        raw = read_raw_xlsx(_XLSX2, DATA2, "2026-12-20")
        self.assertIn("快递包裹", raw["products"])
        return raw

    def test_read_exported_excel_data(self):
        raw1 = self._raw1()
        self.assertEqual(raw1["period_start"], "2026-12-20")
        self.assertEqual(raw1["period_end"], "2026-12-20")
        self.assertAlmostEqual(raw1["rows"]["全国"]["volume"], 954.5649)
        self.assertAlmostEqual(raw1["rows"]["全国"]["revenue"], 5464.556363574)
        self.assertIn("广东", raw1["rows"])
        self.assertIn("福建", raw1["rows"])
        self.assertEqual(display_values(raw1["rows"]["全国"]), (954, 5.72))

        raw2 = self._raw2()
        self.assertAlmostEqual(raw2["rows"]["全国"]["volume"], 4595.8076)
        self.assertAlmostEqual(raw2["rows"]["全国"]["revenue"], 8027.3084569393)
        self.assertEqual(display_values(raw2["rows"]["全国"]), (4595, 1.75))
        for province in ("浙江", "江苏", "广东", "安徽", "山东", "湖北"):
            self.assertIn(province, raw2["rows"])

    def test_export_period_and_product_mismatch_raises(self):
        with self.assertRaises(ValueError):
            read_raw_xlsx(_XLSX1, DATA2, "2026-12-20")
        with self.assertRaises(ValueError):
            read_raw_xlsx(_XLSX1, DATA1, "2026-12-19")

    def test_build_both_result_files(self):
        raw1 = self._raw1()
        raw2 = self._raw2()
        with _temp_dir() as tmp:
            out1 = os.path.join(tmp, result_file_name(DATA1, "2026-12-20"))
            out2 = os.path.join(tmp, result_file_name(DATA2, "2026-12-20"))
            build_result_file(DATA1, raw1, "2026-12-20", output_path=out1)
            build_result_file(DATA2, raw2, "2026-12-20", output_path=out2)

            ws1 = openpyxl.load_workbook(out1).active
            self.assertEqual(
                ws1["C4"].value, "特快业务逐日[量·价]情况表（12月20日）"
            )
            self.assertEqual(ws1["C6"].value, "12月")
            row = 27  # 8 + (20 - 1)
            self.assertEqual(ws1.cell(row, 3).value, "20日")
            self.assertEqual(ws1.cell(row, 5).value, 954)
            self.assertEqual(ws1.cell(row, 6).value, 5.72)
            gd_vol, gd_price = display_values(raw1["rows"]["广东"])
            self.assertEqual(ws1.cell(row, 7).value, gd_vol)
            self.assertEqual(ws1.cell(row, 8).value, gd_price)
            # 2026-12-20 周日：整行 B:Z 淡灰色；12-21 周一：不填充
            for col in range(2, 27):
                self.assertEqual(ws1.cell(row, col).fill.fill_type, "solid")
                self.assertEqual(ws1.cell(row, col).fill.fgColor.rgb, "FFD9D9D9")
                self.assertIsNone(ws1.cell(row + 1, col).fill.fill_type)
            # 模板里 4 日的残留填充应被清掉
            self.assertIsNone(ws1.cell(11, 23).fill.fill_type)
            self.assertIsNone(ws1.cell(11, 26).fill.fill_type)

            ws2 = openpyxl.load_workbook(out2).active
            self.assertEqual(
                ws2["C4"].value, "快包业务逐日[量·价]情况表（12月20日）"
            )
            self.assertEqual(ws2["C6"].value, "12月")
            self.assertEqual(ws2.cell(row, 3).value, "20日")
            self.assertEqual(ws2.cell(row, 4).value, 4595)
            self.assertEqual(ws2.cell(row, 5).value, 1.75)
            for col in range(2, 18):
                self.assertEqual(ws2.cell(row, col).fill.fill_type, "solid")
                self.assertEqual(ws2.cell(row, col).fill.fgColor.rgb, "FFD9D9D9")
                self.assertIsNone(ws2.cell(row + 1, col).fill.fill_type)

    def test_month_accumulation_and_month_layout(self):
        raw1 = self._raw1()
        with _temp_dir() as tmp:
            day20 = os.path.join(tmp, "day20.xlsx")
            day21 = os.path.join(tmp, "day21.xlsx")
            build_result_file(DATA1, raw1, "2026-12-20", output_path=day20)
            build_result_file(
                DATA1,
                raw1,
                "2026-12-21",
                base_path=day20,
                output_path=day21,
            )
            ws = openpyxl.load_workbook(day21).active
            self.assertEqual(
                ws["C4"].value, "特快业务逐日[量·价]情况表（12月21日）"
            )
            self.assertEqual(ws.cell(27, 3).value, "20日")
            self.assertEqual(ws.cell(27, 5).value, 954)
            self.assertEqual(ws.cell(28, 3).value, "21日")
            self.assertEqual(ws.cell(28, 5).value, 954)

            feb = os.path.join(tmp, "feb.xlsx")
            build_result_file(DATA1, raw1, "2026-02-15", output_path=feb)
            ws_feb = openpyxl.load_workbook(feb).active
            self.assertEqual(
                ws_feb["C4"].value, "特快业务逐日[量·价]情况表（2月15日）"
            )
            self.assertEqual(ws_feb["C6"].value, "2月")
            self.assertEqual(ws_feb["C8"].value, "1日")
            self.assertEqual(ws_feb["D8"].value, "日")  # 2026-02-01 周日
            self.assertEqual(ws_feb.cell(8, 2).fill.fill_type, "solid")
            self.assertEqual(ws_feb.cell(8, 2).fill.fgColor.rgb, "FFD9D9D9")
            # 2026-02-02 周一（原模板 2 日残留填充应清除）
            self.assertIsNone(ws_feb.cell(9, 2).fill.fill_type)
            self.assertEqual(ws_feb["C36"].value, None)  # 29 日不存在
            self.assertIsNone(ws_feb.cell(36, 2).fill.fill_type)
            self.assertEqual(ws_feb.cell(22, 3).value, "15日")

    def test_missing_province_raises(self):
        raw1 = self._raw1()
        raw1["rows"].pop("广东", None)
        with _temp_dir() as tmp:
            with self.assertRaises(ValueError):
                build_result_file(
                    DATA1,
                    raw1,
                    "2026-12-20",
                    output_path=os.path.join(tmp, "out.xlsx"),
                )

    def test_raw_files_and_mail_attachments(self):
        with _temp_dir() as tmp:
            folder = scene_day_dir(tmp, "2026-12-20")
            os.makedirs(folder, exist_ok=True)
            shutil.copyfile(_XLSX1, raw_path(folder, DATA1))
            self.assertFalse(raw_files_complete(folder))
            shutil.copyfile(_XLSX2, raw_path(folder, DATA2))
            self.assertTrue(raw_files_complete(folder))
            self.assertAlmostEqual(
                read_raw_xlsx(raw_path(folder, DATA1), DATA1)["rows"]["全国"]["volume"],
                954.5649,
            )

            handler = Gn100Handler(
                data_date="2026-12-20",
                work_dir=tmp,
                recipients=["a@b.com"],
            )
            handler._generate_report(folder, "2026-12-20")
            attachments = handler._mail_attachments(folder, "2026-12-20")
            self.assertEqual(len(attachments), 2)
            self.assertTrue(all(os.path.isfile(path) for path in attachments))
            self.assertIn("量收日报", handler._mail_title("2026-12-20"))
            body = handler._mail_body("2026-12-20")
            self.assertIn(result_file_name(DATA1, "2026-12-20"), body)
            self.assertIn(result_file_name(DATA2, "2026-12-20"), body)


if __name__ == "__main__":
    unittest.main()
