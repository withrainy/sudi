# -*- coding: utf-8 -*-
"""GN-41 重跑、补发与手工重做（不碰浏览器）。"""
from __future__ import annotations

import base64
import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import openpyxl

from sudi_rpa.platforms.xinyidai import handler_base
from sudi_rpa.scenarios.gn_41 import _disk, _intranet, _workorder
from sudi_rpa.scenarios.gn_41._config import config_for_entry

FRIDAY = "2026-12-25"
COUNTS = {"签证": (("美签", 1), ("非美签", 2)),
          "身份证+出入境": (("身份证项目", 2), ("出入境", 1))}


def result_html(label):
    rows = "".join("<tr><td>%d</td><td>%s</td><td>全国</td><td>%d</td></tr>" % (i, n, c)
                   for i, (n, c) in enumerate(COUNTS[label], 1))
    total = sum(c for _, c in COUNTS[label])
    return ('<table id="contentTable"><tr><th>序号</th><th>项目名称</th><th>全国</th>'
            '<th>滞留总量</th></tr>%s<tr><td colspan="3">合计</td><td>%d</td></tr></table>'
            % (rows, total))


class FakeSheet:
    """三行明细的导出表。"""

    def __init__(self, data_rows=3):
        self.rows = [["邮件号", "滞留机构"]] + [
            ["E%d" % i, "化工路揽投部(投递)(35000495)"] for i in range(data_rows)]
        self.nrows, self.ncols = len(self.rows), 2

    def cell_value(self, row, col):
        return self.rows[row][col]


class RerunTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = tmp.name
        self.exports = 0
        self.mails = []
        self.mail_ok = True
        self.sheet = FakeSheet()
        for target in (
                patch.object(_intranet, "ensure_logged_in"),
                patch.object(_workorder, "_web", return_value=MagicMock()),
                patch.object(_workorder, "page_request", side_effect=self.page_request),
                patch.object(_workorder, "save_file", side_effect=self.save_file),
                patch.object(_workorder, "is_valid_download_file", side_effect=os.path.isfile),
                patch.object(handler_base, "is_valid_download_file", side_effect=os.path.isfile),
                patch.object(_workorder.XlsReader, "open_sheet",
                             side_effect=lambda *_: self.sheet),
                patch.object(handler_base, "notify", side_effect=self.notify),
                patch.object(handler_base, "write_local_status"),
                patch.object(_disk, "target_friday", return_value=FRIDAY)):
            target.start()
            self.addCleanup(target.stop)

    def page_request(self, method, path, params=None, form=None):
        if path == _workorder._RESULT:
            text = result_html("签证" if form["projectType"] == "1" else "身份证+出入境")
        else:
            text = "<html>ok</html>"
        return base64.b64encode(text.encode("utf-8")).decode()

    def save_file(self, path, content):
        self.exports += 1
        with open(path, "wb") as stream:
            stream.write(b"xls")
        return path

    def notify(self, message, mail=None):
        self.mails.append(message)
        receivers = list(message["receiver_email"])
        return ({"sent": receivers, "failed": []} if self.mail_ok
                else {"sent": [], "failed": receivers})

    def run_once(self, **extra):
        return _intranet.run_intranet(config_for_entry("intranet", {
            "基础文件夹路径": self.root, "目标邮箱": "ops@example.com", **extra}))

    def path(self, *names):
        return os.path.join(self.root, "GN-41", FRIDAY, *names)

    def test_mail_failure_is_resent_without_download(self):
        self.mail_ok = False
        first = self.run_once()
        self.assertEqual([o["code"] for o in first], ["mail_error"], first)
        self.assertFalse(os.path.isfile(self.path("ready.flag")))

        self.mail_ok = True
        second = self.run_once()
        self.assertEqual([o["ok"] for o in second], [True], second)
        self.assertEqual(self.exports, 2)
        self.assertTrue(os.path.isfile(self.path("ready.flag")))
        self.assertEqual(self.mails[0]["msg"], self.mails[1]["msg"])
        self.assertIn("滞留邮件明细已生成 2 份", self.mails[1]["msg"])
        self.assertEqual(self.run_once(), [])

    def test_labels_restored_from_saved_page(self):
        self.mail_ok = False
        self.run_once()
        self.mail_ok = True
        self.run_once()
        book = openpyxl.load_workbook(self.path("签证-滞留邮件情况统计详情20261225.xlsx"))
        self.assertEqual([c.value for c in book.active["A"]],
                         ["项目", "美签", "非美签", "非美签"])

    def test_manual_date_downloads_again(self):
        self.run_once()
        again = self.run_once(数据日期=FRIDAY)
        self.assertEqual([o["ok"] for o in again], [True], again)
        self.assertEqual(self.exports, 4)
        self.assertEqual(len(self.mails), 2)

    def test_missing_saved_page_downloads_that_project_again(self):
        self.mail_ok = False
        self.run_once()
        os.remove(self.path("GN-41-查询结果-签证-20261225.html"))
        self.mail_ok = True
        self.assertTrue(self.run_once()[0]["ok"])
        self.assertEqual(self.exports, 3)

    def test_row_mismatch_recovers_on_next_run(self):
        self.sheet = FakeSheet(data_rows=2)
        self.assertFalse(self.run_once()[0]["ok"])
        self.sheet = FakeSheet()
        self.assertTrue(self.run_once()[0]["ok"])


if __name__ == "__main__":
    unittest.main()
