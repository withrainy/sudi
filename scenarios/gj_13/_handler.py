# -*- coding: utf-8 -*-
"""GJ-13 单周处理：下载明细 → 制表 → 发信。"""
from __future__ import annotations

import datetime as dt
import os
import zipfile

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.scenarios.gj_13 import _page
from sudi_rpa.scenarios.gj_13._const import SCENE_NAME
from sudi_rpa.scenarios.gj_13._detail import compute_p90, iter_csv
from sudi_rpa.scenarios.gj_13._disk import (
    detail_path,
    detail_zip_path,
    period_text,
    report_path,
    resolve_base_report,
    resolve_n21_report,
    week_bounds,
)
from sudi_rpa.scenarios.gj_13._report import build_report, read_n21


class Gj13Handler(HandlerBase):
    scene_name = SCENE_NAME
    n21_root = ""

    def is_download_complete(self, data_date):
        return is_valid_download_file(detail_path(self.scene_dir(data_date), data_date))

    def download(self, data_date=None):
        folder = self.scene_dir(data_date)
        os.makedirs(folder, exist_ok=True)
        start, end = week_bounds(data_date)
        path = detail_path(folder, data_date)
        expected = _page.download_detail(path, start, end)
        actual = sum(1 for _ in iter_csv(path))
        if actual != expected:
            slog.warning("GJ-13 明细行数 %d 与页面延误量 %d 不一致，请核对", actual, expected)
        return "success"

    def _generate_report(self, folder, data_date):
        previous = (week_bounds(data_date)[0] - dt.timedelta(days=7)).isoformat()
        n21 = read_n21(resolve_n21_report(
            os.path.dirname(folder), self.n21_root, data_date))
        source = detail_path(folder, data_date)
        stats, count = compute_p90(iter_csv(source))
        output = report_path(folder, data_date)
        info = build_report(
            resolve_base_report(os.path.dirname(folder), data_date), output,
            stats, n21, period_text(data_date), period_text(previous))
        archive = detail_zip_path(folder, data_date)
        with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as target:
            target.write(source, os.path.basename(source))
        slog.info("GJ-13 周报完成 %s 明细=%d 实际值=%.4f 已重算=%s",
                  info["label"], count, n21, info["recalculated"])
        return {"output_path": output, "messages": {}}

    def _mail_attachments(self, folder, data_date):
        files = [report_path(folder, data_date), detail_zip_path(folder, data_date)]
        missing = [p for p in files if not os.path.isfile(p)]
        if missing:
            raise FileNotFoundError("GJ-13 邮件附件不完整：%s" % missing)
        return files

    def _mail_title(self, data_date):
        return os.path.basename(report_path("", data_date))

    def _mail_body(self, data_date):
        start, end = week_bounds(data_date)
        return "%s 至 %s 的%s已生成，请查收附件。" % (start, end, self.scene_name)
