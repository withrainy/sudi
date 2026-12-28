# -*- coding: utf-8 -*-
"""GJ-12 单周处理：下载汇总表 → 制表 → 发信。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.scenarios.gj_12 import _page
from sudi_rpa.scenarios.gj_12._const import SCENE_NAME
from sudi_rpa.scenarios.gj_12._disk import report_path, source_path, template_path, week_bounds
from sudi_rpa.scenarios.gj_12._report import build_report, read_summary


class Gj12Handler(HandlerBase):
    scene_name = SCENE_NAME

    def is_download_complete(self, data_date):
        return is_valid_download_file(source_path(self.scene_dir(data_date), data_date))

    def download(self, data_date=None):
        folder = self.scene_dir(data_date)
        os.makedirs(folder, exist_ok=True)
        start, end = week_bounds(data_date)
        _page.download_summary(source_path(folder, data_date), start, end)
        return "success"

    def _generate_report(self, folder, data_date):
        source = source_path(folder, data_date)
        try:
            rows = read_summary(source, data_date)
        except ValueError:
            # 内容不对的源文件不能留着，否则重跑会一直跳过下载
            os.remove(source)
            raise
        output = report_path(folder, data_date)
        build_report(template_path(), output, rows)
        slog.info("GJ-12 周报完成 %s", output)
        return {"output_path": output, "messages": {}}

    def _mail_attachments(self, folder, data_date):
        path = report_path(folder, data_date)
        if not os.path.isfile(path):
            raise FileNotFoundError("GJ-12 邮件附件不存在：%s" % path)
        return [path]

    def _mail_title(self, data_date):
        return os.path.basename(report_path("", data_date))

    def _mail_body(self, data_date):
        start, end = week_bounds(data_date)
        return "%s 至 %s 的%s已生成，请查收附件。" % (start, end, self.scene_name)
