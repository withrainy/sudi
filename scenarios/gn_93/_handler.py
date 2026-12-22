# -*- coding: utf-8 -*-
"""GN-93 handler：导出表1~表14 原始表 → 生成结果工作簿 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_93._const import (
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    REPORT_TITLE,
    SCENE_NAME,
)
from sudi_rpa.scenarios.gn_93._disk import (
    missing_tables,
    result_file_name,
    result_path,
    scene_day_dir,
    report_period_label,
    tables_complete,
)
from sudi_rpa.scenarios.gn_93._export import export_tables
from sudi_rpa.scenarios.gn_93._report import build_result_workbook


class Gn93Handler(HandlerBase):
    """一步场景：导出 14 张原始表 → 生成结果文件 → 发信。"""

    scene_name = SCENE_NAME
    download_required = True
    message_keys = ()
    default_offset_days = 0

    def __init__(
        self,
        *,
        data_date: str,
        recipients=None,
        work_dir: str = "",
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每月3号、4号",
            recipients=recipients,
        )
        self.data_date = (data_date or "").strip()[:10]
        self._work_dir = (work_dir or "").strip()

    # ---------------- 目录 / 数据日 ----------------

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return scene_day_dir(self._work_root(), self._ensure_data_date(data_date))

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（报告月 1 号）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def is_download_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("GN-93 下载跳过：表1~表14 原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(self.data_date, folder)
        slog.info("GN-93 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 结果文件 ----------------

    def _generate_report(self, folder, data_date):
        missing = missing_tables(folder, self.data_date)
        if missing:
            raise ValueError(
                "GN-93 缺少有效原始表，无法生成结果文件：表%s"
                % "、表".join(str(item.index) for item in missing)
            )
        output = build_result_workbook(folder, self.data_date)
        return {
            "output_path": output,
            "messages": {
                "summary_message": (
                    "GN-93 结果文件已生成：%s" % os.path.basename(output)
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        path = result_path(folder, self.data_date)
        if os.path.isfile(path):
            return [path]
        output = (self.process_result or {}).get("output_path")
        if output and os.path.isfile(output):
            return [output]
        return []

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            period=report_period_label(self.data_date)
        )

    def _mail_body(self, data_date):
        return MAIL_BODY.format(
            period=report_period_label(self.data_date),
            file_name=result_file_name(self.data_date),
            report_title=REPORT_TITLE,
        )
