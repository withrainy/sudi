# -*- coding: utf-8 -*-
"""GN-95 handler：导出两张原始表 → 生成结果工作簿 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_95._const import (
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    ORG_CODE,
    SCENE_NAME,
)
from sudi_rpa.scenarios.gn_95._disk import (
    mix_raw_path,
    missing_tables,
    result_file_name,
    result_path,
    scene_day_dir,
    should_raw_path,
    tables_complete,
)
from sudi_rpa.scenarios.gn_95._export import export_tables
from sudi_rpa.scenarios.gn_95._report import build_result_workbook


class Gn95Handler(HandlerBase):
    """一步场景：下载两张原始表 → 计算结果文件 → 发信（原始表 + 结果文件）。"""

    scene_name = SCENE_NAME
    download_required = True
    message_keys = ()
    default_offset_days = 0

    def __init__(
        self,
        *,
        data_date: str,
        org_code: str | None = None,
        recipients=None,
        work_dir: str = "",
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每周一、周四；每月4号",
            org_code=org_code or ORG_CODE,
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
        """本场景数据日固定为构造入参（yyyy-MM-dd = 文件名日期 t）。"""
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
            slog.info("GN-95 下载跳过：两张原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.data_date, folder, org_code=self.org_code
        )
        slog.info("GN-95 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 结果文件 ----------------

    def _generate_report(self, folder, data_date):
        missing = missing_tables(folder, self.data_date)
        if missing:
            names = {
                "mix": "表1 混合收寄统计表",
                "should": "表2 应集必集情况月报考核统计",
            }
            raise ValueError(
                "GN-95 缺少有效原始表，无法生成结果文件：%s"
                % "、".join(names.get(item, item) for item in missing)
            )
        output = build_result_workbook(folder, self.data_date)
        return {
            "output_path": output,
            "messages": {
                "summary_message": (
                    "GN-95 结果文件已生成：%s" % os.path.basename(output)
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        attachments: list[str] = []
        mix_path = mix_raw_path(folder, self.data_date)
        if os.path.isfile(mix_path):
            attachments.append(mix_path)
        should_path = should_raw_path(folder, self.data_date)
        if os.path.isfile(should_path):
            attachments.append(should_path)
        result = result_path(folder, self.data_date)
        if os.path.isfile(result):
            attachments.append(result)
        return attachments

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(data_date=self.data_date)

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        names = [
            os.path.basename(path)
            for path in self._mail_attachments(folder, data_date)
        ]
        lines = "\n".join(
            "%d. %s；" % (index, name)
            for index, name in enumerate(names, start=1)
        ).rstrip("；")
        return MAIL_BODY.format(
            data_date=self.data_date,
            attachment_lines=lines,
            result_name=result_file_name(self.data_date),
        )
