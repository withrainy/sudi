# -*- coding: utf-8 -*-
"""GN-36 handler：下载三张原始表 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_36._const import (
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    SCENE_NAME,
    TABLE_KEYS,
)
from sudi_rpa.scenarios.gn_36._disk import (
    raw_table_paths,
    scene_day_dir,
    table_file_name,
    tables_complete,
)
from sudi_rpa.scenarios.gn_36._export import export_tables
from sudi_rpa.scenarios.gn_36._mail_attach import (
    archive_file_name,
    archive_path,
    build_mail_archive,
)


class Gn36Handler(HandlerBase):
    """一步场景：导出三张原始表 → 发信（三张原始表）。"""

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
            frequency="每月3号",
            org_code=org_code,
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
        return scene_day_dir(self._work_root(), data_date)

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（报告月 1 号）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("GN-36 下载跳过：三张原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.data_date,
            folder,
            org_code=self.org_code,
        )
        slog.info("GN-36 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 校验（纯下载场景） ----------------

    def _generate_report(self, folder, data_date):
        paths = raw_table_paths(folder, self.data_date)
        missing = [key for key in TABLE_KEYS if key not in paths]
        if missing:
            raise ValueError(
                "GN-36 缺少有效原始表，无法发信：%s" % "、".join(missing)
            )
        ordered = [paths[key] for key in TABLE_KEYS]
        archive = build_mail_archive(ordered, folder, self.data_date)
        return {
            "output_path": archive,
            "messages": {
                "summary_message": "GN-36 原始表已打包：%s（%s）"
                % (
                    os.path.basename(archive),
                    "、".join(os.path.basename(path) for path in ordered),
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        """附件口径：三张原始表统一打包后的 ZIP。"""
        paths = raw_table_paths(folder, self.data_date)
        if not all(key in paths for key in TABLE_KEYS):
            return []
        ordered = [paths[key] for key in TABLE_KEYS]
        return [build_mail_archive(ordered, folder, self.data_date)]

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(data_date=self.data_date)

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        paths = raw_table_paths(folder, self.data_date)
        names = [
            os.path.basename(paths[key])
            if key in paths
            else table_file_name(self.data_date, key)
            for key in TABLE_KEYS
        ]
        lines = "\n".join(
            "%d. %s；" % (index, name)
            for index, name in enumerate(names, start=1)
        ).rstrip("；")
        archive_name = (
            os.path.basename(archive_path(folder, self.data_date))
            or archive_file_name(self.data_date)
        )
        lines = "压缩包：%s\n包含：\n%s" % (archive_name, lines)
        return MAIL_BODY.format(
            data_date=self.data_date,
            attachment_lines=lines,
        )
