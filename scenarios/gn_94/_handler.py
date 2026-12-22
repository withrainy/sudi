# -*- coding: utf-8 -*-
"""GN-94 handler：导出 31 省明细表 → 打包 ZIP → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_94._const import (
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    REPORT_TITLE,
    SCENE_NAME,
)
from sudi_rpa.scenarios.gn_94._disk import (
    missing_provinces,
    province_paths,
    provinces_complete,
    report_period_label,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_94._export import export_provinces
from sudi_rpa.scenarios.gn_94._mail_attach import (
    archive_file_name,
    archive_path,
    build_mail_archive,
)


class Gn94Handler(HandlerBase):
    """一步场景：导出 31 省明细表 → 发信（31 省表 ZIP）。"""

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
            frequency="每月3号",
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
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return provinces_complete(
            self._folder(data_date), self.data_date
        )

    def is_download_complete(self, data_date):
        return provinces_complete(
            self._folder(data_date), self.data_date
        )

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("GN-94 下载跳过：31 省明细表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_provinces(self.data_date, folder)
        slog.info("GN-94 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 打包 ----------------

    def _generate_report(self, folder, data_date):
        paths = province_paths(folder, self.data_date)
        missing = missing_provinces(folder, self.data_date)
        if missing:
            raise ValueError(
                "GN-94 缺少有效省明细表，无法打包：%s"
                % "、".join(item["name"] for item in missing)
            )
        archive = build_mail_archive(paths, folder, self.data_date)
        return {
            "output_path": archive,
            "messages": {
                "summary_message": (
                    "GN-94 省明细表已打包：%s（%d 张表）"
                    % (os.path.basename(archive), len(paths))
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        if not provinces_complete(folder, self.data_date):
            return []
        paths = province_paths(folder, self.data_date)
        return [build_mail_archive(paths, folder, self.data_date)]

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            period=report_period_label(self.data_date)
        )

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        paths = province_paths(folder, self.data_date)
        names = [os.path.basename(path) for path in paths]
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
            period=report_period_label(self.data_date),
            report_title=REPORT_TITLE,
            attachment_lines=lines,
        )
