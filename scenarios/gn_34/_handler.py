# -*- coding: utf-8 -*-
"""GN-34 handler：仅下载原始 CSV + 发信（无制表）。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.scenarios.gn_34._const import (
    CSV_NAME_DAILY,
    CSV_NAME_MONTHLY,
    DEMAND,
)
from sudi_rpa.scenarios.gn_34._disk import period_dir_name
from sudi_rpa.scenarios.gn_34._export import export_detail_csv, is_valid_detail_csv
from sudi_rpa.scenarios.gn_34._mail_attach import build_mail_attachment
from sudi_rpa.scenarios.gn_34._mail_copy import (
    attachment_display_name,
    mail_body,
    mail_subject,
)


class Gn34Handler(HandlerBase):
    scene_name = "重量稽核自助取数"
    download_required = True
    message_keys = ()

    def __init__(
        self,
        *,
        entry: str,
        period_start: str,
        period_end: str,
        recipients=None,
        org_code=None,
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每日" if entry == "daily" else "每月",
            org_code=org_code,
            recipients=recipients,
        )
        self.entry = (entry or "").strip().lower()
        self.period_start = (period_start or "").strip()[:10]
        self.period_end = (period_end or "").strip()[:10]
        self._period_key = period_dir_name(self.period_start, self.period_end)
        self._attach_meta: dict[str, str] = {"mode": "csv"}

    def _csv_filename(self) -> str:
        if self.entry == "monthly":
            return CSV_NAME_MONTHLY
        return CSV_NAME_DAILY

    def _csv_path(self, folder: str) -> str:
        return os.path.join(folder, self._csv_filename())

    def _ensure_data_date(self, data_date=""):
        self._data_date = self._period_key
        return self._data_date

    def _download_files_complete(self, data_date):
        folder = self.scene_dir(self._period_key)
        return is_valid_detail_csv(self._csv_path(folder))

    def download(self, data_date=None):
        self._ensure_data_date()
        folder = self.scene_dir(self._period_key)
        dest = self._csv_path(folder)
        if self.is_download_complete(self._period_key):
            slog.info("GN-34 下载跳过：%s", dest)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        export_detail_csv(
            self.period_start,
            self.period_end,
            dest,
            monthly=(self.entry == "monthly"),
        )
        return "success"

    def _mail_attachments(self, folder, data_date):
        path = self._csv_path(folder)
        if not is_valid_detail_csv(path):
            self._attach_meta = {"mode": "csv"}
            return []
        display = attachment_display_name(
            self.entry, self.period_start, self.period_end
        )
        att, meta = build_mail_attachment(path, display)
        self._attach_meta = meta
        return [att] if att else []

    def _mail_title(self, data_date):
        return mail_subject(self.entry, self.period_start, self.period_end)

    def _mail_body(self, data_date):
        meta = self._attach_meta or {}
        name = meta.get("attachment_name") or attachment_display_name(
            self.entry, self.period_start, self.period_end
        )
        return mail_body(
            self.entry,
            self.period_start,
            self.period_end,
            attachment_name=name,
        )