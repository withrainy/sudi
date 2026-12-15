# -*- coding: utf-8 -*-
"""YG-90 handler：下载三张原始表 → 追加超24小时列 → 生成通报文字 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.yg_90._const import (
    DEMAND,
    ENTRY_OFFSET_DAYS,
    MAIL_SUBJECT,
    SCENE_NAME,
    TABLE_SUFFIXES,
    normalize_entry,
)
from sudi_rpa.scenarios.yg_90._disk import (
    find_previous_province_table,
    notice_path,
    processed_table_path,
    scene_day_dir,
    table_path,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_90._export import export_tables
from sudi_rpa.scenarios.yg_90._report import (
    build_notice,
    build_processed_tables,
    summarize,
)


class Yg90Handler(HandlerBase):
    """一步场景：下载（3 张表）→ 加工表 + 通报文字 → 发信。"""

    scene_name = SCENE_NAME
    download_required = True
    message_keys = ()

    def __init__(
        self,
        *,
        entry: str,
        data_date: str,
        org_code: str | None = None,
        recipients=None,
        work_dir: str = "",
    ):
        canonical = normalize_entry(entry)
        if not canonical:
            raise ValueError("YG-90 未知入口：%r" % (entry,))
        super().__init__(
            task_id=DEMAND,
            frequency="每周二",
            org_code=org_code,
            recipients=recipients,
        )
        self.entry = canonical
        self.data_date = (data_date or "").strip()[:10]
        self.default_offset_days = ENTRY_OFFSET_DAYS[canonical]
        self._work_dir = (work_dir or "").strip()
        self._notice_text = ""

    # ---------------- 目录 / 数据日 ----------------

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return scene_day_dir(self._work_root(), self.entry, data_date)

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（yyyy-MM-dd = 文件名 yyyyMMdd）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    def _tables(self, folder: str) -> dict[str, str]:
        return {
            suffix: table_path(folder, self.entry, self.data_date, suffix)
            for suffix in TABLE_SUFFIXES
        }

    def _processed_tables(self, folder: str) -> dict[str, str]:
        return {
            suffix: processed_table_path(folder, self.entry, self.data_date, suffix)
            for suffix in TABLE_SUFFIXES
        }

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        folder = self._folder(data_date)
        return tables_complete(folder, self.entry, self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("YG-90 下载跳过：三张表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.entry,
            self.data_date,
            folder,
            org_code=self.org_code,
        )
        slog.info("YG-90 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 加工表 + 通报文字 ----------------

    def _generate_report(self, folder, data_date):
        raw_tables = self._tables(folder)
        missing = [
            suffix
            for suffix, path in raw_tables.items()
            if not is_valid_download_file(path)
        ]
        if missing:
            raise ValueError(
                "YG-90 缺少有效原始表，无法生成通报：%s" % "、".join(missing)
            )
        processed = build_processed_tables(
            raw_tables, self._processed_tables(folder)
        )
        baseline_path = find_previous_province_table(
            self._work_root(), self.entry, self.data_date
        )
        text = build_notice(
            self.data_date,
            processed,
            baseline_path=baseline_path,
        )
        path = notice_path(folder)
        os.makedirs(folder, exist_ok=True)
        with open(path, "w", encoding="utf-8") as fp:
            fp.write(text)
        self._notice_text = text
        slog.info("YG-90 加工表与通报文字已生成：%s", path)
        return {
            "output_path": path,
            "messages": summarize(processed, baseline_path=baseline_path),
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        """附件口径：三张已追加「超24小时特快逾限率」列的加工表。"""
        processed = self._processed_tables(folder)
        attachments = [
            processed[suffix]
            for suffix in TABLE_SUFFIXES
            if is_valid_download_file(processed[suffix])
        ]
        if attachments:
            return attachments
        raw_tables = self._tables(folder)
        return [
            raw_tables[suffix]
            for suffix in TABLE_SUFFIXES
            if is_valid_download_file(raw_tables[suffix])
        ]

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            date_cn=XlsReader.format_date_cn(yyyymmdd(self.data_date))
        )

    def _mail_body(self, data_date):
        if self._notice_text:
            return self._notice_text
        # processed.flag 已存在（补发邮件）时 process 不再回填，从盘上回读
        path = notice_path(self._folder(data_date))
        if os.path.isfile(path):
            with open(path, encoding="utf-8") as fp:
                self._notice_text = fp.read()
            return self._notice_text
        raw_tables = self._tables(self._folder(data_date))
        baseline_path = find_previous_province_table(
            self._work_root(), self.entry, self.data_date
        )
        self._notice_text = build_notice(
            self.data_date, raw_tables, baseline_path=baseline_path
        )
        return self._notice_text
