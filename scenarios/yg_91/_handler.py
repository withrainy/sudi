# -*- coding: utf-8 -*-
"""YG-91 handler：下载四张原始表 → 生成结果文件与通报文字 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.yg_91._const import (
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    MAIL_SUBJECT,
    SCENE_NAME,
    TABLE_DETAIL,
    TABLE_KINDS,
    TABLE_LETTER,
    TABLE_STUDENT,
    TABLE_VIOLATION,
)
from sudi_rpa.scenarios.yg_91._disk import (
    result_path,
    scene_day_dir,
    table_path,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_91._export import export_tables
from sudi_rpa.scenarios.yg_91._report import build_report, read_notice_text


class Yg91Handler(HandlerBase):
    """一步场景：下载（4 张表）→ 结果文件 + 通报文字 → 发信。"""

    scene_name = SCENE_NAME
    download_required = True
    message_keys = ()
    default_offset_days = DEFAULT_OFFSET_DAYS

    def __init__(
        self,
        *,
        data_date: str,
        org_code: str | None = None,
        recipients=None,
        work_dir: str = "",
        user_id: str = "",
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每日",
            org_code=org_code,
            recipients=recipients,
        )
        self.data_date = (data_date or "").strip()[:10]
        self._work_dir = (work_dir or "").strip()
        self._user_id = (user_id or "").strip()
        self._notice_text = ""

    # ---------------- 目录 / 数据日 ----------------

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return scene_day_dir(self._work_root(), data_date)

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（yyyy-MM-dd = 文件名 yyyyMMdd）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        folder = self._folder(data_date)
        return tables_complete(folder, self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("YG-91 下载跳过：四张原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.data_date,
            folder,
            org_code=self.org_code,
            user_id=self._user_id,
        )
        slog.info("YG-91 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 结果文件 + 通报文字 ----------------

    def _generate_report(self, folder, data_date):
        paths = {
            kind: table_path(folder, self.data_date, kind) for kind in TABLE_KINDS
        }
        missing = [
            kind
            for kind, path in paths.items()
            if not is_valid_download_file(path)
        ]
        if missing:
            raise ValueError(
                "YG-91 缺少有效原始表，无法生成结果文件：%s" % "、".join(missing)
            )
        result = build_report(
            self.data_date,
            student_path=paths[TABLE_STUDENT],
            letter_path=paths[TABLE_LETTER],
            detail_path=paths[TABLE_DETAIL],
            violation_path=paths[TABLE_VIOLATION],
            output_path=result_path(folder, self.data_date),
        )
        self._notice_text = result.notice_text
        return {
            "output_path": result.output_path,
            "messages": {
                "summary_message": (
                    "YG-91 结果文件已生成：%s（明细 %d 条，筛选后 %d 条，违规 %d 条）"
                    % (
                        result.output_path,
                        result.stats.get("detail_rows", 0),
                        result.stats.get("filtered_rows", 0),
                        result.stats.get("violation_rows", 0),
                    )
                ),
                "notice_text": result.notice_text,
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        """附件口径：结果文件 + 四张原始数据表（全部保留便于复核）。"""
        attachments: list[str] = []
        result = result_path(folder, self.data_date)
        if is_valid_download_file(result):
            attachments.append(result)
        for kind in TABLE_KINDS:
            path = table_path(folder, self.data_date, kind)
            if is_valid_download_file(path):
                attachments.append(path)
        return attachments

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            date_cn=XlsReader.format_date_cn(yyyymmdd(self.data_date))
        )

    def _mail_body(self, data_date):
        if self._notice_text:
            return self._notice_text
        path = result_path(self._folder(data_date), self.data_date)
        text = read_notice_text(path)
        if text:
            self._notice_text = text
            return text
        raise FileNotFoundError("YG-91 结果文件不存在，无法组装通报正文：%s" % path)
