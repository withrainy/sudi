# -*- coding: utf-8 -*-
"""GN-35 handler：下载六张原始表 → 合并表7 → 生成结果文件 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_35._const import (
    DEMAND,
    DEFAULT_OFFSET_DAYS,
    MAIL_BODY,
    MAIL_SUBJECT,
    MERGED_FILE_NAME,
    SCENE_NAME,
)
from sudi_rpa.scenarios.gn_35._disk import (
    merged_path,
    query_map,
    query_path,
    result_file_name,
    result_path,
    scene_day_dir,
    tables_complete,
)
from sudi_rpa.scenarios.gn_35._export import export_tables
from sudi_rpa.scenarios.gn_35._report import (
    build_merged_workbook,
    build_result_workbook,
)


class Gn35Handler(HandlerBase):
    """一步场景：六张原始表 → 表7 + 结果表 → 发信（表7 + 结果表）。"""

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
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每日",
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
        """本场景数据日固定为构造入参（yyyy-MM-dd = 文件名 yyyyMMdd）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    def _table_paths(self, folder: str) -> dict[str, str]:
        return {
            key: query_path(folder, query)
            for key, query in query_map(self.data_date).items()
        }

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("GN-35 下载跳过：原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.data_date,
            folder,
            org_code=self.org_code,
        )
        slog.info("GN-35 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 表7 + 结果文件 ----------------

    def _generate_report(self, folder, data_date):
        paths = self._table_paths(folder)
        missing = [
            key
            for key, path in paths.items()
            if not is_valid_download_file(path)
        ]
        if missing:
            raise ValueError(
                "GN-35 缺少有效原始表，无法生成结果文件：%s"
                % "、".join(missing)
            )
        merged = build_merged_workbook(paths, merged_path(folder))
        result = build_result_workbook(
            self.data_date,
            paths,
            result_path(folder, self.data_date),
        )
        return {
            "output_path": result["output_path"],
            "messages": {
                "summary_message": (
                    "GN-35 完成 data_date=%s：表7=%s；结果文件=%s（%s）"
                    % (
                        self.data_date,
                        merged["output_path"],
                        result["output_path"],
                        "、".join(os.path.basename(p) for p in paths.values()),
                    )
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        """附件口径：表7 合并文件 + 结果文件（快包/电标/时效件）。"""
        attachments: list[str] = []
        merged = merged_path(folder)
        if is_valid_download_file(merged):
            attachments.append(merged)
        result = result_path(folder, self.data_date)
        if is_valid_download_file(result):
            attachments.append(result)
        return attachments

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(data_date=self.data_date)

    def _mail_body(self, data_date):
        return MAIL_BODY.format(
            data_date=self.data_date,
            merged_name=MERGED_FILE_NAME,
            result_name=result_file_name(self.data_date),
        )
