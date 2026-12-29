# -*- coding: utf-8 -*-
"""GN-38 handler：下载/回退事中 → 四表合并 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_38._const import (
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    MODE_LABELS,
    MODE_POST,
    SCENE_NAME,
    TABLE_SPECS,
)
from sudi_rpa.scenarios.gn_38._disk import (
    download_complete,
    is_valid_merged_xlsx,
    is_valid_table_xlsx,
    merged_path,
    missing_tables,
    mode_label,
    raw_path,
    raw_paths,
    read_mode,
    report_period_label,
    scene_day_dir,
    write_mode,
)
from sudi_rpa.scenarios.gn_38._export import download_tables
from sudi_rpa.scenarios.gn_38._report import build_merged_workbook


class Gn38Handler(HandlerBase):
    """一步场景：下载四张原始表（事后优先/事后无数据切事中）→ 表5 → 发信。"""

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
            frequency="每月6号",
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
        return scene_day_dir(
            self._work_root(), self._ensure_data_date(data_date)
        )

    def _ensure_data_date(self, data_date=""):
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return download_complete(self._folder(data_date), self.data_date)

    def is_download_complete(self, data_date):
        return download_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("GN-38 下载跳过：四张原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        mode, paths = download_tables(self.data_date, folder)
        write_mode(folder, mode)
        slog.info(
            "GN-38 下载完成 mode=%s file_count=%d",
            MODE_LABELS.get(mode, mode),
            len(paths),
        )
        return "success"

    # ---------------- 合并 ----------------

    def _generate_report(self, folder, data_date):
        mode = read_mode(folder)
        if not mode:
            raise ValueError("GN-38 缺少数据来源标记，无法合并")
        missing = missing_tables(folder, mode, self.data_date)
        if missing:
            raise ValueError(
                "GN-38 缺少有效原始表，无法合并：%s"
                % "、".join(
                    "表%d(%s)" % (item.index, item.label)
                    for item in missing
                )
            )
        paths = raw_paths(folder, mode, self.data_date)
        merged = merged_path(folder, mode)
        result = build_merged_workbook(paths, merged)
        if not is_valid_merged_xlsx(merged, self.data_date, mode):
            raise ValueError("GN-38 表5 合并文件校验失败：%s" % merged)
        return {
            "output_path": merged,
            "messages": {
                "summary_message": (
                    "GN-38 已生成表5：%s（%s，sheet：%s）"
                    % (
                        os.path.basename(merged),
                        mode_label(mode),
                        "、".join(result.get("sheet_names") or []),
                    )
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        mode = read_mode(folder)
        if not mode:
            return []
        attachments: list[str] = []
        merged = merged_path(folder, mode)
        if is_valid_merged_xlsx(merged, self.data_date, mode):
            attachments.append(merged)
        for spec in TABLE_SPECS:
            path = raw_path(folder, mode, spec, self.data_date)
            if is_valid_table_xlsx(path):
                attachments.append(path)
        return attachments

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            period=report_period_label(self.data_date)
        )

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        mode = read_mode(folder) or MODE_POST
        attachments = self._mail_attachments(folder, self.data_date)
        names = [os.path.basename(path) for path in attachments]
        lines = "\n".join(
            "%d. %s；" % (index, name)
            for index, name in enumerate(names, start=1)
        ).rstrip("；")
        merged_name = (
            os.path.basename(merged_path(folder, mode))
        )
        return MAIL_BODY.format(
            period=report_period_label(self.data_date),
            mode_label=mode_label(mode),
            attachment_lines=lines,
            merged_name=merged_name,
        )
