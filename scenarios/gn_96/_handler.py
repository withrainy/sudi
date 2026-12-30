# -*- coding: utf-8 -*-
"""GN-96 handler：导出 24 张原始表 → 校验 → 仅发送提醒邮件（不带附件）。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_96._const import (
    AGREE_SPECS,
    DEMAND,
    MAIL_BODY,
    MAIL_SUBJECT,
    SCENE_NAME,
    TABLE_SPECS,
    TREND_SPECS,
)
from sudi_rpa.scenarios.gn_96._disk import (
    agree_month_dir,
    missing_tables,
    report_period_label,
    state_dir,
    table_file_name,
    tables_complete,
    trend_month_dir,
)
from sudi_rpa.scenarios.gn_96._export import export_tables


def _numbered_lines(specs, data_date: str) -> str:
    return "\n".join(
        "%d. %s" % (index, table_file_name(spec, data_date))
        for index, spec in enumerate(specs, start=1)
    )


class Gn96Handler(HandlerBase):
    """一步场景：导出 24 张客户明细表 → 校验 → 发提醒邮件（无附件）。"""

    scene_name = SCENE_NAME
    download_required = True
    message_keys = ("summary_message",)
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
            frequency="每月4号",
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
        """状态目录（ready/processed/邮件幂等标记）按报告月隔离。"""
        return state_dir(
            self._work_root(), self._ensure_data_date(data_date)
        )

    def _ensure_data_date(self, data_date=""):
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return tables_complete(self._work_root(), self.data_date)

    def is_download_complete(self, data_date):
        return tables_complete(self._work_root(), self.data_date)

    def download(self, data_date=None):
        if self.is_download_complete(self.data_date):
            slog.info(
                "GN-96 下载跳过：24 张客户明细表已齐 %s",
                self._work_root(),
            )
            return "skipped"
        os.makedirs(
            agree_month_dir(self._work_root(), self.data_date),
            exist_ok=True,
        )
        os.makedirs(
            trend_month_dir(self._work_root(), self.data_date),
            exist_ok=True,
        )
        saved = export_tables(self.data_date, self._work_root())
        slog.info("GN-96 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 完成校验 ----------------

    def _generate_report(self, folder, data_date):
        missing = missing_tables(self._work_root(), self.data_date)
        if missing:
            raise ValueError(
                "GN-96 缺少有效客户明细表 %d 张，无法完成：%s"
                % (
                    len(missing),
                    "、".join(
                        "%s#%d" % (item.family, item.index)
                        for item in missing
                    ),
                )
            )
        return {
            "output_path": None,
            "messages": {
                "summary_message": (
                    "GN-96 CRM 客户明细表已齐：共 %d 张（协议客户交寄情况表 %d 张、"
                    "客户收入趋势分析表 %d 张）"
                    % (
                        len(TABLE_SPECS),
                        len(AGREE_SPECS),
                        len(TREND_SPECS),
                    )
                )
            },
        }

    # ---------------- 发信（只提醒，不带附件） ----------------

    def _mail_attachments(self, folder, data_date):
        # 需求：下载文件过大，完成后仅发送提醒邮件，不实际发送文件。
        return []

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            period=report_period_label(self.data_date)
        )

    def _mail_body(self, data_date):
        root = self._work_root()
        return MAIL_BODY.format(
            period=report_period_label(self.data_date),
            total=len(TABLE_SPECS),
            agree_count=len(AGREE_SPECS),
            trend_count=len(TREND_SPECS),
            agree_dir=agree_month_dir(root, self.data_date),
            trend_dir=trend_month_dir(root, self.data_date),
            agree_lines=_numbered_lines(AGREE_SPECS, self.data_date),
            trend_lines=_numbered_lines(TREND_SPECS, self.data_date),
        )
