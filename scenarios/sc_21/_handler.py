# -*- coding: utf-8 -*-
"""SC-21 handler：导出全部月报 → 校验完整并打包 ZIP → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.sc_21._const import (
    MAIL_BODY,
    MAIL_SUBJECT,
    SCENE_NAME,
    STEP_CODE_MONTHLY,
    STEP_CODE_WEEKLY,
    STEP_CODE_WEEKLY_MONTHLY,
    WEEKLY_MAIL_BODY,
    WEEKLY_MAIL_SUBJECT,
    WEEKLY_MONTHLY_MAIL_BODY,
    WEEKLY_MONTHLY_MAIL_SUBJECT,
    WEEKLY_MONTHLY_SCENE_NAME,
    WEEKLY_SCENE_NAME,
)
from sudi_rpa.scenarios.sc_21._disk import (
    archive_file_name,
    archive_path,
    build_mail_archive,
    build_table_specs,
    build_weekly_mail_archive,
    build_weekly_monthly_mail_archive,
    build_weekly_monthly_table_specs,
    build_weekly_table_specs,
    missing_tables,
    report_month_bounds,
    report_month_compact,
    report_period_label,
    resolved_table_paths,
    scene_day_dir,
    tables_complete,
    weekly_archive_file_name,
    weekly_archive_path,
    weekly_day_compact,
    weekly_day_dir,
    weekly_income_range,
    weekly_missing_tables,
    weekly_monthly_archive_file_name,
    weekly_monthly_archive_path,
    weekly_monthly_day_dir,
    weekly_monthly_missing_tables,
    weekly_monthly_resolved_table_paths,
    weekly_monthly_tables_complete,
    weekly_resolved_table_paths,
    weekly_tables_complete,
)
from sudi_rpa.scenarios.sc_21._export import (
    export_tables,
    export_weekly_monthly_tables,
    export_weekly_tables,
)


class Sc21Handler(HandlerBase):
    """一步内网场景：导出全部月报 → 打包 ZIP → 直发邮件（缺表绝不发信）。"""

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
            task_id=STEP_CODE_MONTHLY,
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
        return tables_complete(self._folder(data_date), self.data_date)

    def is_download_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("SC-21 下载跳过：全部月报已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(self.data_date, folder)
        slog.info("SC-21 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 打包 ----------------

    def _generate_report(self, folder, data_date):
        missing = missing_tables(folder, self.data_date)
        if missing:
            raise ValueError(
                "SC-21 缺少有效表文件，拒绝打包与发信：%s"
                % "、".join(item.filename for item in missing)
            )
        paths = resolved_table_paths(folder, self.data_date)
        archive = build_mail_archive(paths, folder, self.data_date)
        return {
            "output_path": archive,
            "messages": {
                "summary_message": (
                    "SC-21 月报已打包：%s（%d 张表）"
                    % (os.path.basename(archive), len(paths))
                )
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        if not tables_complete(folder, self.data_date):
            return []
        paths = resolved_table_paths(folder, self.data_date)
        return [build_mail_archive(paths, folder, self.data_date)]

    def _mail_title(self, data_date):
        return MAIL_SUBJECT.format(
            yyyymm=report_month_compact(self.data_date)
        )

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        expected = len(build_table_specs(self.data_date))
        paths = resolved_table_paths(folder, self.data_date)
        file_lines = "\n".join(
            "%d. %s" % (idx, os.path.basename(p))
            for idx, p in enumerate(paths, start=1)
        )
        zip_name = (
            os.path.basename(archive_path(folder, self.data_date))
            or archive_file_name(self.data_date)
        )
        return MAIL_BODY.format(
            period=report_period_label(self.data_date),
            packed_count=len(paths),
            expected_count=expected,
            zip_name=zip_name,
            file_lines=file_lines,
        )


class Sc21WeeklyHandler(HandlerBase):
    """一步内网周报场景：导出 8 张周报 → 打包 ZIP → 直发邮件（缺表绝不发信）。"""

    scene_name = WEEKLY_SCENE_NAME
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
            task_id=STEP_CODE_WEEKLY,
            frequency="每周二",
            recipients=recipients,
        )
        self.data_date = (data_date or "").strip()[:10]
        self._work_dir = (work_dir or "").strip()

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return weekly_day_dir(
            self._work_root(), self._ensure_data_date(data_date)
        )

    def _ensure_data_date(self, data_date=""):
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    def _download_files_complete(self, data_date):
        return weekly_tables_complete(self._folder(data_date), self.data_date)

    def is_download_complete(self, data_date):
        return weekly_tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("SC-21 周报下载跳过：8 张表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_weekly_tables(self.data_date, folder)
        slog.info("SC-21 周报下载完成 file_count=%d", len(saved))
        return "success"

    def _generate_report(self, folder, data_date):
        missing = weekly_missing_tables(folder, self.data_date)
        if missing:
            raise ValueError(
                "SC-21 周报缺少有效表文件，拒绝打包与发信：%s"
                % "、".join(item.filename for item in missing)
            )
        paths = weekly_resolved_table_paths(folder, self.data_date)
        archive = build_weekly_mail_archive(paths, folder, self.data_date)
        return {
            "output_path": archive,
            "messages": {
                "summary_message": (
                    "SC-21 周报已打包：%s（%d 张表）"
                    % (os.path.basename(archive), len(paths))
                )
            },
        }

    def _mail_attachments(self, folder, data_date):
        if not weekly_tables_complete(folder, self.data_date):
            return []
        paths = weekly_resolved_table_paths(folder, self.data_date)
        return [build_weekly_mail_archive(paths, folder, self.data_date)]

    def _mail_title(self, data_date):
        return WEEKLY_MAIL_SUBJECT.format(
            yyyymmdd=weekly_day_compact(self.data_date)
        )

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        expected = len(build_weekly_table_specs(self.data_date))
        paths = weekly_resolved_table_paths(folder, self.data_date)
        inc_start, inc_end = weekly_income_range(self.data_date)
        file_lines = "\n".join(
            "%d. %s" % (idx, os.path.basename(p))
            for idx, p in enumerate(paths, start=1)
        )
        zip_name = (
            os.path.basename(weekly_archive_path(folder, self.data_date))
            or weekly_archive_file_name(self.data_date)
        )
        return WEEKLY_MAIL_BODY.format(
            stat_date=self.data_date,
            income_start=inc_start,
            income_end=inc_end,
            packed_count=len(paths),
            expected_count=expected,
            zip_name=zip_name,
            file_lines=file_lines,
        )


class Sc21WeeklyMonthlyHandler(HandlerBase):
    """一步内网周报月度场景：导出 8 张周报月度表 → 打包 ZIP → 直发邮件（缺表绝不发信）。"""

    scene_name = WEEKLY_MONTHLY_SCENE_NAME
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
            task_id=STEP_CODE_WEEKLY_MONTHLY,
            frequency="每月1号",
            recipients=recipients,
        )
        self.data_date = (data_date or "").strip()[:10]
        self._work_dir = (work_dir or "").strip()

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return weekly_monthly_day_dir(
            self._work_root(), self._ensure_data_date(data_date)
        )

    def _ensure_data_date(self, data_date=""):
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    def _download_files_complete(self, data_date):
        return weekly_monthly_tables_complete(
            self._folder(data_date), self.data_date
        )

    def is_download_complete(self, data_date):
        return weekly_monthly_tables_complete(
            self._folder(data_date), self.data_date
        )

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("SC-21 周报月度下载跳过：8 张表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_weekly_monthly_tables(self.data_date, folder)
        slog.info("SC-21 周报月度下载完成 file_count=%d", len(saved))
        return "success"

    def _generate_report(self, folder, data_date):
        missing = weekly_monthly_missing_tables(folder, self.data_date)
        if missing:
            raise ValueError(
                "SC-21 周报月度缺少有效表文件，拒绝打包与发信：%s"
                % "、".join(item.filename for item in missing)
            )
        paths = weekly_monthly_resolved_table_paths(folder, self.data_date)
        archive = build_weekly_monthly_mail_archive(paths, folder, self.data_date)
        return {
            "output_path": archive,
            "messages": {
                "summary_message": (
                    "SC-21 周报月度已打包：%s（%d 张表）"
                    % (os.path.basename(archive), len(paths))
                )
            },
        }

    def _mail_attachments(self, folder, data_date):
        if not weekly_monthly_tables_complete(folder, self.data_date):
            return []
        paths = weekly_monthly_resolved_table_paths(folder, self.data_date)
        return [build_weekly_monthly_mail_archive(paths, folder, self.data_date)]

    def _mail_title(self, data_date):
        return WEEKLY_MONTHLY_MAIL_SUBJECT.format(
            yyyymm=report_month_compact(self.data_date)
        )

    def _mail_body(self, data_date):
        folder = self._folder(data_date)
        expected = len(build_weekly_monthly_table_specs(self.data_date))
        paths = weekly_monthly_resolved_table_paths(folder, self.data_date)
        month_start, month_end = report_month_bounds(self.data_date)
        file_lines = "\n".join(
            "%d. %s" % (idx, os.path.basename(p))
            for idx, p in enumerate(paths, start=1)
        )
        zip_name = (
            os.path.basename(weekly_monthly_archive_path(folder, self.data_date))
            or weekly_monthly_archive_file_name(self.data_date)
        )
        return WEEKLY_MONTHLY_MAIL_BODY.format(
            period=report_period_label(self.data_date),
            stat_date=month_end,
            income_start=month_start,
            income_end=month_end,
            packed_count=len(paths),
            expected_count=expected,
            zip_name=zip_name,
            file_lines=file_lines,
        )
