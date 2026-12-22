# -*- coding: utf-8 -*-
"""GN-100 handler：页面取数 → 原始数据落盘 → 写入两张月度累计结果表 → 发信。"""
from __future__ import annotations

import os

from sudi_rpa import contracts
from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gn_100._const import (
    DATA_KEYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    MAIL_BODY,
    MAIL_MODULE,
    REPORT_TITLE,
    SCENE_NAME,
    SUBJECT_PREFIX,
)
from sudi_rpa.scenarios.gn_100._disk import (
    find_previous_result,
    raw_path,
    result_file_name,
    result_path,
    scene_day_dir,
)
from sudi_rpa.scenarios.gn_100._page import download_all
from sudi_rpa.scenarios.gn_100._report import (
    build_result_file,
    read_raw_xlsx,
    raw_files_complete,
)


class Gn100Handler(HandlerBase):
    """一步场景：读取两张页面结果表 → 月度累计结果表 → 发信（两份结果文件）。"""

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
        report_user_code: str = "",
    ):
        super().__init__(
            task_id=DEMAND,
            frequency="每日7点",
            org_code=org_code,
            recipients=recipients,
        )
        self.data_date = (data_date or "").strip()[:10]
        self._work_dir = (work_dir or "").strip()
        self.report_user_code = (report_user_code or "").strip()

    # ---------------- 目录 / 数据日 ----------------

    def _work_root(self) -> str:
        if self._work_dir:
            return self._work_dir
        return os.path.join(get_root_dir(), self.task_id)

    def scene_dir(self, data_date):
        return scene_day_dir(self._work_root(), data_date)

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（yyyy-MM-dd）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    # ---------------- 下载（页面取数） ----------------

    def _download_files_complete(self, data_date):
        return raw_files_complete(self._folder(data_date))

    def is_download_complete(self, data_date):
        """直接校验两份原始 JSON，避免旧 downloaded.flag 掩盖缺失文件。"""
        return raw_files_complete(self._folder(data_date))

    def download(self, data_date=None):
        folder = self._folder()
        if raw_files_complete(folder):
            slog.info("GN-100 下载跳过：原始数据已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        out_paths = {kind: raw_path(folder, kind) for kind in DATA_KEYS}
        download_all(
            self.data_date,
            out_paths,
            user_code=self.report_user_code,
        )
        slog.info("GN-100 下载完成 数据日=%s", self.data_date)
        return "success"

    # ---------------- 结果表 ----------------

    def _generate_report(self, folder, data_date):
        outputs: list[str] = []
        for kind in DATA_KEYS:
            raw = read_raw_xlsx(
                raw_path(folder, kind), kind, self.data_date
            )
            base = find_previous_result(
                self._work_root(), kind, self.data_date
            )
            out = result_path(folder, kind, self.data_date)
            build_result_file(
                kind,
                raw,
                self.data_date,
                base_path=base,
                output_path=out,
            )
            outputs.append(out)
        summary = "GN-100 结果文件已生成：%s" % "、".join(
            os.path.basename(path) for path in outputs
        )
        return {
            "output_path": outputs[0],
            "result_paths": outputs,
            "messages": {"summary_message": summary},
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        attachments: list[str] = []
        for kind in DATA_KEYS:
            path = result_path(folder, kind, self.data_date)
            if os.path.isfile(path):
                attachments.append(path)
        return attachments

    def _mail_title(self, data_date):
        return contracts.ferry_subject(
            SUBJECT_PREFIX,
            MAIL_MODULE,
            self.data_date,
            self.data_date,
        )

    def _mail_body(self, data_date):
        content = MAIL_BODY.format(
            data_date=self.data_date,
            file1=result_file_name(DATA_KEYS[0], self.data_date),
            file2=result_file_name(DATA_KEYS[1], self.data_date),
            report_title=REPORT_TITLE,
        )
        return contracts.build_ferry_body(
            content,
            demand_code=DEMAND,
            module=MAIL_MODULE,
            period="%s~%s" % (self.data_date, self.data_date),
        )
