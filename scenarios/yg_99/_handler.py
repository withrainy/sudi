# -*- coding: utf-8 -*-
"""YG-99 handler：下载四张原始表 → 结果工作簿 + 五段通报文字 → 内网直发邮件。"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.yg_99._const import (
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    MAIL_SUBJECT,
    ORG_CODE,
    SCENE_NAME,
    TABLE_KINDS,
    TABLE_LABELS,
)
from sudi_rpa.scenarios.yg_99._disk import (
    missing_tables,
    notice_path,
    result_path,
    scene_day_dir,
    table_path,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_99._export import export_tables
from sudi_rpa.scenarios.yg_99._report import (
    build_report,
    build_notice,
    read_notice_text,
)


class Yg99Handler(HandlerBase):
    """一步场景：下载四张表 → 结果文件与通报文字 → 发信（原始表 + 结果文件）。"""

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
            org_code=org_code or ORG_CODE,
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
        return scene_day_dir(self._work_root(), self._ensure_data_date(data_date))

    def _ensure_data_date(self, data_date=""):
        """本场景数据日固定为构造入参（yyyy-MM-dd = 文件名 yyyyMMdd）。"""
        self._data_date = self.data_date
        return self._data_date

    def _folder(self, data_date="") -> str:
        return self.scene_dir(self._ensure_data_date(data_date))

    def _tables(self, folder: str) -> dict[str, str]:
        return {
            kind: table_path(folder, self.data_date, kind)
            for kind in TABLE_KINDS
        }

    # ---------------- 下载 ----------------

    def _download_files_complete(self, data_date):
        return tables_complete(self._folder(data_date), self.data_date)

    def is_download_complete(self, data_date):
        """以四张原始表内容完整为准（比 downloaded.flag 更可靠）。"""
        return tables_complete(self._folder(data_date), self.data_date)

    def download(self, data_date=None):
        folder = self._folder()
        if self.is_download_complete(self.data_date):
            slog.info("YG-99 下载跳过：四张原始表已齐 %s", folder)
            return "skipped"
        os.makedirs(folder, exist_ok=True)
        saved = export_tables(
            self.data_date, folder, org_code=self.org_code
        )
        slog.info("YG-99 下载完成 file_count=%d", len(saved))
        return "success"

    # ---------------- 结果文件 + 通报文字 ----------------

    def _generate_report(self, folder, data_date):
        missing = missing_tables(folder, self.data_date)
        if missing:
            raise ValueError(
                "YG-99 缺少有效原始表，无法生成结果文件：%s"
                % "、".join(TABLE_LABELS.get(kind, kind) for kind in missing)
            )
        paths = self._tables(folder)
        result = build_report(
            self.data_date,
            province_t1_path=paths[TABLE_KINDS[0]],
            province_t2_path=paths[TABLE_KINDS[1]],
            city_path=paths[TABLE_KINDS[2]],
            org_path=paths[TABLE_KINDS[3]],
            output_path=result_path(folder, self.data_date),
        )
        text_path = notice_path(folder)
        with open(text_path, "w", encoding="utf-8") as fp:
            fp.write(result.notice_text)
        self._notice_text = result.notice_text
        return {
            "output_path": result.output_path,
            "messages": {
                "summary_message": (
                    "YG-99 结果文件已生成：%s（t-1 合计 %s 件，环比 %s 件）"
                    % (
                        os.path.basename(result.output_path),
                        result.stats.get("total_current"),
                        result.stats.get("total_diff"),
                    )
                ),
                "notice_text": result.notice_text,
            },
        }

    # ---------------- 发信 ----------------

    def _mail_attachments(self, folder, data_date):
        """附件口径：结果文件 + 四张原始数据表（通报文字放正文）。"""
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
        folder = self._folder(data_date)
        # processed.flag 已存在（补发邮件）时 process 不再回填，从盘上回读。
        text = read_notice_text(notice_path(folder))
        if text:
            self._notice_text = text
            return text
        # 历史目录没有通报文字文件时，按四张原始表重新组装正文（不改结果文件）。
        tables = self._tables(folder)
        for kind in TABLE_KINDS:
            if not os.path.isfile(tables[kind]):
                raise FileNotFoundError(
                    "YG-99 缺少原始表，无法组装通报正文：%s" % tables[kind]
                )
        self._notice_text = build_notice(self.data_date, tables)
        return self._notice_text
