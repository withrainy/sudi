# -*- coding: utf-8 -*-
"""GN-34 邮件附件：小文件直发 CSV，超大则 ZIP。"""
from __future__ import annotations

import io
import os
import zipfile

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_34._const import MAIL_ATTACH_CSV_MAX_BYTES
from sudi_rpa.toolkit.mail import Attachment


def zip_display_name(csv_display_name: str) -> str:
    stem, _ext = os.path.splitext(csv_display_name)
    return stem + ".zip"


def build_mail_attachment(
    csv_path: str,
    csv_display_name: str,
) -> tuple[Attachment | None, dict[str, str]]:
    """返回 (附件, 投递说明键值)。无有效文件时 attachment 为 None。"""
    size = os.path.getsize(csv_path)
    meta = {
        "mode": "csv",
        "csv_bytes": str(size),
        "attachment_name": csv_display_name,
    }
    if size <= MAIL_ATTACH_CSV_MAX_BYTES:
        with open(csv_path, "rb") as f:
            data = f.read()
        return (
            Attachment(
                filename=csv_display_name,
                content_type="text/csv; charset=utf-8",
                content=data,
            ),
            meta,
        )

    slog.info(
        "GN-34 CSV 超过邮件直发阈值 %.1f MiB，改为 ZIP：%s",
        MAIL_ATTACH_CSV_MAX_BYTES / (1024 * 1024),
        csv_path,
    )
    arcname = os.path.basename(csv_path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(csv_path, arcname=arcname)
    zip_bytes = buf.getvalue()
    zip_name = zip_display_name(csv_display_name)
    meta.update(
        {
            "mode": "zip",
            "zip_bytes": str(len(zip_bytes)),
            "attachment_name": zip_name,
        }
    )
    return (
        Attachment(
            filename=zip_name,
            content_type="application/zip",
            content=zip_bytes,
        ),
        meta,
    )