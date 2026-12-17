# -*- coding: utf-8 -*-
"""GN-36 邮件附件：三张原始表打包为 ZIP，避免超出邮件发送限制。"""
from __future__ import annotations

import os
import tempfile
import zipfile

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.gn_36._const import ARCHIVE_FILE_TEMPLATE
from sudi_rpa.scenarios.gn_36._disk import report_month_compact


def archive_file_name(data_date: str) -> str:
    """压缩包：客户量收分析报表_<YYYYMM>.zip。"""
    return ARCHIVE_FILE_TEMPLATE.format(
        month=report_month_compact(data_date)
    )


def archive_path(folder: str, data_date: str) -> str:
    return os.path.join(folder, archive_file_name(data_date))


def _archive_is_valid(path: str, expected_names: list[str]) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        with zipfile.ZipFile(path, "r") as archive:
            return (
                archive.namelist() == expected_names
                and archive.testzip() is None
            )
    except (OSError, zipfile.BadZipFile):
        return False


def build_mail_archive(
    source_paths: list[str],
    folder: str,
    data_date: str,
) -> str:
    """将三张原始表打包为 ZIP 并校验；已有有效压缩包则直接复用。"""
    if not source_paths:
        raise ValueError("GN-36 缺少可打包的原始表")
    names = [os.path.basename(path) for path in source_paths]
    if len(set(names)) != len(names):
        raise ValueError("GN-36 原始表文件名重复，无法安全打包")
    target = archive_path(folder, data_date)
    if _archive_is_valid(target, names):
        try:
            target_mtime = os.path.getmtime(target)
            fresh = all(
                os.path.getmtime(path) <= target_mtime
                for path in source_paths
            )
        except OSError:
            fresh = False
        if fresh:
            slog.info("GN-36 原始表 ZIP 已存在且有效，复用：%s", target)
            return target
        slog.info("GN-36 原始表已更新，重新打包 ZIP：%s", target)
    os.makedirs(folder, exist_ok=True)
    fd, staged = tempfile.mkstemp(
        prefix=".gn36_raw_", suffix=".zip", dir=folder
    )
    os.close(fd)
    try:
        with zipfile.ZipFile(
            staged,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
            allowZip64=True,
        ) as archive:
            for path, name in zip(source_paths, names):
                if not os.path.isfile(path):
                    raise FileNotFoundError(
                        "GN-36 原始表不存在，无法打包：%s" % path
                    )
                archive.write(path, arcname=name)
        if not _archive_is_valid(staged, names):
            raise ValueError("GN-36 原始表 ZIP 校验失败，不落盘")
        os.replace(staged, target)
    except Exception:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    slog.info(
        "GN-36 原始表 ZIP 完成：3 张表 path=%s bytes=%d",
        target,
        os.path.getsize(target),
    )
    return target
