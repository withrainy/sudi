# -*- coding: utf-8 -*-
"""GN-100 外网飞书：从摆渡邮件获取结果附件并发送到指定飞书群。

外网管线按邮件主题 `[...][GN-100][...][FEISHU]` 路由到本场景；
凭据通过 ``FERRY_KEY`` 从壳「配置路径」下的 ``feishu_config.json`` 读取。
"""
from __future__ import annotations

import os
from typing import Any, Mapping, Sequence

from sudi_rpa.feishu_const import credentials_ok, resolve_feishu_by_key
from sudi_rpa.toolkit import make_feishu
from sudi_rpa.scenarios.gn_100._image import xlsx_data_area_to_png

FERRY_KEY = "GN100量收日报RPA"
FERRY_MAIL_EARLIEST = "2026-12-21"
_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp")


def _attachment_paths(files: Sequence[str] | None) -> list[str]:
    paths = [
        str(path).strip()
        for path in (files or [])
        if str(path).strip()
    ]
    if not paths:
        raise ValueError("GN-100 摆渡邮件无附件，无法发送飞书")
    missing = [path for path in paths if not os.path.isfile(path)]
    if missing:
        raise FileNotFoundError(
            "GN-100 摆渡附件不存在：%s" % "、".join(missing)
        )
    return paths


def ferry_feishu(
    *,
    subject: str = "",
    body: str = "",
    files: Sequence[str] | None = None,
    parsed: Mapping[str, Any] | None = None,
    config_path: str = "",
    params: Mapping[str, Any] | None = None,
    **_: Any,
) -> dict[str, Any]:
    """外网邮箱壳调用：将 GN-100 结果附件发送到对应飞书群。"""
    del subject, parsed
    cfg = resolve_feishu_by_key(FERRY_KEY, path=config_path, params=params)
    if not credentials_ok(cfg):
        raise RuntimeError(
            "GN-100 飞书凭据不齐全 key=%r config=%r"
            % (FERRY_KEY, cfg.get("config_path"))
        )
    paths = _attachment_paths(files)
    images: list[str] = []
    for path in paths:
        if path.lower().endswith((".xlsx", ".xlsm")):
            images.append(xlsx_data_area_to_png(path))
        else:
            images.append(path)
    feishu = make_feishu(cfg)
    text = (body or "").strip()
    if text:
        feishu.im.send_text(text)
    for path in images:
        if path.lower().endswith(_IMAGE_EXTS):
            feishu.im.send_image(path)
        else:
            feishu.im.send_file(path)
    return {
        "key": FERRY_KEY,
        "group_name": str(cfg.get("group_name") or FERRY_KEY),
        "files": images,
        "source_files": paths,
    }
