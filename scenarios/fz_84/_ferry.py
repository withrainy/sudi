# -*- coding: utf-8 -*-
"""FZ-84 外网飞书：本场景自己发通报正文 + 结果附件。

外网管线只投递主题/正文/附件；凭据用 ``FERRY_KEY`` 读本机配置，
发信走 ``toolkit.make_feishu``。
"""
from __future__ import annotations

import os
from typing import Any, Mapping, Sequence

from sudi_rpa.feishu_const import credentials_ok, resolve_feishu_by_key
from sudi_rpa.toolkit import make_feishu

FERRY_KEY = "FZ84服质平台工单通报RPA"
FERRY_MAIL_EARLIEST = "2026-12-08"


def _attachment_paths(paths: Sequence[str]) -> list[str]:
    kept: list[str] = []
    for path in paths:
        name = os.path.basename(path)
        if name.endswith("-通报文字.txt") or name.endswith("通报文字.txt"):
            continue
        kept.append(path)
    return kept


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
    """接收管线投递的邮件内容，完成本场景飞书推送。"""
    del subject, parsed
    cfg = resolve_feishu_by_key(FERRY_KEY, path=config_path, params=params)
    if not credentials_ok(cfg):
        raise RuntimeError(
            "FZ-84 飞书凭据不齐全 key=%r config=%r" % (FERRY_KEY, cfg.get("config_path"))
        )
    feishu = make_feishu(cfg)
    text = (body or "").strip()
    if text:
        feishu.im.send_text(text)
    sent_files = _attachment_paths(files or [])
    for path in sent_files:
        feishu.im.send_file(path)
    return {
        "key": FERRY_KEY,
        "group_name": str(cfg.get("group_name") or FERRY_KEY),
        "files": sent_files,
    }
