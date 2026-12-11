# -*- coding: utf-8 -*-
"""本机飞书凭据文件（按配置键）。

场景在各自包里声明 ``FERRY_KEY``；凭据不进仓，读壳「配置路径」下：

``{配置路径}/feishu_config.json``

```json
{
  "FZ84服质平台工单通报RPA": {
    "app_id": "cli_xxx",
    "app_secret": "xxx",
    "chat_id": "oc_xxx",
    "群聊名": "FZ84服质平台工单通报RPA"
  }
}
```

场景注册与推送逻辑见 ``ferry_registry`` / 各场景 ``ferry_feishu``。
"""
from __future__ import annotations

import json
import os
from typing import Any, Mapping

DEFAULT_CONFIG_NAME = "feishu_config.json"
DEFAULT_CONFIG_DIR = r"D:\RPA\config"


def _pick(row: Mapping[str, Any], *keys: str) -> str:
    for key in keys:
        text = str(row.get(key) or "").strip()
        if text:
            return text
    return ""


def resolve_config_dir(params: Mapping[str, Any] | None = None) -> str:
    """壳「配置路径」→ 本机配置目录。"""
    if isinstance(params, Mapping):
        folder = _pick(params, "配置路径", "config_dir", "config_path")
        if folder:
            return os.path.expanduser(folder)
    return DEFAULT_CONFIG_DIR


def resolve_config_path(
    params: Mapping[str, Any] | None = None,
    work_base: str = "",
) -> str:
    """``{配置路径}/feishu_config.json``。"""
    del work_base
    return os.path.join(resolve_config_dir(params), DEFAULT_CONFIG_NAME)


def load_feishu_store(path: str) -> dict[str, dict[str, Any]]:
    text_path = (path or "").strip()
    if not text_path or not os.path.isfile(text_path):
        return {}
    try:
        with open(text_path, "r", encoding="utf-8") as fh:
            raw = json.load(fh)
    except (OSError, UnicodeError, json.JSONDecodeError, TypeError, ValueError):
        return {}
    if not isinstance(raw, dict):
        return {}
    out: dict[str, dict[str, Any]] = {}
    for key, value in raw.items():
        name = str(key or "").strip()
        if not name or not isinstance(value, dict):
            continue
        out[name] = dict(value)
    return out


def _entry_credentials(entry: Mapping[str, Any]) -> dict[str, str]:
    return {
        "app_id": _pick(entry, "app_id", "feishu_key", "appId"),
        "app_secret": _pick(entry, "app_secret", "feishu_secret", "appSecret"),
        "chat_id": _pick(entry, "chat_id", "group_id", "feishu_group_id"),
        "group_name": _pick(entry, "群聊名", "group_name", "group", "name"),
    }


def resolve_feishu_by_key(
    key: str,
    *,
    path: str = "",
    params: Mapping[str, Any] | None = None,
    store: Mapping[str, Mapping[str, Any]] | None = None,
) -> dict[str, Any]:
    """配置键 → 本机凭据。"""
    name = str(key or "").strip()
    cfg_path = (path or "").strip() or resolve_config_path(params)
    table = store if store is not None else load_feishu_store(cfg_path)
    entry = table.get(name) if name else None
    if not isinstance(entry, Mapping):
        entry = {}
    creds = _entry_credentials(entry)
    return {
        "key": name,
        "group_name": creds["group_name"] or name,
        "app_id": creds["app_id"],
        "app_secret": creds["app_secret"],
        "chat_id": creds["chat_id"],
        "config_path": cfg_path,
    }


def credentials_ok(cfg: Mapping[str, Any]) -> bool:
    return bool(
        str(cfg.get("app_id") or "").strip()
        and str(cfg.get("app_secret") or "").strip()
        and str(cfg.get("chat_id") or "").strip()
    )
