# -*- coding: utf-8 -*-
"""摆渡邮件处理幂等。"""
from __future__ import annotations

import json
import os
from typing import Any, Iterable


def make_key(subject: str, message_id: str, payload_digest: str) -> str:
    return f"{subject}|{message_id}|{payload_digest}"


def _load(store_path: str) -> dict[str, Any]:
    if not store_path or not os.path.isfile(store_path):
        return {"processed": {}}
    with open(store_path, "r", encoding="utf-8") as handle:
        data = json.load(handle)
    if not isinstance(data, dict):
        return {"processed": {}}
    data.setdefault("processed", {})
    if not isinstance(data["processed"], dict):
        data["processed"] = {}
    return data


def seen(store_path: str, key: str) -> bool:
    if not store_path or not os.path.isfile(store_path):
        return False
    data = _load(store_path)
    return key in data.get("processed", {})


def seen_any(store_paths: Iterable[str], key: str) -> bool:
    """任一路径命中即视为已处理（兼容新旧幂等文件名）。"""
    for path in store_paths:
        if seen(path, key):
            return True
    return False


def mark(store_path: str, key: str, meta: dict[str, Any] | None = None) -> None:
    data = _load(store_path)
    data.setdefault("processed", {})[key] = meta or {}
    parent = os.path.dirname(os.path.abspath(store_path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(store_path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)


def migrate_store(primary: str, legacy_paths: Iterable[str]) -> str:
    """把旧幂等文件合并进 primary（不删旧文件）；返回 primary。"""
    data = _load(primary)
    changed = False
    for legacy in legacy_paths:
        if not legacy or legacy == primary or not os.path.isfile(legacy):
            continue
        old = _load(legacy)
        for key, meta in (old.get("processed") or {}).items():
            if key not in data["processed"]:
                data["processed"][key] = meta
                changed = True
    if changed or not os.path.isfile(primary):
        parent = os.path.dirname(os.path.abspath(primary))
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(primary, "w", encoding="utf-8") as handle:
            json.dump(data, handle, ensure_ascii=False, indent=2)
    return primary
