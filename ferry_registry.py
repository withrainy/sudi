# -*- coding: utf-8 -*-
"""外网飞书摆渡：场景自管逻辑，按 DEMAND 注册。

场景包导出：

- ``DEMAND``
- ``ferry_feishu(...)`` 可调用
- ``FERRY_KEY``：本机 ``feishu_config.json`` 顶层键
- ``FERRY_MAIL_EARLIEST``：``YYYY-MM-DD``

管线只扫邮箱、解析主题，把主题/正文/附件交给对应 ``ferry_feishu``；
发飞书由场景自己用 toolkit 完成。
"""
from __future__ import annotations

import datetime as dt
import importlib
import pkgutil
from dataclasses import dataclass
from typing import Any, Callable, Mapping, Optional

from sudi_rpa import logger as slog
from sudi_rpa.feishu_const import (
    credentials_ok,
    load_feishu_store,
    resolve_config_path,
    resolve_feishu_by_key,
)

_FerryHandler = Callable[..., Any]

_REGS: dict[str, "FerryRegistration"] = {}
_LOADED = False


@dataclass(frozen=True)
class FerryRegistration:
    demand: str
    key: str
    mail_earliest: dt.date
    handler: _FerryHandler
    module_name: str


def _parse_day(raw: Any) -> Optional[dt.date]:
    text = str(raw or "").strip()
    if not text:
        return None
    try:
        return dt.date.fromisoformat(text[:10])
    except ValueError:
        return None


def _ensure_loaded() -> None:
    global _LOADED
    if _LOADED:
        return
    _LOADED = True
    import sudi_rpa.scenarios as pkg

    for info in pkgutil.iter_modules(pkg.__path__):
        if info.name.startswith("_"):
            continue
        mod_name = "sudi_rpa.scenarios.%s" % info.name
        try:
            mod = importlib.import_module(mod_name)
        except Exception:
            slog.error("加载场景失败（飞书注册）: %s", info.name)
            continue
        demand = str(getattr(mod, "DEMAND", "") or "").strip()
        handler = getattr(mod, "ferry_feishu", None)
        key = str(getattr(mod, "FERRY_KEY", "") or getattr(mod, "FEISHU_KEY", "") or "").strip()
        earliest = _parse_day(getattr(mod, "FERRY_MAIL_EARLIEST", None))
        if not demand or not callable(handler) or not key or earliest is None:
            continue
        _REGS[demand] = FerryRegistration(
            demand=demand,
            key=key,
            mail_earliest=earliest,
            handler=handler,
            module_name=mod_name,
        )
        slog.info(
            "已注册外网飞书 demand=%s key=%s earliest=%s module=%s",
            demand,
            key,
            earliest,
            mod_name,
        )


def list_ferry_demands() -> list[str]:
    _ensure_loaded()
    return sorted(_REGS)


def get_ferry(demand: str) -> Optional[FerryRegistration]:
    _ensure_loaded()
    return _REGS.get(str(demand or "").strip())


def mail_earliest_for_demand(demand: str) -> Optional[dt.date]:
    reg = get_ferry(demand)
    return reg.mail_earliest if reg else None


def enabled_ferry_demands(
    params: Mapping[str, Any] | None = None,
    *,
    config_path: str = "",
) -> set[str]:
    """已注册且本机凭据齐全的场景。"""
    _ensure_loaded()
    path = (config_path or "").strip() or resolve_config_path(params)
    store = load_feishu_store(path)
    out: set[str] = set()
    for demand, reg in _REGS.items():
        cfg = resolve_feishu_by_key(reg.key, path=path, store=store)
        if credentials_ok(cfg):
            out.add(demand)
    return out


def reset_ferry_registry_for_tests() -> None:
    """单测用：清空注册缓存。"""
    global _LOADED
    _REGS.clear()
    _LOADED = False
