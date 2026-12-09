# -*- coding: utf-8 -*-
"""设计器 ``core.logger``（loguru）；本地无 core 时回退 stdlib。

对外 ``info`` / ``warning`` / ``error`` 兼容 ``%`` 占位（与 logging.Logger 调用习惯一致）。
"""
from __future__ import annotations

from typing import Any


def _format(msg: str, args: tuple[Any, ...]) -> str:
    if not args:
        return str(msg)
    try:
        return msg % args
    except Exception:
        return "%s %s" % (msg, " ".join(str(a) for a in args))


try:
    from core.logger import logger as _core  # noqa: WPS433 — 设计器运行时
except ImportError:  # pragma: no cover — 本地/单测
    import logging

    _fallback = logging.getLogger("sudi_rpa")

    def info(msg: str, *args: Any) -> None:
        _fallback.info("%s", _format(msg, args))

    def warning(msg: str, *args: Any) -> None:
        _fallback.warning("%s", _format(msg, args))

    def error(msg: str, *args: Any) -> None:
        _fallback.error("%s", _format(msg, args))

    def debug(msg: str, *args: Any) -> None:
        _fallback.debug("%s", _format(msg, args))

else:

    def info(msg: str, *args: Any) -> None:
        _core.info(_format(msg, args))

    def warning(msg: str, *args: Any) -> None:
        _core.warning(_format(msg, args))

    def error(msg: str, *args: Any) -> None:
        _core.error(_format(msg, args))

    def debug(msg: str, *args: Any) -> None:
        _core.debug(_format(msg, args))
