# -*- coding: utf-8 -*-
"""FZ-101 原子替换小工具（Windows 上短暂占用时重试）。"""
from __future__ import annotations

import os
import time


def replace_file(
    source: str,
    dest: str,
    *,
    attempts: int = 8,
    delay: float = 0.05,
) -> str:
    last_error: Exception | None = None
    for index in range(max(1, int(attempts or 1))):
        try:
            os.replace(source, dest)
            return dest
        except PermissionError as exc:
            last_error = exc
            if index + 1 < attempts:
                time.sleep(max(0.0, float(delay or 0)))
    if last_error is not None:
        raise last_error
    os.replace(source, dest)
    return dest
