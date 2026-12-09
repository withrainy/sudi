# -*- coding: utf-8 -*-
"""滑块 OCR 距离（AntiCAP）。"""
from __future__ import annotations

import base64
from typing import Optional


def slide_ocr(slide_path: str, bg_path: str) -> Optional[int]:
    """匹配滑块缺口距离；失败返回 ``None``（不抛栈，便于上层重试）。"""
    import AntiCAP  # noqa: WPS433 — 运行环境提供

    try:
        with open(slide_path, "rb") as f:
            target_base64 = base64.b64encode(f.read()).decode("utf-8")
        with open(bg_path, "rb") as f:
            bg_base64 = base64.b64encode(f.read()).decode("utf-8")
        handler = AntiCAP.Handler(show_banner=False)
        result = handler.Slider_Match(
            target_base64=target_base64,
            background_base64=bg_base64,
        )
    except Exception:
        return None
    if not isinstance(result, dict):
        return None
    target = result.get("target")
    if not target or not isinstance(target, (list, tuple)) or len(target) < 3:
        return None
    try:
        distance = target[0] + (target[2] - target[0]) / 2
        return int(distance)
    except (TypeError, ValueError, IndexError):
        return None
