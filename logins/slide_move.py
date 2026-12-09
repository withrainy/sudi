# -*- coding: utf-8 -*-
"""滑块拖动（webClient + ActionChains）。"""
from __future__ import annotations

import re
import time


def _parse_left_px(style: str | None) -> float:
    text = style or ""
    pos = text.find("left")
    if pos < 0:
        raise RuntimeError("滑块 style 中无 left: %r" % (style,))
    nums = re.findall(r"\d+(?:\.\d+)?", text[pos:])
    if not nums:
        raise RuntimeError("滑块 style.left 无法解析: %r" % (style,))
    return float(nums[0])


def slide_move(
    slide_element: str,
    slide_in_bg_element: str,
    distance: int,
    *,
    web_client=None,
) -> None:
    from selenium.webdriver.common.action_chains import ActionChains

    if web_client is None:
        from packages.webdriver import webClient as web_client  # noqa: WPS433

    wc = web_client
    action = ActionChains(wc.driver)
    slide_el = wc.find_element(slide_element)
    action.click_and_hold(on_element=slide_el).perform()
    time.sleep(0.5)
    try:
        distance = int(distance)
        if distance <= 0:
            raise RuntimeError("滑块拖动距离无效: %s" % distance)
        action.move_by_offset(xoffset=1, yoffset=0).perform()
        bg_el = wc.find_element(slide_in_bg_element)
        margin_left = _parse_left_px(bg_el.get_attribute("style"))
        action.move_by_offset(xoffset=distance, yoffset=0).perform()
        time.sleep(0.5)
        # 细调；限制步数，避免 left 不更新时死循环
        for _ in range(max(distance * 2, 50)):
            if margin_left >= distance:
                break
            action.move_by_offset(xoffset=1, yoffset=0).perform()
            margin_left = _parse_left_px(bg_el.get_attribute("style"))
    finally:
        action.release(on_element=slide_el).perform()
