# -*- coding: utf-8 -*-
"""新一代登录错误提示分类（纯文本规则，不依赖浏览器 / OCR）。"""
from __future__ import annotations

import re
from typing import Iterable, Tuple

# 规则按优先级从高到低排列：锁定 / 停用 / 密码过期 / 需改密 / 验证码 / 凭据错误。
# 平台提示文案以真实页面为准；未命中规则时由调用方保留原文，按“未知错误”处理。
_LOGIN_ERROR_RULES: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    (
        "account_locked",
        (
            "锁定",
            "锁住",
            "已冻结",
            "账户冻结",
            "账号冻结",
            "locked",
        ),
    ),
    (
        "account_disabled",
        (
            "已停用",
            "停用",
            "已禁用",
            "禁用",
            "已注销",
            "disabled",
            "deactivated",
            "inactive",
        ),
    ),
    (
        "password_expired",
        (
            "密码已过期",
            "密码过期",
            "密码已失效",
            "password expired",
            "password has expired",
        ),
    ),
    (
        "password_change_required",
        (
            "请修改密码",
            "需修改密码",
            "需要修改密码",
            "修改初始密码",
            "首次登录请修改",
            "must change password",
        ),
    ),
    (
        "captcha_error",
        (
            "验证码错误",
            "验证码不正确",
            "验证码有误",
            "验证码失败",
            "验证码无效",
            "验证码不匹配",
            "验证码已过期",
            "验证码超时",
            "captcha",
        ),
    ),
    (
        "invalid_credentials",
        (
            "用户名或密码错误",
            "用户名或密码不正确",
            "用户名或密码有误",
            "密码错误",
            "密码不正确",
            "密码有误",
            "用户名错误",
            "用户名不存在",
            "用户不存在",
            "账号不存在",
            "账户不存在",
            "工号不存在",
            "认证失败",
            "invalid password",
            "incorrect password",
            "invalid credentials",
            "authentication failed",
            "user not found",
        ),
    ),
)


def _normalize(text: str) -> str:
    """去空白 + 转小写，避免页面文案里的空格/大小写影响匹配。"""
    return re.sub(r"\s+", "", str(text or "")).lower()


_NORMALIZED_RULES: Tuple[Tuple[str, Tuple[str, ...]], ...] = tuple(
    (status, tuple(_normalize(keyword) for keyword in keywords))
    for status, keywords in _LOGIN_ERROR_RULES
)


def classify_login_texts(texts: Iterable[str]) -> Tuple[str, str]:
    """按优先级在多段页面提示中匹配登录错误。

    返回 ``(status, matched_text)``；完全未命中时返回 ``("", "")``，由调用方决定
    是否按未知错误处理。
    """
    normalized = [
        (str(text), _normalize(text))
        for text in (texts or ())
        if str(text or "").strip()
    ]
    if not normalized:
        return "", ""
    for status, keywords in _NORMALIZED_RULES:
        for original, text in normalized:
            if any(keyword and keyword in text for keyword in keywords):
                return status, original
    return "", ""


def classify_login_message(text: str) -> str:
    """单段提示文本 → 登录错误分类；未命中返回空串。"""
    return classify_login_texts([text])[0]


__all__ = ["classify_login_message", "classify_login_texts"]
