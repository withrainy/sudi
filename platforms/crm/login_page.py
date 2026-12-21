# -*- coding: utf-8 -*-
"""CRM 登录页状态：失败分类、验证码刷新、强制改密页。"""
from __future__ import annotations

from typing import Any

from sudi_rpa import logger as slog

JS_READ_LOGIN_TEXT = r"""
return (function () {
  var messages = [];
  var selectors = [
    '.el-message__content', '.el-message', '.ant-message-notice-content',
    '.el-form-item__error', '.error-msg', '.errmsg', '.tips', '.invalid-feedback',
    '[class*="error"]', '[class*="alert"]'
  ];
  for (var i = 0; i < selectors.length; i++) {
    var nodes = document.querySelectorAll(selectors[i]);
    for (var j = 0; j < nodes.length; j++) {
      var text = (nodes[j].innerText || '').replace(/\s+/g, ' ').trim();
      if (text && text.length <= 120 && messages.indexOf(text) < 0) messages.push(text);
    }
  }
  var body = (document.body.innerText || '').replace(/\s+/g, ' ').trim();
  return {
    messages: messages.slice(0, 12),
    body: body.slice(0, 2000),
    url: location.href,
    title: document.title
  };
})();
"""

JS_REFRESH_CAPTCHA = r"""
return (function () {
  var selectors = [
    '.code-img-suffix', 'img[src*="code"]', 'img[src*="captcha"]',
    '.captcha-img', '.verify-code img', 'img[alt*="验证码"]'
  ];
  for (var i = 0; i < selectors.length; i++) {
    var img = document.querySelector(selectors[i]);
    if (!img) continue;
    try { img.click(); } catch (e) {
      return { refreshed: false, reason: 'click_failed:' + String(e), selector: selectors[i] };
    }
    return { refreshed: true, selector: selectors[i], tag: img.tagName };
  }
  return { refreshed: false, reason: 'no_captcha_image' };
})();
"""

# 先判过期/锁定，再验证码，最后密码错：「密码已过期」里也含「密码」。
_RULES = (
    ("expired", (
        "密码已过期", "密码过期", "密码已失效", "有效期已到",
        "需要修改密码", "密码即将过期", "密码将于", "密码有效期",
    )),
    ("locked", (
        "账号已锁定", "账户已锁定", "账号被锁定", "账户被冻结",
        "密码错误次数过多", "账号已被停用", "账户已停用",
    )),
    ("captcha", (
        "验证码错误", "验证码不正确", "验证码有误", "验证码不能为空",
        "校验码错误", "校验码不正确", "校验码", "图形验证码", "验证码已失效",
    )),
    ("password", (
        "用户名或密码错误", "账号或密码错误", "密码错误", "用户名不存在",
        "账号不存在", "用户不存在",
    )),
    ("network", ("请求超时", "网络异常", "连接失败", "服务不可用")),
)

_PASSWORD_PAGE_MARKS = (
    "修改密码", "重置密码", "设置新密码", "changePassword", "modifyPwd",
    "updatePassword",
)


def _web():
    from packages.webdriver import webClient

    return webClient


def classify(text: str) -> str:
    lowered = str(text or "").lower()
    for category, keywords in _RULES:
        for keyword in keywords:
            if keyword.lower() in lowered:
                return category
    return "unknown"


def read_login_feedback() -> dict[str, Any]:
    try:
        raw = _web().execute_script(JS_READ_LOGIN_TEXT) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("读取登录页提示失败：%s", exc)
        return {"success": False, "message": "读取登录页失败：%s" % exc, "data": None}

    messages = raw.get("messages") or []
    body = raw.get("body") or ""
    url = str(raw.get("url") or "")
    title = str(raw.get("title") or "")

    matched = ""
    category = "none"
    for text in list(messages) + [body]:
        found = classify(text)
        if found != "unknown":
            category, matched = found, text
            break

    on_password_page = any(
        mark.lower() in (url + title).lower() for mark in _PASSWORD_PAGE_MARKS
    )
    if on_password_page and category in ("none", "unknown"):
        category = "expired"

    label = {
        "captcha": "验证码错误",
        "expired": "密码过期或需强制改密",
        "locked": "账号被锁定",
        "password": "账号或密码错误",
        "network": "网络或服务异常",
        "unknown": "未识别的失败原因",
        "none": "页面没有报错提示",
    }.get(category, category)

    return {
        "success": True,
        "message": label,
        "data": {
            "category": category,
            "matched": str(matched)[:300],
            "messages": messages,
            "on_password_page": on_password_page,
            "url": url,
            "title": title,
        },
    }


def refresh_captcha() -> dict[str, Any]:
    try:
        result = _web().execute_script(JS_REFRESH_CAPTCHA) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("刷新验证码失败：%s", exc)
        return {"success": False, "message": "刷新验证码失败：%s" % exc, "data": None}
    if result.get("refreshed"):
        slog.info("验证码已刷新（%s）", result.get("selector"))
        return {"success": True, "message": "验证码已刷新", "data": result}
    return {
        "success": False,
        "message": "没找到验证码图片：%s" % result.get("reason"),
        "data": result,
    }


def is_fatal(category: str) -> bool:
    return (category or "").strip() in ("expired", "locked", "password")
