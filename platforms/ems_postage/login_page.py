# -*- coding: utf-8 -*-
"""寄递资费管理平台登录页状态：失败分类、验证码刷新、登录成功判断。"""
from __future__ import annotations

import time
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.platforms.ems_postage.const import REPORT_HOST

JS_LOGIN_STATE = r"""
return (function () {
  function shown(el) {
    if (!el) return false;
    var r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }
  var account = document.querySelector('#username')
        || document.querySelector('input[placeholder="请输入用户名"]');
  var pwd = document.querySelector('#password')
        || document.querySelector('input[placeholder="请输入密码"]');
  var verify = document.querySelector('#verify')
        || document.querySelector('input[placeholder="请输入验证码"]');
  var body = (document.body ? (document.body.innerText || '') : '')
    .replace(/\s+/g, ' ').trim();
  return {
    url: String(location.href || ''),
    host: String(location.host || ''),
    title: String(document.title || ''),
    ready: String(document.readyState || ''),
    has_account: shown(account),
    has_password: shown(pwd),
    has_verify: shown(verify),
    has_logout: body.indexOf('退出') >= 0,
    body_len: body.length,
    body_head: body.slice(0, 120)
  };
})();
"""

JS_READ_LOGIN_TEXT = r"""
return (function () {
  var messages = [];
  var selectors = [
    '#login-error', '#verify-error', '.error-message', '.el-message__content', '.el-message',
    '.ant-message-notice-content', '.layui-layer-content', '.layui-layer',
    '.error-msg', '.errmsg', '.tips', '.invalid-feedback',
    '[class*="error"]', '[class*="alert"]'
  ];
  for (var i = 0; i < selectors.length; i++) {
    var nodes = document.querySelectorAll(selectors[i]);
    for (var j = 0; j < nodes.length; j++) {
      var text = (nodes[j].innerText || '').replace(/\s+/g, ' ').trim();
      if (text && text.length <= 160 && messages.indexOf(text) < 0) {
        messages.push(text);
      }
    }
  }
  var body = (document.body ? (document.body.innerText || '') : '')
    .replace(/\s+/g, ' ').trim();
  return {
    messages: messages.slice(0, 12),
    body: body.slice(0, 2000),
    url: String(location.href || ''),
    title: String(document.title || '')
  };
})();
"""

JS_REFRESH_CAPTCHA = r"""
return (function () {
  try {
    var err = document.getElementById('login-error');
    if (err) { err.innerText = ''; err.style.display = 'none'; }
  } catch (e) {}
  var img = document.getElementById('imgVerify')
        || document.querySelector('.verify-img img')
        || document.querySelector('img[alt*="验证码"]');
  if (!img) return {refreshed: false, reason: 'no_captcha_image'};
  try {
    // 直接点击验证码图片：点击事件会冒泡到外层 <a>，两种绑定方式都能触发刷新
    img.click();
    return {refreshed: true, tag: 'IMG'};
  } catch (e) {
    return {refreshed: false, reason: 'click_failed:' + String(e)};
  }
})();
"""

JS_CAPTCHA_SRC = r"""
return (function () {
  var img = document.getElementById('imgVerify')
        || document.querySelector('.verify-img img')
        || document.querySelector('img[alt*="验证码"]');
  return img ? String(img.src || '') : '';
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
        "最多 4 个字", "最多4个字", "请输入验证码",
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


def _captcha_src() -> str:
    try:
        return str(_web().execute_script(JS_CAPTCHA_SRC) or "")
    except Exception:  # noqa: BLE001
        return ""


def _click_refresh() -> dict[str, Any]:
    try:
        result = _web().execute_script(JS_REFRESH_CAPTCHA) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("点击验证码刷新失败：%s", exc)
        return {"refreshed": False, "reason": "click_failed:%s" % exc}
    return result if isinstance(result, dict) else {}


def refresh_captcha(timeout: float = 6.0) -> dict[str, Any]:
    """点击验证码图片刷新，并等待图片地址确实变化后再返回。"""
    before = _captcha_src()
    result = _click_refresh()
    if not result.get("refreshed"):
        return {
            "success": False,
            "message": "没找到验证码图片：%s" % result.get("reason"),
            "data": result,
        }
    deadline = time.time() + max(float(timeout), 0.5)
    src = before
    while time.time() < deadline:
        time.sleep(0.3)
        src = _captcha_src()
        if src and src != before:
            slog.info("验证码已刷新（图片地址已变化）")
            return {
                "success": True,
                "message": "验证码已刷新",
                "data": {"tag": result.get("tag")},
            }
    # 某些页面把点击事件绑在外层 <a> 上，再补点一次外层链接
    try:
        _web().execute_script(
            "var img=document.getElementById('imgVerify');"
            "if(img && img.parentElement && img.parentElement.tagName==='A'){"
            "img.parentElement.click();return true;}return false;"
        )
    except Exception:  # noqa: BLE001
        pass
    deadline = time.time() + max(float(timeout), 0.5)
    while time.time() < deadline:
        time.sleep(0.3)
        src = _captcha_src()
        if src and src != before:
            slog.info("验证码已刷新（点击外层链接后地址变化）")
            return {
                "success": True,
                "message": "验证码已刷新",
                "data": {"tag": "A"},
            }
    return {
        "success": False,
        "message": "点击验证码后图片未刷新",
        "data": {"before": before[:80], "after": src[:80]},
    }


def read_login_state() -> dict[str, Any]:
    try:
        state = _web().execute_script(JS_LOGIN_STATE) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("读取登录页状态失败：%s", exc)
        return {}
    url = str(state.get("url") or "")
    lowered = url.lower()
    state["is_login_url"] = (
        ("login" in lowered) or ("signin" in lowered) or ("/sso" in lowered)
    )
    state["on_login_page"] = bool(
        state.get("has_account")
        or state.get("has_password")
        or state["is_login_url"]
    )
    host = str(state.get("host") or "")
    state["logged_in"] = bool(
        not state["on_login_page"]
        and (
            state.get("has_logout")
            or "ems-postage-app" in lowered
            or "客户损益服务" in str(state.get("title") or "")
            or host.split(":")[0] == REPORT_HOST
        )
    )
    return state


def is_fatal(category: str) -> bool:
    return (category or "").strip() in ("expired", "locked", "password")
