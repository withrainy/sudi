# -*- coding: utf-8 -*-
"""寄递资费管理平台登录：账密 + 验证码，成功后跳转客户损益服务。

壳先开浏览器并把「登录信息」传入流程参数。本模块从壳参数取账密，
假定当前页已是登录页（或已登录）。失败 raise LoginError。
"""
from __future__ import annotations

import re
import time
from typing import Any, Mapping

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.flow_params import login_info
from sudi_rpa.platforms.ems_postage.captcha import (
    check_available,
    read_captcha_text,
)
from sudi_rpa.platforms.ems_postage.const import (
    HOME_PAGE,
    LOGIN_KIND,
    LOGIN_PAGE,
    LOGOUT_URL,
)
from sudi_rpa.platforms.ems_postage.login_page import (
    is_fatal,
    read_login_feedback,
    read_login_state,
    refresh_captcha,
)

USER_INPUT = "#username"
PWD_INPUT = "#password"
CODE_INPUT = "#verify"
LOGIN_BUTTON = "#login"

JS_CLICK_SUBMIT = (
    'var b=document.getElementById("login");'
    "if(b){b.click();return true;}return false;"
)

JS_VERIFY_MAX_LEN = r"""
return (function () {
  var el = document.getElementById('verify');
  if (!el) return 4;
  var n = parseInt(el.maxLength, 10);
  return (n > 0 && n < 100) ? n : 4;
})();
"""

JS_CLEAR_ERROR = r"""
return (function () {
  try {
    var err = document.getElementById('login-error');
    if (err) { err.innerText = ''; err.style.display = 'none'; }
  } catch (e) {}
  return true;
})();
"""

JS_CLICK_LOGOUT = r"""
return (function () {
  var nodes = document.querySelectorAll('a, button, span, li, div, p');
  for (var i = 0; i < nodes.length; i++) {
    var label = (nodes[i].innerText || nodes[i].textContent || '')
      .replace(/\s+/g, '').trim();
    if (label !== '[退出]' && label !== '退出') continue;
    var rect = nodes[i].getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) continue;
    nodes[i].click();
    return true;
  }
  return false;
})();
"""


def _web():
    from packages.webdriver import webClient

    return webClient


def _wait_document_ready(timeout: float = 25) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            state = _web().execute_script("return document.readyState;")
        except Exception:  # noqa: BLE001
            state = None
        if state == "complete":
            return True
        time.sleep(0.3)
    slog.warning("等待文档就绪超时（%ss），继续尝试", timeout)
    return False


def credentials_from_params(
    params: Mapping[str, Any] | None,
) -> tuple[str, str, str]:
    """壳流程参数 ``登录信息`` → (平台地址, 用户编号, 用户密码)。"""
    mapping = params if isinstance(params, Mapping) else {}
    return login_info(mapping, default_base_url=HOME_PAGE)


def login_from_params(
    params: Mapping[str, Any] | None,
    *,
    max_attempts: int = 5,
) -> dict[str, Any]:
    """用壳传入的「登录信息」登录寄递资费管理平台。"""
    base, username, password = credentials_from_params(params)
    return login(
        username,
        password,
        home_page=base,
        max_attempts=max_attempts,
    )


def is_logged_in() -> bool:
    state = read_login_state()
    return bool(state.get("logged_in") and not state.get("on_login_page"))


def _ensure_login_form(client, home_page: str) -> bool:
    """确保当前显示登录表单；已在登录页则不刷新。"""
    state = read_login_state()
    if state.get("logged_in") and not state.get("on_login_page"):
        return True
    if state.get("has_account") or state.get("has_password"):
        return True
    targets = []
    for item in ((home_page or "").strip(), LOGIN_PAGE):
        if item and item not in targets:
            targets.append(item)
    for target in targets:
        try:
            client.open(target)
        except Exception as exc:  # noqa: BLE001
            slog.warning("打开登录页失败 %s：%s", target, exc)
            continue
        _wait_document_ready()
        state = read_login_state()
        if state.get("has_account") or state.get("has_password"):
            return True
    return False


def _captcha_max_length() -> int:
    """验证码输入框最大长度（页面 maxlength=4）。"""
    try:
        value = _web().execute_script(JS_VERIFY_MAX_LEN)
        length = int(value)
        if 0 < length < 100:
            return length
    except Exception:  # noqa: BLE001
        pass
    return 4


def normalize_captcha_code(text: str, max_length: int = 4) -> str:
    """去掉 OCR 结果里的空白，并按输入框 maxlength 截断（避免前端校验失败）。"""
    cleaned = re.sub(r"\s+", "", str(text or ""))
    return cleaned[:max(1, int(max_length or 4))]


def _raise_login(
    message: str, *, category: str = "login_failed"
) -> None:
    cat = (category or "").strip()
    if cat == "expired":
        raise LoginError(
            message,
            status="password_change_required",
            code="password_change_required",
        )
    raise LoginError(message, status="hard_fail", code="login_failed")


def login(
    username: str,
    password: str,
    *,
    home_page: str = "",
    max_attempts: int = 5,
) -> dict[str, Any]:
    """在已打开的登录页完成登录。

    Returns:
        ``{"identity": {}, "profile": {}, "steps": [...], "already": bool}``
    """
    user_name = str(username or "").strip()
    if not user_name:
        raise LoginError("登录信息缺少用户编号")
    if password is None or str(password) == "":
        raise LoginError("登录信息缺少用户密码")

    steps: list[str] = []
    client = _web()
    if (home_page or "").strip():
        slog.info("寄递资费平台地址：%s", home_page.strip())
    else:
        slog.info("寄递资费平台地址（默认）：%s", LOGIN_PAGE)

    state = read_login_state()
    if state.get("logged_in") and not state.get("on_login_page"):
        steps.append("已登录（%s）" % state.get("url", ""))
        slog.info("寄递资费平台已登录：%s", state.get("url", ""))
        return {
            "identity": {},
            "profile": {},
            "steps": steps,
            "already": True,
        }

    if not _ensure_login_form(client, home_page):
        raise LoginError("未找到寄递资费管理平台登录页")
    _wait_document_ready()
    steps.append("登录页已就绪")

    before = read_login_feedback()
    before_data = before.get("data") or {}
    before_category = str(before_data.get("category") or "")
    if is_fatal(before_category):
        _raise_login(
            str(before.get("message") or "页面已提示无法登录"),
            category=before_category,
        )

    ocr_ready = check_available()
    steps.append("验证码服务：%s" % ocr_ready["message"])
    if not ocr_ready["success"]:
        raise LoginError(str(ocr_ready["message"]))

    steps.append("等待登录框出现")
    try:
        client.wait_for_element_present(USER_INPUT, timeout=20)
    except Exception:  # noqa: BLE001
        # 部分 webClient 版本没有该方法时直接尝试输入
        time.sleep(1)
    steps.append("填写账号 %s" % user_name)
    client.input(USER_INPUT, user_name)
    time.sleep(0.5)
    steps.append("填写密码")
    client.input(PWD_INPUT, password)
    time.sleep(0.5)
    max_captcha_len = _captcha_max_length()

    logged_in = False
    for code_index in range(max(1, int(max_attempts))):
        attempt = str(code_index + 1)
        code_text, note = read_captcha_text()
        if not code_text:
            steps.append("第 %s 次：验证码没拿到 —— %s" % (attempt, note))
            refreshed = refresh_captcha()
            steps.append(
                "第 %s 次：换一张验证码 —— %s"
                % (attempt, refreshed["message"])
            )
            time.sleep(1)
            continue
        code_text = normalize_captcha_code(code_text, max_captcha_len)
        if not code_text:
            steps.append("第 %s 次：验证码为空" % attempt)
            refreshed = refresh_captcha()
            steps.append(
                "第 %s 次：换一张验证码 —— %s"
                % (attempt, refreshed["message"])
            )
            continue

        steps.append("第 %s 次：%s" % (attempt, note))
        client.input(CODE_INPUT, code_text)
        time.sleep(0.5)
        try:
            client.execute_script(JS_CLEAR_ERROR)
        except Exception:  # noqa: BLE001
            pass
        clicked = client.execute_script(JS_CLICK_SUBMIT)
        steps.append("第 %s 次：点击登录按钮（%s）" % (attempt, clicked))

        state = {}
        category = ""
        waited = 0
        while waited < 12:
            time.sleep(1)
            waited += 1
            try:
                state = read_login_state()
            except Exception:  # noqa: BLE001
                state = {}
            if state.get("logged_in"):
                logged_in = True
                break
            if state and not state.get("on_login_page"):
                logged_in = True
                break
            feedback = read_login_feedback()
            category = str((feedback.get("data") or {}).get("category") or "")
            if category not in ("", "none", "unknown"):
                # 验证码/账密错误会留在登录页；先给出页面分类结果再重试
                break

        if logged_in:
            deadline = time.time() + 10
            while time.time() < deadline:
                url = str(state.get("url") or "")
                if "/newLogin" not in url and (
                    str(state.get("ready") or "") == "complete"
                ):
                    break
                time.sleep(0.5)
                try:
                    state = read_login_state()
                except Exception:  # noqa: BLE001
                    state = {}
            steps.append(
                "第 %s 次：登录成功 -> %s" % (attempt, state.get("url", ""))
            )
            break

        feedback = read_login_feedback()
        data = feedback.get("data") or {}
        category = str(data.get("category") or category)
        matched = str(data.get("matched") or "")
        steps.append(
            "第 %s 次：登录未通过 —— 分类=%s，页面提示=%s（命中词：%s）"
            % (attempt, category, feedback.get("message"), matched)
        )
        if is_fatal(category):
            _raise_login(
                "%s（命中词：%s）" % (feedback.get("message"), matched),
                category=category,
            )
        refreshed = refresh_captcha()
        steps.append(
            "第 %s 次：换一张验证码 —— %s"
            % (attempt, refreshed["message"])
        )
        time.sleep(1)

    if not logged_in:
        final = read_login_feedback()
        steps.append(
            "登录后 URL：%s" % read_login_state().get("url", "")
        )
        detail = str(final.get("message") or "连续验证码重试未通过")
        for line in steps:
            slog.info("寄递资费平台登录：%s", line)
        raise LoginError("登录失败：%s" % detail)

    for line in steps:
        slog.info("寄递资费平台登录：%s", line)
    slog.info("寄递资费平台登录成功 login_kind=%s", LOGIN_KIND)
    return {
        "identity": {},
        "profile": {},
        "steps": steps,
        "already": False,
    }


def logout() -> bool:
    """退出寄递资费管理平台：打开 portal 退出地址，必要时点击[退出]。"""
    client = _web()
    try:
        client.open(LOGOUT_URL)
        time.sleep(1)
    except Exception as exc:  # noqa: BLE001
        slog.warning("打开退出地址失败：%s", exc)
    try:
        state = read_login_state()
    except Exception:  # noqa: BLE001
        state = {}
    if state.get("on_login_page") or not state.get("logged_in"):
        slog.info("寄递资费平台已退出或已在登录页")
        return True
    try:
        clicked = client.execute_script(JS_CLICK_LOGOUT)
        if clicked:
            slog.info("寄递资费平台已点击[退出]")
            time.sleep(1)
            state = read_login_state()
            return bool(
                state.get("on_login_page") or not state.get("logged_in")
            )
    except Exception as exc:  # noqa: BLE001
        slog.warning("点击退出失败：%s", exc)
    slog.warning("寄递资费平台退出未确认")
    return False
