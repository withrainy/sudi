# -*- coding: utf-8 -*-
"""CRM 登录：账密 + 验证码，成功后读 userInfo。

壳先开浏览器，并把「登录信息」传入流程参数。本模块从壳参数取账密，假定当前页已是 CRM。失败 raise LoginError。
"""
from __future__ import annotations

import json
import time
from typing import Any, Mapping

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.flow_params import first_mapping, login_info
from sudi_rpa.platforms.crm.captcha import check_available, read_captcha_text
from sudi_rpa.platforms.crm.const import HOME_PAGE, USER_INFO_KEY
from sudi_rpa.platforms.crm.identity import build_identity, storage_keys, wait_user_profile
from sudi_rpa.platforms.crm.login_page import is_fatal, read_login_feedback, refresh_captcha

USER_INPUT = 'input[placeholder="请输入登录账号"]'
PWD_INPUT = 'input[placeholder="请填写密码"]'
CODE_INPUT = 'input[placeholder="请填写验证码"]'

JS_CLICK_SUBMIT = (
    'var b=document.querySelector(\'[class*="submit-btn"]\');'
    "if(b){b.click();return true;}return false;"
)

JS_LOGIN_STATE = r"""
return (function () {
  function shown(el) {
    if (!el) return false;
    var r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }
  var account = document.querySelector('input[placeholder="请输入登录账号"]');
  var pwd = document.querySelector('input[placeholder="请填写密码"]');
  var body = (document.body ? (document.body.innerText || '') : '').replace(/\s+/g, ' ').trim();
  return {
    url: location.href,
    title: document.title,
    has_account: shown(account),
    has_password: shown(pwd),
    body_len: body.length,
    body_head: body.slice(0, 80)
  };
})();
"""


def _web():
    from packages.webdriver import webClient

    return webClient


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
        state.get("has_account") or state.get("has_password") or state["is_login_url"]
    )
    return state


def _wait_document_ready(timeout: float = 25) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        state = _web().execute_script("return document.readyState;")
        if state == "complete":
            return True
        time.sleep(0.3)
    slog.warning("等待文档就绪超时（%ss），继续尝试", timeout)
    return False


def _raise_login(message: str, *, category: str = "login_failed") -> None:
    cat = (category or "").strip()
    if cat == "expired":
        raise LoginError(message, status="password_change_required", code="password_change_required")
    raise LoginError(message, status="hard_fail", code="login_failed")


def credentials_from_params(params: Mapping[str, Any] | None) -> tuple[str, str, str, str]:
    """壳流程参数 ``登录信息`` → (平台地址, 用户编号, 用户密码, 帆软工号)。"""
    mapping = params if isinstance(params, Mapping) else {}
    base, user, password = login_info(mapping, default_base_url=HOME_PAGE)
    row = first_mapping(mapping.get("登录信息"))
    fine = str(
        row.get("帆软工号")
        or row.get("fine_username")
        or mapping.get("帆软工号")
        or mapping.get("fine_username")
        or ""
    ).strip()
    return base, user, password, fine


def login_from_params(
    params: Mapping[str, Any] | None,
    *,
    max_attempts: int = 5,
) -> dict[str, Any]:
    """用壳传入的「登录信息」登录 CRM。"""
    _base, username, password, fine_username = credentials_from_params(params)
    return login(
        username,
        password,
        fine_username=fine_username,
        max_attempts=max_attempts,
    )


def login(
    username: str,
    password: str,
    *,
    fine_username: str = "",
    home_page: str = "",
    max_attempts: int = 5,
) -> dict[str, Any]:
    """在已打开的 CRM 页完成登录。账密由调用方从壳「登录信息」传入。

    Returns:
        ``{"identity": {...}, "profile": {...}, "steps": [...]}``
    """
    user_name = str(username or "").strip()
    if not user_name:
        raise LoginError("登录信息缺少用户编号")
    if password is None or str(password) == "":
        raise LoginError("登录信息缺少用户密码")

    steps: list[str] = []
    client = _web()
    if (home_page or "").strip():
        slog.info("CRM 平台地址：%s", home_page.strip())
    _wait_document_ready()
    steps.append("页面已就绪")

    before = read_login_feedback()
    before_data = before.get("data") or {}
    before_category = str(before_data.get("category") or "")
    if is_fatal(before_category):
        _raise_login(str(before.get("message") or "页面已提示无法登录"), category=before_category)

    ocr_ready = check_available()
    steps.append("验证码服务：%s" % ocr_ready["message"])
    if not ocr_ready["success"]:
        raise LoginError(str(ocr_ready["message"]))

    steps.append("等待登录框出现")
    client.wait_for_element_present(USER_INPUT, timeout=20)
    steps.append("填写账号 %s" % user_name)
    client.input(USER_INPUT, user_name)
    time.sleep(0.5)
    steps.append("填写密码")
    client.input(PWD_INPUT, password)
    time.sleep(0.5)

    profile: dict[str, str] = {}
    logged_in = False
    for code_index in range(max(1, int(max_attempts))):
        attempt = str(code_index + 1)
        code_text, note = read_captcha_text()
        if not code_text:
            steps.append("第 %s 次：验证码没拿到 —— %s" % (attempt, note))
            refreshed = refresh_captcha()
            steps.append("第 %s 次：换一张验证码 —— %s" % (attempt, refreshed["message"]))
            time.sleep(1)
            continue

        steps.append("第 %s 次：%s" % (attempt, note))
        client.input(CODE_INPUT, code_text)
        time.sleep(0.5)
        clicked = client.execute_script(JS_CLICK_SUBMIT)
        steps.append("第 %s 次：点击登录按钮（%s）" % (attempt, clicked))
        time.sleep(2)

        state = read_login_state()
        waited = 0
        while int(state.get("body_len") or 0) < 50 and waited < 6:
            time.sleep(1)
            waited += 1
            state = read_login_state()

        url = str(state.get("url") or "")
        if int(state.get("body_len") or 0) < 50:
            steps.append("第 %s 次：页面没有内容（%s），按未通过处理" % (attempt, url))
            refreshed = refresh_captcha()
            steps.append("第 %s 次：换一张验证码 —— %s" % (attempt, refreshed["message"]))
            time.sleep(1)
            continue

        if not state.get("on_login_page"):
            profile = wait_user_profile(timeout=8)
            if profile:
                steps.append(
                    "第 %s 次：登录成功（已离开登录页 -> %s），读到身份 NAME=%s ORG_ID=%s CODE=%s"
                    % (attempt, url, profile.get("NAME"), profile.get("ORG_ID"), profile.get("CODE"))
                )
            else:
                steps.append(
                    "第 %s 次：登录成功（已离开登录页 -> %s），但没读到 userInfo" % (attempt, url)
                )
            logged_in = True
            break

        steps.append(
            "第 %s 次：仍在登录页（%s，登录框=%s/%s）"
            % (attempt, url, state.get("has_account"), state.get("has_password"))
        )
        feedback = read_login_feedback()
        data = feedback.get("data") or {}
        category = str(data.get("category") or "")
        matched = str(data.get("matched") or "")
        steps.append(
            "第 %s 次：登录未通过 —— 分类=%s，页面提示=%s（命中词：%s）"
            % (attempt, category, feedback.get("message"), matched)
        )
        if is_fatal(category):
            _raise_login("%s（命中词：%s）" % (feedback.get("message"), matched), category=category)

        refreshed = refresh_captcha()
        steps.append("第 %s 次：换一张验证码 —— %s" % (attempt, refreshed["message"]))
        time.sleep(1)

    if not logged_in:
        final = read_login_feedback()
        keys = storage_keys()
        steps.append("登录后 storage 键（%s 个）：%s" % (len(keys), keys[:25]))
        detail = str(final.get("message") or "连续验证码重试未通过")
        for line in steps:
            slog.info("CRM 登录：%s", line)
        raise LoginError("登录失败：%s" % detail)

    identity = build_identity(profile=profile, fine_username=fine_username)
    for line in steps:
        slog.info("CRM 登录：%s", line)
    slog.info("CRM 登录成功 login_kind=crm")
    return {"identity": identity, "profile": profile, "steps": steps}


JS_CLICK_LOGOUT = r"""
return (function () {
  function clickExact(doc, text) {
    var nodes = doc.querySelectorAll('a, button, span, li, div, p, i, em');
    for (var i = 0; i < nodes.length; i++) {
      var label = (nodes[i].innerText || nodes[i].textContent || '').replace(/\s+/g, '').trim();
      if (label !== text) continue;
      var rect = nodes[i].getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) continue;
      nodes[i].click();
      return true;
    }
    return false;
  }
  var doc = document;
  try { if (window.top && window.top.document) doc = window.top.document; } catch (e) {}
  if (clickExact(doc, '注销')) return {clicked: true, text: '注销'};
  return {clicked: false, reason: 'no_logout_control'};
})();
"""

JS_CONFIRM_LOGOUT = r"""
return (function () {
  function shown(el) {
    var rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  }
  var doc = document;
  try { if (window.top && window.top.document) doc = window.top.document; } catch (e) {}
  var body = (doc.body ? (doc.body.innerText || '') : '');
  if (body.indexOf('确认要退出系统吗') < 0) return {clicked: false, reason: 'no_confirm_dialog'};
  var hint = null;
  var all = doc.querySelectorAll('a, button, span, div, p, label');
  for (var i = 0; i < all.length; i++) {
    var text = (all[i].innerText || all[i].textContent || '');
    if (text.indexOf('确认要退出系统吗') >= 0) { hint = all[i]; break; }
  }
  var root = hint;
  for (var up = 0; up < 4 && root && root.parentElement; up++) root = root.parentElement;
  var scope = root || doc;
  var nodes = scope.querySelectorAll('a, button, span, div, p');
  for (var j = 0; j < nodes.length; j++) {
    var label = (nodes[j].innerText || nodes[j].textContent || '').replace(/\s+/g, '').trim();
    if (label !== '确定') continue;
    if (!shown(nodes[j])) continue;
    nodes[j].click();
    return {clicked: true};
  }
  return {clicked: false, reason: 'no_confirm_button'};
})();
"""


def logout() -> bool:
    """退出 CRM：回首页，点「注销」，再确认「确认要退出系统吗」。"""
    client = _web()
    try:
        client.open(HOME_PAGE)
        time.sleep(1)
    except Exception as exc:  # noqa: BLE001
        slog.warning("注销前回 CRM 首页失败，继续尝试点注销：%s", exc)
    state = read_login_state()
    if state.get("on_login_page"):
        slog.info("当前未登录 CRM，跳过注销")
        return False
    try:
        result = client.execute_script(JS_CLICK_LOGOUT) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("CRM 注销点击失败：%s", exc)
        return False
    if not result.get("clicked"):
        slog.warning("CRM 未找到注销入口：%s", result.get("reason"))
        return False
    slog.info("CRM 已点击注销")
    time.sleep(1)
    try:
        confirm = client.execute_script(JS_CONFIRM_LOGOUT) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("CRM 注销确认点击失败：%s", exc)
        return False
    if confirm.get("clicked"):
        slog.info("CRM 已确认退出系统")
        time.sleep(1)
        return True
    if confirm.get("reason") == "no_confirm_dialog":
        slog.info("CRM 注销后无确认框，按已退出处理")
        return True
    slog.warning("CRM 注销后未点到确认：%s", confirm.get("reason"))
    return False


# ================= CRM sessionStorage.USER_INFO =================

_REQUIRED_KEYS = (
    "username",
    "orgLevel",
    "serviceCode",
    "crmStaffCode",
    "orgId",
)

_JS_READ_USER_INFO = r"""
return (function(){
  try{
    var raw = sessionStorage.getItem('%s');
    if(raw === null || raw === undefined) return '';
    return String(raw);
  }catch(e){
    return 'SESSION_ERROR:' + String(e && e.message || e);
  }
})();
""" % USER_INFO_KEY


def resolve_web_client(web_client=None):
    if web_client is not None:
        return web_client
    from packages.webdriver import webClient

    return webClient


def _parse_user_info(raw: Any) -> dict[str, Any]:
    if isinstance(raw, dict):
        return raw
    text = str(raw or "").strip()
    if not text or text.startswith("SESSION_ERROR:"):
        return {}
    try:
        data = json.loads(text)
    except Exception:
        return {}
    if isinstance(data, str):
        try:
            data = json.loads(data)
        except Exception:
            return {}
    if isinstance(data, dict):
        return data
    return {}


def read_user_info(web_client=None) -> dict[str, Any]:
    """读取 sessionStorage.USER_INFO，返回 dict。"""
    wc = resolve_web_client(web_client)
    try:
        raw = wc.execute_script(_JS_READ_USER_INFO)
    except Exception as exc:  # noqa: BLE001
        slog.warning("读取 CRM sessionStorage.USER_INFO 失败: %s", exc)
        return {}
    return _parse_user_info(raw)


def user_info_missing_fields(info: dict[str, Any] | None) -> list[str]:
    data = info if isinstance(info, dict) else {}
    missing: list[str] = []
    for key in _REQUIRED_KEYS:
        value = data.get(key)
        if value is None or str(value).strip() == "":
            missing.append(key)
    staff_code = data.get("staffCode") or data.get("code")
    if staff_code is None or str(staff_code).strip() == "":
        missing.append("staffCode")
    return missing


def user_info_complete(info: dict[str, Any] | None) -> bool:
    return not user_info_missing_fields(info)
