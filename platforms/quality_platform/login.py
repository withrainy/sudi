# -*- coding: utf-8 -*-
"""服质平台登录：打开页、账密、滑块、进入系统。

凭据由调用方传入（流程参数「登录信息」）；webClient 延迟导入设计器运行时。
"""
from __future__ import annotations

import os
import time
import traceback
from typing import Any, Callable

from sudi_rpa import logger as slog

# 服质登录页 / 进入系统名称：固定，不走流程参数
HOME_PAGE = (
    "http://10.5.166.250:8012/frameWork/#/login"
    "?redirect=%2Fdepartment%2Fbase%2FdepartmentReport%2F201010"
)
# 进入系统时按序尝试（账号可见入口可能不同）
SYS_TYPE_CANDIDATES = ("智能判责", "服务调度")
# 多场景同一次调度共用登录时的会话键（同登录体系只登一次）
LOGIN_KIND = "quality_platform"

_CLICK_ACCOUNT_TAB = """
var el = document.evaluate('//li[text()="账号登录 "]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
if (!el) return 'NO';
el.click();
return 'OK';
"""

_FILL_LOGIN = """
function setVal(sel, val){
  var r = document.evaluate(sel, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null);
  var el = r.singleNodeValue;
  if(!el) return 'MISSING';
  el.value = val;
  el.dispatchEvent(new Event('input', {bubbles:true}));
  el.dispatchEvent(new Event('change', {bubbles:true}));
  return 'OK';
}
return JSON.stringify({
  u: setVal('//input[@name="loginName"]', arguments[0]),
  p: setVal('//input[@name="password"]', arguments[1])
});
"""

_SLIDER = '//div[@class="slide-verify-slider-mask-item"]'
_SLIDE_IN_BG = '//canvas[@class="slide-verify-block"]'

_WAIT_SYS = """
var t = arguments[0];
var nodes = document.evaluate(
  '//span[contains(text(),"' + t + '")]', document, null,
  XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null);
return nodes.snapshotLength > 0 ? 'YES' : 'NO';
"""

_CLICK_SYS = """
var t = arguments[0];
var el = document.evaluate(
  '//span[contains(text(),"' + t + '")]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
if(!el) return 'NO';
el.click();
return 'OK';
"""

_CLICK_ENTER = """
var el = document.evaluate(
  '//div[text()="进入系统"]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
if(!el) return 'NO';
el.click();
return 'OK';
"""

_MENUBAR = """
return document.evaluate(
  '//ul[@role="menubar"]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue ? 'YES' : 'NO';
"""

# YES = 滑块控件仍在页面上
_SLIDER_PRESENT = """
return document.evaluate(
  '//div[@class="slide-verify-slider-mask-item"]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue ? 'YES' : 'NO';
"""

# 常见 slide-verify 刷新按钮
_REFRESH_SLIDER = """
var sels = [
  '//*[contains(@class,"slide-verify-refresh")]',
  '//*[contains(@class,"refresh-icon")]',
  '//i[contains(@class,"refresh")]',
  '//div[contains(@class,"slide-verify")]//*[contains(@class,"refresh")]'
];
for (var i = 0; i < sels.length; i++) {
  var el = document.evaluate(sels[i], document, null,
    XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
  if (el) { el.click(); return 'OK'; }
}
return 'NO';
"""


def resolve_web_client(web_client=None):
    if web_client is not None:
        return web_client
    from packages.webdriver import webClient  # noqa: WPS433 — 设计器运行时

    return webClient


def _download_dir(work_dir: str) -> str:
    d = (work_dir or "").strip()
    if d:
        os.makedirs(d, exist_ok=True)
        return d
    d = os.path.join(os.path.expanduser("~"), "Downloads")
    os.makedirs(d, exist_ok=True)
    return d


def already_in_system(web_client=None) -> bool:
    wc = resolve_web_client(web_client)
    try:
        return wc.execute_script(_MENUBAR) == "YES"
    except Exception:
        return False


def open_login_page(*, web_client=None) -> None:
    wc = resolve_web_client(web_client)
    wc.open(HOME_PAGE)


def _wait_account_tab(wc, *, timeout_s: float = 20.0) -> None:
    """登录页打开后轮询「账号登录」tab，就绪再点（每秒一次，最多 timeout_s）。"""
    deadline = time.time() + max(timeout_s, 1.0)
    while time.time() < deadline:
        try:
            if wc.execute_script(_CLICK_ACCOUNT_TAB) == "OK":
                return
        except Exception:
            pass
        time.sleep(1.0)
    raise RuntimeError("登录页未出现「账号登录」tab（已轮询 %.0fs）" % timeout_s)


def fill_credentials(login_name: str, password: str, *, web_client=None) -> None:
    user = (login_name or "").strip()
    pwd = password if password is not None else ""
    if not user:
        raise RuntimeError("服质登录名（用户编号）为空")
    wc = resolve_web_client(web_client)
    _wait_account_tab(wc)
    time.sleep(0.3)
    status = wc.execute_script(_FILL_LOGIN, user, pwd)
    if "MISSING" in str(status):
        raise RuntimeError("登录表单未找到: %s" % status)


def _wait_slider(wc, *, timeout_s: float = 15.0) -> None:
    """等到滑块控件出现。"""
    deadline = time.time() + max(timeout_s, 1.0)
    while time.time() < deadline:
        try:
            if wc.execute_script(_SLIDER_PRESENT) == "YES":
                return
        except Exception:
            pass
        time.sleep(0.4)
    raise RuntimeError("服质登录页未出现滑块验证码")


def _refresh_slider(wc) -> bool:
    """点击刷新换一张验证码；成功返回 True。"""
    try:
        return wc.execute_script(_REFRESH_SLIDER) == "OK"
    except Exception:
        return False


def captcha(work_dir: str = "", *, web_client=None) -> bool:
    """滑块一次；成功（滑块消失）返回 True。失败返回 False（不向外抛业务可恢复错误）。"""
    from packages.webdriver.data_frame import SaveCanvasAsPng  # noqa: WPS433 — 设计器运行时

    from .slide_crop import crop_transparent_piece
    from .slide_move import slide_move
    from .slide_ocr import slide_ocr

    wc = resolve_web_client(web_client)
    folder = _download_dir(work_dir)
    try:
        slog.info("滑块：等待控件出现…")
        _wait_slider(wc)
        # 与旧组件相同：index 0 背景，index 1 滑块；返回值为落盘路径
        bg_path = SaveCanvasAsPng(folder=folder, index="0")
        time.sleep(1)
        piece_path = SaveCanvasAsPng(folder=folder, index="1")
        if not bg_path or not os.path.isfile(str(bg_path)):
            raise RuntimeError("SaveCanvasAsPng 背景图无效: %r" % (bg_path,))
        if not piece_path or not os.path.isfile(str(piece_path)):
            raise RuntimeError("SaveCanvasAsPng 滑块图无效: %r" % (piece_path,))
        cropped = os.path.join(folder, "slide_piece_cropped.png")
        crop_transparent_piece(str(piece_path), cropped)
        distance = slide_ocr(cropped, str(bg_path))
        if distance is None:
            slog.warning("滑块：OCR 未识别到缺口距离")
            return False
        slog.info("滑块：识别距离=%s，开始拖动", distance)
        slide_move(_SLIDER, _SLIDE_IN_BG, distance - 20, web_client=wc)
        time.sleep(3)
        ok = wc.execute_script(_SLIDER_PRESENT) != "YES"
        slog.info("滑块：%s", "成功" if ok else "失败（控件仍在）")
        return ok
    except Exception as exc:
        slog.warning(
            "滑块一次失败: %s\n%s",
            exc,
            traceback.format_exc(),
        )
        return False


def enter_system(
    *,
    web_client=None,
    log_info: Callable[..., Any] = slog.info,
) -> bool:
    """按 SYS_TYPE_CANDIDATES 顺序逐个尝试进入系统。"""
    wc = resolve_web_client(web_client)
    for _ in range(20):
        if any(
            wc.execute_script(_WAIT_SYS, label) == "YES"
            for label in SYS_TYPE_CANDIDATES
        ):
            break
        time.sleep(1)
    else:
        return False

    for label in SYS_TYPE_CANDIDATES:
        if wc.execute_script(_WAIT_SYS, label) != "YES":
            log_info("未找到入口，跳过：%s", label)
            continue
        log_info("尝试进入系统：%s", label)
        wc.execute_script(_CLICK_SYS, label)
        time.sleep(1)
        wc.execute_script(_CLICK_ENTER)
        time.sleep(3)
        if wc.execute_script(_MENUBAR) == "YES":
            log_info("已进入系统（%s）", label)
            return True
    return False


def login(
    *,
    login_name: str,
    password: str,
    work_dir: str = "",
    web_client=None,
    skip_if_logged_in: bool = True,
    log_info: Callable[..., Any] = slog.info,
    log_error: Callable[..., Any] = slog.error,
    max_captcha_tries: int = 10,
) -> bool:
    """执行服质登录。登录页写死；进入系统时依次尝试智能判责 / 服务调度。"""
    wc = resolve_web_client(web_client)
    if skip_if_logged_in and already_in_system(wc):
        log_info("服质已登录（检测到菜单），跳过登录")
        return True
    slog.info("打开服质登录页…")
    open_login_page(web_client=wc)
    slog.info("填写账密 user=%s", login_name)
    fill_credentials(login_name, password, web_client=wc)
    for i in range(max_captcha_tries):
        slog.info("滑块验证第 %s/%s 次", i + 1, max_captcha_tries)
        if captcha(work_dir, web_client=wc):
            break
        log_error("滑块验证码第 %s 次失败", i + 1)
        if i + 1 >= max_captcha_tries:
            log_error("滑块验证码连续 %s 次失败", max_captcha_tries)
            return False
        if _refresh_slider(wc):
            log_info("已刷新滑块，准备重试")
            time.sleep(1.0)
        else:
            # 找不到刷新钮时：重填账密，促使验证码重载
            log_info("未找到滑块刷新钮，重填账密后重试")
            fill_credentials(login_name, password, web_client=wc)
            time.sleep(1.0)
    if not enter_system(web_client=wc, log_info=log_info):
        log_error(
            "未能进入系统（已尝试：%s）",
            " / ".join(SYS_TYPE_CANDIDATES),
        )
        return False
    log_info("登录成功，已进入系统")
    return True


_CLICK_AVATAR = """
var el = document.evaluate(
  '//div[contains(@class,"avatar-wrapper")]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
if(!el) return 'NO';
el.click();
return 'OK';
"""

_CLICK_QUALITY_LOGOUT = """
var el = document.evaluate(
  '//span[text()="退出登录"]', document, null,
  XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
if(!el) return 'NO';
el.click();
return 'OK';
"""


def logout(web_client=None) -> bool:
    """退出服质：点头像下拉，再点「退出登录」。未进系统则跳过。"""
    wc = resolve_web_client(web_client)
    if not already_in_system(wc):
        slog.info("当前未登录服质，跳过注销")
        return False
    if wc.execute_script(_CLICK_AVATAR) != "OK":
        slog.warning("服质未找到头像下拉，跳过注销")
        return False
    time.sleep(1)
    if wc.execute_script(_CLICK_QUALITY_LOGOUT) != "OK":
        slog.warning("服质未找到退出登录")
        return False
    slog.info("服质已点击退出登录")
    time.sleep(1)
    return True
