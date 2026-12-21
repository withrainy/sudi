# -*- coding: utf-8 -*-
"""CRM 身份与内嵌页打开。

帆软页不走菜单点击：登录后把 userInfo 拼进 ReportServer query 直接打开。
CRM 自己的 Vue 页用站点路径打开，通常没有 query。
"""
from __future__ import annotations

import time
from typing import Any, Mapping
from urllib.parse import unquote, urlencode, urljoin

from sudi_rpa import logger as slog
from sudi_rpa.platforms.crm.const import (
    BASE,
    DEFAULT_EXPORT_FLAG,
    DEFAULT_ORG_LEVEL,
    DEFAULT_SERVICE_CODE,
    REPORT_PATH,
)

JS_DUMP_STORAGE = r"""
return (function () {
  var out = {storage: {}, cookies: {}};
  function scan(store, tag) {
    try {
      for (var i = 0; i < store.length; i++) {
        var k = store.key(i);
        var v = store.getItem(k);
        if (!v || v.length > 4000) continue;
        out.storage[tag + ':' + k] = v;
      }
    } catch (e) {}
  }
  scan(window.localStorage, 'ls');
  scan(window.sessionStorage, 'ss');
  try {
    document.cookie.split(';').forEach(function (part) {
      var i = part.indexOf('=');
      if (i > 0) out.cookies[part.slice(0, i).trim()] = part.slice(i + 1).trim();
    });
  } catch (e) {}
  return out;
})();
"""

JS_READY = r"""
try {
  var p = (typeof _g === 'function' ? _g() : null) || window.contentPane || null;
  return {
    ready: !!(p && p.parameterEl && document.querySelectorAll('[widgetname]').length > 3),
    title: document.title || '',
    sessionID: p ? (p.sessionID || p.currentSessionID || null) : null,
    widgets: document.querySelectorAll('[widgetname]').length
  };
} catch (e) { return {ready: false, error: String(e)}; }
"""

_PROFILE_MAP = {
    "NAME": "staffName",
    "ORG_ID": "orgId",
    "CODE": "operatorCode",
    "SERVICE_CODE": "serviceCode",
    "ORG_LEVEL": "orgLevel",
}


def _web():
    from packages.webdriver import webClient

    return webClient


def parse_user_info(text: str) -> dict[str, str]:
    """把 ``ID=1&NAME=x&ORG_ID=2`` 解析成 dict。"""
    out: dict[str, str] = {}
    for part in str(text or "").split("&"):
        if "=" not in part:
            continue
        key, _, value = part.partition("=")
        key = key.strip()
        if key:
            out[key] = unquote(value.strip())
    return out


def pick_profile(dump: Mapping[str, Any] | None) -> dict[str, str]:
    """从 storage/cookie dump 里找出 userInfo。判据是同时有 ORG_ID= 和 NAME=。"""
    pool: dict[str, Any] = dict((dump or {}).get("storage") or {})
    for name, value in ((dump or {}).get("cookies") or {}).items():
        pool["ck:" + str(name)] = value
    for key, value in pool.items():
        text = str(value or "")
        if "ORG_ID=" in text and "NAME=" in text and len(text) < 800:
            profile = parse_user_info(text)
            slog.info(
                "已从 %s 读到身份：NAME=%s ORG_ID=%s CODE=%s",
                key,
                profile.get("NAME"),
                profile.get("ORG_ID"),
                profile.get("CODE"),
            )
            return profile
    return {}


def read_user_profile(*, quiet: bool = False) -> dict[str, str]:
    try:
        dump = _web().execute_script(JS_DUMP_STORAGE) or {}
    except Exception as exc:  # noqa: BLE001
        if not quiet:
            slog.warning("读取页面身份信息失败：%s", exc)
        return {}
    profile = pick_profile(dump if isinstance(dump, dict) else {})
    if not profile and not quiet:
        slog.warning("没在页面里找到 userInfo")
    return profile


def wait_user_profile(timeout: float = 8) -> dict[str, str]:
    deadline = time.time() + timeout
    while True:
        profile = read_user_profile(quiet=True)
        if profile:
            return profile
        if time.time() >= deadline:
            return {}
        time.sleep(0.4)


def storage_keys() -> list[str]:
    try:
        dump = _web().execute_script(JS_DUMP_STORAGE) or {}
    except Exception as exc:  # noqa: BLE001
        slog.warning("读取页面 storage 键失败：%s", exc)
        return []
    keys = list((dump.get("storage") or {}).keys())
    keys.extend(["ck:" + name for name in (dump.get("cookies") or {})])
    return sorted(keys)


def build_identity(
    profile: Mapping[str, Any] | None = None,
    fine_username: str = "",
) -> dict[str, str]:
    """拼帆软 URL 需要的身份参数。缺项不拿别人的工号兜底。"""
    identity = {
        "orgLevel": DEFAULT_ORG_LEVEL,
        "serviceCode": DEFAULT_SERVICE_CODE,
        "exportFlag": DEFAULT_EXPORT_FLAG,
    }
    found = profile or {}
    for source_key, target_key in _PROFILE_MAP.items():
        value = str(found.get(source_key) or "").strip()
        if value:
            identity[target_key] = value
    code = str(fine_username or "").strip()
    if code:
        identity["fine_username"] = code
        identity["crmStaffCode"] = code
    return identity


def page_url(path: str, *, base: str = BASE) -> str:
    """CRM 站点内页地址。``path`` 可以是 ``/retention/...`` 或完整 URL。"""
    text = str(path or "").strip()
    if text.startswith("http://") or text.startswith("https://"):
        return text
    if not text.startswith("/"):
        text = "/" + text
    return urljoin(base.rstrip("/") + "/", text.lstrip("/"))


def report_url(
    reportlet: str,
    identity: Mapping[str, Any] | None = None,
    *,
    op: str = "",
) -> str:
    """拼帆软内嵌页。身份参数 + reportlet；业务条件不进 URL。"""
    params = dict(identity or {})
    params["reportlet"] = str(reportlet or "").strip()
    op_text = str(op or "").strip()
    if op_text:
        params["op"] = op_text
    return "%s%s?%s" % (BASE, REPORT_PATH, urlencode(params))


def open_page(path: str) -> str:
    url = page_url(path)
    _web().open(url)
    return url


def open_report(
    reportlet: str,
    identity: Mapping[str, Any] | None = None,
    *,
    op: str = "",
    timeout: float = 60,
) -> dict[str, Any]:
    """打开帆软参数页并等到控件就绪。"""
    url = report_url(reportlet, identity, op=op)
    client = _web()
    client.open(url)
    deadline = time.time() + timeout
    last: dict[str, Any] = {}
    while time.time() < deadline:
        last = client.execute_script(JS_READY) or {}
        if last.get("ready"):
            slog.info(
                "帆软参数面板就绪：%s（控件 %s 个） url=%s",
                last.get("title"),
                last.get("widgets"),
                url,
            )
            return {"url": url, "sessionID": last.get("sessionID"), "ready": last}
        time.sleep(0.3)
    raise RuntimeError("帆软参数面板未就绪：%s" % (last,))
