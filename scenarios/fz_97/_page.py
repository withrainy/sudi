# -*- coding: utf-8 -*-
"""FZ-97 服务质量平台内网导出（FineReport 报表页）。

与 FZ-84 相同的页面内三段式 ``INIT → SET_PARAMS → EXPORT``，差异：

- 12 张表的 reportlet、控件名、取值来自 FZ-97 录制 HAR / 页面 HTML；
- 查询是异步的：录制中大表（机构前十，6 万多行）``page_content`` 要约 20 秒。
  所以设置条件后不固定 sleep，而是在调用 ``parameterCommit()`` 前给页面的
  ``fetch`` / ``XMLHttpRequest`` 加计数，轮询到请求全部结束后再导出；若拿不到
  计数（环境不支持 patch）则退化为固定等待 ``wait_after_commit``（默认 35 秒）；
- 导出内容最大约 6MB xlsx：槽位里存 base64，Python 分块读取，避免一次回调过大；
- 导出后校验 xlsx 魔数、zip 结构、表内标题与日期范围（开始时间/结束时间）。

登录不在此文件（``_intranet.ensure_logged_in`` 用 platforms.quality_platform）。
"""
from __future__ import annotations

import base64
import io
import json
import os
import time
import zipfile
from typing import Any, Callable
from urllib.parse import quote

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.fz_97._const import (
    DEFAULT_BASE_URL,
    DOWNLOAD_RETRY_TIMES,
)
from sudi_rpa.scenarios.fz_97._dates import calc_window, prepare_dirs
from sudi_rpa.scenarios.fz_97._reports import (
    REPORTLET_RANK,
    REPORTS,
    ReportSpec,
    report_filename,
    report_filename_candidates,
)

# ============================================================================
# 页面 JS
# ============================================================================
JS_PICK_LOGIN_SESSION = r"""
return (function(){
  try{
    var info = JSON.parse(localStorage.getItem('loginInfo') || '{}');
    return JSON.stringify({
      token: info && info.token ? String(info.token).trim() : '',
      userId: info && info.userId ? String(info.userId).trim() : ''
    });
  } catch (e) {
    return JSON.stringify({token:'', userId:'', err:String(e && e.message || e)});
  }
})();
"""

JS_INIT = r"""
return (function(){
  try{
    var W = window;
    function findReport(doc){
      try{
        var frames = doc.querySelectorAll('iframe');
        for(var i=0;i<frames.length;i++){
          var f = frames[i];
          var src = f.src || f.getAttribute('src') || '';
          if(src.indexOf('/webroot/ReportServer') !== -1 && f.contentWindow) return f.contentWindow;
          try{ var inner = findReport(f.contentDocument); if(inner) return inner; }catch(e){}
        }
      }catch(e){}
      return null;
    }
    if(location.href.indexOf('/webroot/ReportServer') === -1){
      var f0 = document.getElementById('reportFrame');
      if(f0 && f0.contentWindow) W = f0.contentWindow;
      else {
        var inner = findReport(document);
        if(inner) W = inner;
      }
    }
    function getParamEl(w){
      try{ var g = w._g && w._g(); if(g && g.getParameterContainer) return g.getParameterContainer(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.parameterEl) return w.contentPane.parameterEl; }catch(e){}
      try{ if(w.contentPane && w.contentPane.getParameterContainer) return w.contentPane.getParameterContainer(); }catch(e){}
      return null;
    }
    function getReport(w){ try{ if(w._g) return w._g(); }catch(e){} return w.contentPane || null; }
    function getSid(w){
      try{ if(w.FR && w.FR.SessionMgr && w.FR.SessionMgr.getSessionID) return w.FR.SessionMgr.getSessionID(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.sessionID) return w.contentPane.sessionID; }catch(e){}
      return null;
    }
    var pe = getParamEl(W);
    if(!pe || !pe.getWidgetByName){
      return JSON.stringify({ok:false, err:'拿不到参数面板', url:String((W.location && W.location.href) || location.href)});
    }
    window.top.__RPA97 = {
      W: W, pe: pe, report: getReport(W), sid: getSid(W)
    };
    return JSON.stringify({
      ok:true,
      url:String((W.location && W.location.href) || location.href),
      sid:String(getSid(W) || ''),
      title:String((W.document && W.document.title) || ''),
      winType:(W === window ? 'self' : 'iframe')
    });
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_SET_PARAMS = r"""
return (function(){
  try{
    var st = window.top.__RPA97;
    if(!st) return JSON.stringify({ok:false, err:'未初始化'});
    var W = st.W, pe = st.pe;
    var cfg = __CFG__;
    var fields = cfg.fields || [];
    function isArray(v){ return Object.prototype.toString.call(v) === '[object Array]'; }
    function oneText(v){
      if(v == null) return '';
      if(isArray(v)) return v.join(',');
      if(typeof v === 'object'){
        if(v.value != null) return String(v.value);
        if(v.text != null) return String(v.text);
      }
      return String(v);
    }
    function asText(v){
      if(v == null) return '';
      if(isArray(v)){
        var arr = [];
        for(var i=0;i<v.length;i++) arr.push(oneText(v[i]));
        return arr.join(',');
      }
      return oneText(v);
    }
    function asList(v){
      if(v == null) return [];
      if(isArray(v)){
        var out = [];
        for(var i=0;i<v.length;i++){
          var t = oneText(v[i]).trim();
          if(t) out.push(t);
        }
        return out;
      }
      if(typeof v === 'object'){
        var t0 = oneText(v).trim();
        return t0 ? [t0] : [];
      }
      var s = String(v).trim();
      if(!s) return [];
      s = s.replace(/'/g, '');
      return s.split(/[;,]/).map(function(x){ return String(x).trim(); })
              .filter(function(x){ return x.length > 0; });
    }
    function findWidget(name){
      var w = null;
      try{ w = pe.getWidgetByName(name); }catch(e){}
      if(!w){ try{ w = pe.getWidgetByName(String(name).toLowerCase()); }catch(e){} }
      if(!w){ try{ w = pe.getWidgetByName(String(name).toUpperCase()); }catch(e){} }
      return w;
    }
    function verify(kind, actual, expected){
      if(kind === 'multi'){
        var lst = asList(actual);
        if(!expected.length) return lst.length === 0;
        if(lst.length !== expected.length) return false;
        for(var i=0;i<expected.length;i++){
          var found = false;
          for(var j=0;j<lst.length;j++){
            if(lst[j] === expected[i] || lst[j].indexOf(expected[i]) !== -1){ found = true; break; }
          }
          if(!found) return false;
        }
        return true;
      }
      var s = asText(actual).trim();
      if(kind === 'choice'){
        return s === expected || s.indexOf(expected) !== -1;
      }
      if(expected === '') return s === '';
      return s === expected || s.indexOf(expected) !== -1;
    }
    function trySet(name, kind, expected){
      var w = findWidget(name);
      if(!w) return {name:name, ok:false, err:'missing'};
      var cands = [];
      if(kind === 'multi'){
        if(!expected.length) cands = ['', [], null];
        else {
          cands = [expected, expected.join("','"), expected.join(','), expected.join(';')];
          if(expected.length === 1) cands.push(expected[0]);
        }
      } else if(kind === 'choice'){
        cands = [expected, [expected]];
      } else {
        cands = [expected];
      }
      var last = '';
      for(var i=0;i<cands.length;i++){
        try{ w.setValue(cands[i]); }catch(e){ last = 'ERR:' + String(e && e.message || e); }
        var actual = null;
        try{ actual = w.getValue(); }catch(e){ actual = null; }
        last = asText(actual);
        if(verify(kind, actual, expected)){
          return {name:name, ok:true, value:last, kind:kind};
        }
      }
      return {
        name:name, ok:false, err:'取值未写上', value:last,
        expected:(kind === 'multi' ? expected.join('|') : String(expected)), kind:kind
      };
    }
    // 若之前已安装计数，先清零再赋值：setValue 可能触发依赖控件请求，也要等它们结束
    var netExisted = false;
    try{
      if(window.top.__RPA97NET){
        netExisted = true;
        window.top.__RPA97NET.active = 0;
        window.top.__RPA97NET.started = 0;
        window.top.__RPA97NET.lastEnd = Date.now();
        window.top.__RPA97NET.lastUrl = '';
      }
    }catch(e){}

    var results = [];
    var bad = [];
    for(var i=0;i<fields.length;i++){
      var f = fields[i];
      var r = trySet(f.name, f.kind || 'text', f.value);
      results.push(r);
      if(!r.ok) bad.push(f.name);
    }

    // 在触发查询前给 W 的 fetch / XMLHttpRequest 加计数：查询是异步的，
    // 只有报表相关请求全部结束（且静默一小会儿）才能导出。
    // 只统计报表参数/内容请求，避免把长期后台心跳/资源请求算进来。
    function relevantUrl(u){
      var s = String(u || '');
      return s.indexOf('op=page_content') !== -1
          || s.indexOf('op=dbcommit') !== -1
          || s.indexOf('cmd=parameters_d') !== -1
          || s.indexOf('op=fr_dialog') !== -1
          || s.indexOf('op=fr_form') !== -1
          || s.indexOf('op=widget') !== -1;
    }
    try{
      var topwin = window.top;
      var net = topwin.__RPA97NET;
      if(!net){
        net = topwin.__RPA97NET = {
          installed:false, active:0, started:0, lastEnd:Date.now(), lastUrl:''
        };
      }
      if(!netExisted){
        net.active = 0; net.started = 0; net.lastEnd = Date.now(); net.lastUrl = '';
      }
      if(!W.__RPA97NET_PATCHED){
        try{
          var origFetch = W.fetch;
          if(typeof origFetch === 'function'){
            W.fetch = function(){
              var u = '';
              try{ u = String((arguments[0] && arguments[0].url) || arguments[0] || ''); }catch(e){}
              if(!relevantUrl(u)) return origFetch.apply(W, arguments);
              net.active++; net.started++;
              try{ net.lastUrl = u.slice(0,200); }catch(e){}
              var p;
              try{ p = origFetch.apply(W, arguments); }
              catch(e){ net.active = Math.max(0, net.active - 1); net.lastEnd = Date.now(); throw e; }
              try{
                p.then(
                  function(r){ net.active = Math.max(0, net.active - 1); net.lastEnd = Date.now(); return r; },
                  function(err){ net.active = Math.max(0, net.active - 1); net.lastEnd = Date.now(); throw err; }
                );
              }catch(e){}
              return p;
            };
          }
        }catch(e){}
        try{
          var X = W.XMLHttpRequest;
          if(X && X.prototype && !X.prototype.__rpa97patched){
            var origOpen = X.prototype.open;
            X.prototype.open = function(method, url){
              try{ this.__rpa97url = String(url || ''); }catch(e){}
              return origOpen.apply(this, arguments);
            };
            var origSend = X.prototype.send;
            X.prototype.send = function(){
              var xhr = this;
              if(!relevantUrl(xhr.__rpa97url)) return origSend.apply(xhr, arguments);
              net.active++; net.started++;
              try{ net.lastUrl = String(xhr.__rpa97url || '').slice(0,200); }catch(e){}
              try{
                xhr.addEventListener('loadend', function(){
                  net.active = Math.max(0, net.active - 1); net.lastEnd = Date.now();
                });
              }catch(e){}
              try{ return origSend.apply(xhr, arguments); }
              catch(e){ net.active = Math.max(0, net.active - 1); net.lastEnd = Date.now(); throw e; }
            };
            X.prototype.__rpa97patched = true;
          }
        }catch(e){}
        try{ W.__RPA97NET_PATCHED = true; }catch(e){}
      }
      net.installed = true;
      topwin.__RPA97NET = net;
    }catch(e){}

    if(bad.length){
      return JSON.stringify({
        ok:false, err:'控件取值未写上: ' + bad.join(','), fields:results
      });
    }

    var triggered = '';
    try{
      if(st.report && typeof st.report.parameterCommit === 'function'){
        st.report.parameterCommit();
        triggered = 'parameterCommit';
      }
    }catch(e){}
    if(!triggered){
      try{
        var btn = pe.getWidgetByName('SEARCH');
        if(btn && typeof btn.doClick === 'function'){ btn.doClick(); triggered = 'SEARCH.doClick'; }
        else {
          var el = W.document.getElementById('fr-btn-SEARCH');
          if(el){ el.click(); triggered = 'SEARCH.click'; }
        }
      }catch(e){}
    }
    if(!triggered){
      return JSON.stringify({ok:false, err:'没有可用的查询触发入口', fields:results});
    }
    return JSON.stringify({
      ok:true, fields:results, triggered:triggered,
      net:{installed:!!net.installed, active:net.active, started:net.started}
    });
  }catch(e){ return JSON.stringify({ok:false, err:String(e && e.message || e)}); }
})();
"""

JS_NET_STATUS = r"""
return JSON.stringify(window.top.__RPA97NET || null);
"""

JS_EXPORT = r"""
(function(){
  try{
    window.top.__RPA97DL = {state:'pending'};
    var st = window.top.__RPA97;
    if(!st){ window.top.__RPA97DL = {state:'error', msg:'未初始化（先跑 INIT）'}; return 'error'; }
    var W = st.W;
    var BASE = (W.location && W.location.origin) || location.origin;
    var sid = st.sid;
    try{ if(W.FR && W.FR.SessionMgr && W.FR.SessionMgr.getSessionID) sid = W.FR.SessionMgr.getSessionID() || sid; }catch(e){}
    var aftertoexcel = null;
    try{
      var html = W.document.documentElement.outerHTML;
      var m = html.match(/dbCommit\(\{jsConfId:"([0-9a-f\-]{30,})"/g) || [];
      if(m.length > 1){ aftertoexcel = m[1].match(/"([0-9a-f\-]{30,})"/)[1]; }
    }catch(e){}
    function toB64(bytes){
      var CH = 0x8000, s = '';
      for(var i=0;i<bytes.length;i+=CH){ s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH)); }
      return btoa(s);
    }
    (async function(){
      try{
        function post(url, body, extra){
          var h = {
            'Content-Type':'application/x-www-form-urlencoded; charset=UTF-8',
            'X-Requested-With':'XMLHttpRequest'
          };
          if(extra){ for(var k in extra) h[k] = extra[k]; }
          return W.fetch(url, {method:'POST', headers:h, body:body, credentials:'include'});
        }
        await W.fetch(BASE + '/webroot/decision/view/report?op=export&cmd=check_register',
                      {credentials:'include', headers:{'X-Requested-With':'XMLHttpRequest'}});
        await post(BASE + '/webroot/decision/export/check/font', 'format=excel', {sessionID:sid});
        if(aftertoexcel){
          await post(BASE + '/webroot/decision/view/report?op=dbcommit',
                     '__parameters__=' + encodeURIComponent(JSON.stringify({jsConfId:aftertoexcel})));
        }
        var resp = await post(BASE + '/webroot/decision/view/report',
                     'op=export&sessionID=' + encodeURIComponent(sid || '') + '&format=excel&extype=simple');
        var buf = await resp.arrayBuffer();
        var u8 = new Uint8Array(buf.slice(0, 4));
        if(!(u8[0] === 80 && u8[1] === 75 && u8[2] === 3 && u8[3] === 4)){
          window.top.__RPA97DL = {
            state:'error', msg:'非 xlsx，魔数=' + u8.join(',') + ', bytes=' + buf.byteLength
          };
          return;
        }
        window.top.__RPA97DL = {
          state:'done', b64:toB64(new Uint8Array(buf)), sid:sid, bytes:buf.byteLength
        };
      }catch(e){
        window.top.__RPA97DL = {state:'error', msg:String(e && e.message || e)};
      }
    })();
    return 'started';
  }catch(e){
    window.top.__RPA97DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

# 轮询只回状态与长度，不回 8MB 的 base64
JS_POLL_SLOT = r"""
return JSON.stringify((function(){
  var d = window.top.__RPA97DL || null;
  if(!d) return {};
  if(d.state === 'done'){
    return {state:'done', bytes:d.bytes, sid:d.sid, b64len:String((d.b64 || '').length)};
  }
  return d;
})());
"""

JS_READ_CHUNK = r"""
return (function(){
  var d = window.top.__RPA97DL || null;
  if(!d || d.state !== 'done') return '';
  return String(d.b64 || '').slice(__OFFSET__, __OFFSET__ + __LENGTH__);
})();
"""

JS_CLEAR_SLOT = r"""
return (function(){ try{ window.top.__RPA97DL = null; }catch(e){} return 'OK'; })();
"""

# 任务结束、壳调通用 logout 之前，浏览器必须回到带菜单/头像的主页面：
# quality_platform.logout 的 already_in_system 检查 //ul[@role="menubar"]，
# 而报表直链页面没有菜单；若不回主页，logout 会跳过，影响下次登录。
JS_SHELL_READY = r"""
return (function(){
  try{
    var a = document.evaluate(
      '//div[contains(@class,"avatar-wrapper")]', document, null,
      XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
    var m = document.evaluate(
      '//ul[@role="menubar"]', document, null,
      XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
    return (a && m) ? 'YES' : 'NO';
  }catch(e){ return 'NO'; }
})();
"""


# ============================================================================
# Python 小工具
# ============================================================================
def _resolve_web_client(web_client: Any = None) -> Any:
    if web_client is not None:
        return web_client
    from packages.webdriver import webClient  # noqa: WPS433 — 设计器运行时

    return webClient


def _as_obj(value: Any) -> dict[str, Any]:
    if isinstance(value, dict):
        return value
    if isinstance(value, (bytes, bytearray)):
        value = value.decode("utf-8", "replace")
    if isinstance(value, str) and value.strip():
        try:
            obj = json.loads(value)
        except (TypeError, ValueError):
            return {"ok": False, "err": "返回值非 JSON: %r" % value[:200]}
        return obj if isinstance(obj, dict) else {"value": obj}
    return {"ok": False, "err": "返回值空"}


def _as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (bytes, bytearray)):
        return value.decode("utf-8", "replace")
    if isinstance(value, dict):
        for key in ("value", "text"):
            if isinstance(value.get(key), str):
                return value[key]
    return str(value)


def report_page_url(
    base: str = DEFAULT_BASE_URL,
    reportlet: str = REPORTLET_RANK,
    user_id: str = "",
    auth_token: str = "",
) -> str:
    """FineReport 直链（录制 HAR 中打开报表的 URL）。"""
    url = (
        "%s/webroot/ReportServer?reportlet=%s&userId=%s"
        "&prov_code=&city_code=&biz_type=1&isoCustomerService=&levelNo=100"
        % (base.rstrip("/"), reportlet, user_id)
    )
    token = (auth_token or "").strip()
    if token:
        url += "&auth_token=" + quote(token, safe="")
    return url


def _matches_report(probe: dict[str, Any], spec: ReportSpec) -> bool:
    url = str(probe.get("url") or "")
    title = str(probe.get("title") or "")
    return spec.reportlet in url or spec.report_name in title


def pick_login_session(web_client: Any = None) -> dict[str, str]:
    wc = _resolve_web_client(web_client)
    obj = _as_obj(wc.execute_script(JS_PICK_LOGIN_SESSION))
    return {
        "token": str(obj.get("token") or "").strip(),
        "userId": str(obj.get("userId") or "").strip(),
    }


def ensure_report_page(
    web_client: Any,
    spec: ReportSpec,
    *,
    base: str = DEFAULT_BASE_URL,
    user_id: str = "",
    ready_timeout: float = 60.0,
    poll_interval: float = 0.5,
    force: bool = False,
    log: Callable[..., Any] = slog.info,
) -> dict[str, Any]:
    """打开/复用指定 reportlet 的报表页并等参数面板就绪。"""
    wc = _resolve_web_client(web_client)
    if not force:
        try:
            probe = _as_obj(wc.execute_script(JS_INIT))
        except Exception:  # 页面正在跳转时脚本可能短暂不可用
            probe = {}
        if probe.get("ok") and _matches_report(probe, spec):
            return probe

    session = pick_login_session(wc)
    token = session.get("token", "")
    uid = session.get("userId", "") or (user_id or "").strip()
    if not token:
        raise RuntimeError(
            "未读到 loginInfo.token。请先在同一浏览器完成服质登录，再执行内网步骤。"
        )
    if not uid:
        raise RuntimeError(
            "未读到 loginInfo.userId。请先在同一浏览器完成服质登录，再执行内网步骤。"
        )
    url = report_page_url(base, spec.reportlet, uid, token)
    log("[页面] 打开 表%s %s（%s）" % (spec.key, spec.title, spec.report_name))
    wc.open(url)
    deadline = time.time() + max(float(ready_timeout), 0.1)
    last: dict[str, Any] = {}
    while True:
        try:
            last = _as_obj(wc.execute_script(JS_INIT))
        except Exception as exc:  # 跳转 / 文档替换期间的短暂异常，继续轮询
            last = {"ok": False, "err": str(exc)}
        if last.get("ok") and _matches_report(last, spec):
            log(
                "[页面] 就绪 表%s winType=%s sessionID=%s"
                % (spec.key, last.get("winType"), last.get("sid"))
            )
            return last
        if time.time() >= deadline:
            break
        time.sleep(poll_interval)
    raise RuntimeError(
        "打开 表%s 报表页超时（%.0fs）：%s"
        % (spec.key, ready_timeout, last.get("err") or last.get("url") or "")
    )


def restore_quality_home(
    web_client: Any = None,
    *,
    timeout_s: float = 60.0,
    poll_interval: float = 0.5,
    log: Callable[..., Any] = slog.info,
) -> bool:
    """报表直链后回服质主页面，让壳的 ``logout`` 能找到头像与「退出登录」。

    只导航、不注销：同一个 execute_step 可能还串着其它服质场景（如 FZ-84），
    由壳在全部业务步骤结束后统一调 ``sudi_rpa.logout(login_kinds)``。
    """
    try:
        from sudi_rpa.scenarios.fz_97._compat import quality_home_page

        HOME_PAGE = quality_home_page()
        wc = _resolve_web_client(web_client)
    except Exception as exc:  # noqa: BLE001 — 回主页失败不把业务结果改成失败
        log("[注销准备] 无法取得服质主页面/浏览器（壳 logout 可能无法点击）：%s", exc)
        return False

    # HOME_PAGE 是 `#/login?redirect=...`：已登录时 SPA 一般会跳到 redirect；
    # 为稳妥再准备一个直接打开 redirect 页的候选（若第一个页签没出现菜单）。
    candidates = [HOME_PAGE]
    try:
        from urllib.parse import parse_qs, unquote

        if "#/login" in HOME_PAGE and "redirect=" in HOME_PAGE:
            fragment = HOME_PAGE.split("#", 1)[1]
            query = fragment.split("?", 1)[1] if "?" in fragment else ""
            redirect = unquote(parse_qs(query).get("redirect", [""])[0])
            if redirect.startswith("/") and "://" not in redirect:
                direct = HOME_PAGE.split("#", 1)[0] + "#" + redirect
                if direct != HOME_PAGE:
                    candidates.append(direct)
    except Exception:
        pass

    deadline = time.time() + max(float(timeout_s), 0.1)
    for index, url in enumerate(candidates):
        try:
            wc.open(url)
        except Exception as exc:  # noqa: BLE001
            log("[注销准备] 打开服质主页面失败：%s", exc)
            continue
        # 第一个候选失败时把剩余时间留给下一候选
        target_deadline = (
            deadline
            if index == len(candidates) - 1
            else min(deadline, time.time() + max(float(timeout_s) * 0.6, 0.1))
        )
        while True:
            try:
                if wc.execute_script(JS_SHELL_READY) == "YES":
                    log("[注销准备] 已回服质主页面（头像/菜单已就绪），壳 logout 可点击退出登录")
                    return True
            except Exception:
                pass
            if time.time() >= target_deadline:
                break
            time.sleep(poll_interval)
    log("[注销准备] 回主页面后未等到头像/菜单就绪（%.0fs）", timeout_s)
    return False


def filter_fields(spec: ReportSpec, start: str, end: str) -> list[dict[str, Any]]:
    """把一张表的查询条件变成页面控件赋值（与录制 parameters_d 一致）。"""
    fields: list[dict[str, Any]] = [
        {"name": "BEGIN_DATE", "kind": "text", "value": start[:10]},
        {"name": "END_DATE", "kind": "text", "value": end[:10]},
        {"name": "TICKET_FROM", "kind": "multi", "value": ["out_complain"]},
        {"name": "TICKET_FROM1", "kind": "text", "value": spec.ticket_from1},
        {"name": "APPEAL_TYPE", "kind": "choice", "value": spec.appeal_type},
        {"name": "DIMENSION_FIRST", "kind": "choice", "value": "1"},
        {
            "name": "DIMENSION_SECOND",
            "kind": "multi",
            "value": ([spec.dimension_second] if spec.dimension_second else []),
        },
    ]
    if spec.duty_link:
        fields.append(
            {"name": "DUTY_LINK", "kind": "multi", "value": [spec.duty_link]}
        )
    return fields


def apply_filters(
    web_client: Any,
    spec: ReportSpec,
    start: str,
    end: str,
    *,
    log: Callable[..., Any] = slog.info,
) -> dict[str, Any]:
    """设置一张表的查询条件并触发查询（不等待查询完成）。"""
    wc = _resolve_web_client(web_client)
    payload = json.dumps(
        {"fields": filter_fields(spec, start, end)}, ensure_ascii=False
    )
    script = JS_SET_PARAMS.replace("__CFG__", payload)
    result = _as_obj(wc.execute_script(script))
    if not result.get("ok"):
        fields = result.get("fields") or []
        failed = [
            f for f in fields if isinstance(f, dict) and not f.get("ok")
        ]
        raise RuntimeError(
            "设置 表%s 查询条件失败：%s；失败控件=%s"
            % (spec.key, result.get("err"), failed[:4])
        )
    log(
        "[查询] 表%s 条件已设置:%s"
        % (
            spec.key,
            ",".join(str(f.get("name")) for f in result.get("fields") or []),
        )
    )
    return result


def wait_query_done(
    web_client: Any,
    *,
    timeout_s: float = 180.0,
    quiet_s: float = 1.5,
    poll_interval: float = 0.4,
    grace_s: float = 6.0,
    fallback_sleep: float = 35.0,
    log: Callable[..., Any] = slog.info,
) -> dict[str, Any]:
    """等 parameterCommit 触发的查询请求全部结束。

    优先看页面里被 patch 的 fetch/XHR 计数；拿不到计数时退化为等待
    ``fallback_sleep`` 秒（大表查询约 20 秒 + 导出前 dbcommit）。
    """
    wc = _resolve_web_client(web_client)
    t0 = time.time()
    seen = False
    quiet_since: float | None = None
    last: dict[str, Any] = {}
    deadline = t0 + max(float(timeout_s), 0.1)

    while time.time() < deadline:
        last = _as_obj(wc.execute_script(JS_NET_STATUS))
        started = int(last.get("started") or 0)
        active = int(last.get("active") or 0)
        now = time.time()
        if started > 0:
            seen = True
            if active > 0:
                quiet_since = None
            else:
                if quiet_since is None:
                    quiet_since = now
                elif now - quiet_since >= quiet_s:
                    waited = now - t0
                    log(
                        "[等待] 查询完成（网络计数 started=%d 用时%.1fs）"
                        % (started, waited)
                    )
                    return {
                        "ok": True,
                        "method": "network",
                        "started": started,
                        "waited": waited,
                    }
        elif not seen and now - t0 >= grace_s:
            break
        time.sleep(poll_interval)

    if seen:
        raise TimeoutError(
            "等待查询完成超时（%.0fs）：%s" % (timeout_s, last)
        )
    remaining = float(fallback_sleep) - (time.time() - t0)
    if remaining > 0:
        log("[等待] 未拿到网络计数，固定等待 %.0fs…" % remaining)
        time.sleep(remaining)
    return {"ok": False, "method": "sleep", "waited": time.time() - t0}


def _poll_slot(
    web_client: Any,
    *,
    timeout_s: float = 300.0,
    poll_interval: float = 0.5,
) -> dict[str, Any]:
    wc = _resolve_web_client(web_client)
    deadline = time.time() + max(float(timeout_s), 0.1)
    last: dict[str, Any] = {}
    while True:
        last = _as_obj(wc.execute_script(JS_POLL_SLOT))
        state = str(last.get("state") or "")
        if state in ("done", "error"):
            return last
        if time.time() >= deadline:
            raise TimeoutError("导出槽位轮询超时（%.0fs），最后状态=%r" % (timeout_s, last))
        time.sleep(poll_interval)


def _decode_b64_text(value: Any) -> str:
    text = _as_text(value)
    return text.strip()


def validate_report_bytes(
    data: bytes, spec: ReportSpec, start: str, end: str
) -> None:
    """下载内容校验：xlsx 魔数/zip 结构 + 表内标题 + 日期范围。"""
    if not data.startswith(b"PK\x03\x04"):
        raise ValueError("导出内容不是 xlsx（魔数异常）")
    if len(data) < 200:
        raise ValueError("导出内容过小（%d 字节）" % len(data))
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" not in names:
                raise ValueError("xlsx 缺少 xl/workbook.xml")
            sheets = sorted(
                n
                for n in names
                if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            )
            if not sheets:
                raise ValueError("xlsx 中没有工作表")
            chunks: list[str] = []
            with zf.open(sheets[0]) as fp:
                chunks.append(fp.read(400_000).decode("utf-8", "ignore"))
            if "xl/sharedStrings.xml" in names:
                with zf.open("xl/sharedStrings.xml") as fp:
                    chunks.append(fp.read(2_000_000).decode("utf-8", "ignore"))
            blob = "\n".join(chunks)
    except zipfile.BadZipFile as exc:
        raise ValueError("导出 xlsx 不是有效 zip：%s" % exc) from exc
    if start[:10] not in blob or end[:10] not in blob:
        raise ValueError(
            "导出内容日期范围与查询不符（期望 %s ~ %s）" % (start[:10], end[:10])
        )
    if spec.sheet_title and spec.sheet_title not in blob:
        raise ValueError(
            "导出内容不是「%s」（表%s）" % (spec.sheet_title, spec.key)
        )


def export_xlsx(
    web_client: Any,
    out_path: str,
    spec: ReportSpec,
    start: str,
    end: str,
    *,
    timeout_s: float = 300.0,
    chunk_size: int = 512 * 1024,
    log: Callable[..., Any] = slog.info,
) -> str:
    """调用页面内导出接口 → 分块读回 base64 → 校验 → 原子落盘。"""
    wc = _resolve_web_client(web_client)
    started = wc.execute_script(JS_EXPORT)
    if started == "error":
        state = _as_obj(wc.execute_script(JS_POLL_SLOT))
        raise RuntimeError("导出脚本未启动：%s" % state.get("msg"))
    result = _poll_slot(wc, timeout_s=timeout_s)
    if result.get("state") != "done":
        raise RuntimeError("导出失败：%s" % result.get("msg"))
    total = int(result.get("bytes") or 0)
    b64len = int(str(result.get("b64len") or "0"))
    if total <= 0 or b64len <= 0:
        raise RuntimeError("导出结果为空")
    parts: list[str] = []
    offset = 0
    while offset < b64len:
        length = min(int(chunk_size), b64len - offset)
        js = (
            JS_READ_CHUNK.replace("__OFFSET__", str(offset)).replace(
                "__LENGTH__", str(length)
            )
        )
        chunk = _decode_b64_text(wc.execute_script(js))
        if not chunk:
            raise RuntimeError("读取导出内容分块失败 offset=%d" % offset)
        parts.append(chunk)
        offset += len(chunk)
    try:
        wc.execute_script(JS_CLEAR_SLOT)
    except Exception:
        pass
    text = "".join(parts)
    if len(text) != b64len:
        raise RuntimeError(
            "导出 base64 长度不符：%d != %d" % (len(text), b64len)
        )
    try:
        data = base64.b64decode(text, validate=True)
    except Exception as exc:
        raise ValueError("导出 base64 解码失败：%s" % exc) from exc
    if len(data) != total:
        raise RuntimeError("导出字节数不符：%d != %d" % (len(data), total))
    validate_report_bytes(data, spec, start, end)

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    staged = out_path + ".part"
    try:
        with open(staged, "wb") as handle:
            handle.write(data)
        os.replace(staged, out_path)
    except Exception:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        raise
    log(
        "[导出] 表%s %s 成功：%s（%d 字节）"
        % (spec.key, spec.title, out_path, len(data))
    )
    return out_path


def _existing_result_path(
    out_dir: str, spec: ReportSpec, start: str, end: str
) -> str:
    for name in report_filename_candidates(spec, start, end):
        path = os.path.join(out_dir, name)
        if os.path.isfile(path) and os.path.getsize(path) > 0:
            return path
    return ""


def download_report(
    web_client: Any,
    spec: ReportSpec,
    start: str,
    end: str,
    out_dir: str,
    *,
    base_url: str = DEFAULT_BASE_URL,
    user_id: str = "",
    max_retry: int = DOWNLOAD_RETRY_TIMES,
    ready_timeout: float = 60.0,
    query_timeout: float = 180.0,
    export_timeout: float = 300.0,
    wait_after_commit: float = 35.0,
    retry_pause: float = 2.0,
    query_quiet_s: float = 1.5,
    query_poll_interval: float = 0.4,
    log: Callable[..., Any] = slog.info,
    sleep: Callable[[float], None] = time.sleep,
) -> str:
    """单表下载（含重试，默认 3 次）。已有非空结果文件则直接返回。"""
    os.makedirs(out_dir, exist_ok=True)
    dest = os.path.join(out_dir, report_filename(spec, start, end))
    existing = _existing_result_path(out_dir, spec, start, end)
    if existing:
        log("[下载] 表%s 已存在，跳过：%s" % (spec.key, existing))
        return existing

    last_err: Exception | None = None
    for attempt in range(1, int(max_retry) + 1):
        try:
            log(
                "[下载] 表%s %s 第 %d/%d 次 %s ~ %s"
                % (spec.key, spec.title, attempt, max_retry, start, end)
            )
            wc = _resolve_web_client(web_client)
            ensure_report_page(
                wc,
                spec,
                base=base_url,
                user_id=user_id,
                ready_timeout=ready_timeout,
                force=(attempt > 1),
                log=log,
            )
            apply_filters(wc, spec, start, end, log=log)
            wait_query_done(
                wc,
                timeout_s=query_timeout,
                quiet_s=query_quiet_s,
                poll_interval=query_poll_interval,
                fallback_sleep=wait_after_commit,
                log=log,
            )
            export_xlsx(
                wc,
                dest,
                spec,
                start,
                end,
                timeout_s=export_timeout,
                log=log,
            )
            return dest
        except Exception as exc:  # noqa: BLE001 — 单表失败隔离，重试三次
            last_err = exc
            log(
                "[下载] 表%s 第 %d/%d 次失败：%s"
                % (spec.key, attempt, max_retry, exc)
            )
            if attempt >= int(max_retry):
                break
            sleep(retry_pause)
    raise RuntimeError(
        "表%s（%s）连续 %d 次下载失败：%s"
        % (spec.key, spec.title, max_retry, last_err)
    )


def run_pipeline(
    work_dir: str,
    *,
    base_url: str = DEFAULT_BASE_URL,
    user_id: str = "",
    date_range: tuple[str, str] | None = None,
    max_retry: int = DOWNLOAD_RETRY_TIMES,
    wait_after_commit: float = 35.0,
    retry_pause: float = 2.0,
    query_quiet_s: float = 1.5,
    query_poll_interval: float = 0.4,
    log: Callable[..., Any] = slog.info,
    web_client: Any = None,
) -> dict[str, Any]:
    """完整取数：按需求表1..表12顺序下载；已存在的表自动跳过。

    单表失败不影响其它表（每表内部重试 3 次），结果 ``errors`` 按表号汇总。
    """
    start, end = date_range if date_range else calc_window()
    start, end = str(start)[:10], str(end)[:10]
    period_dir = prepare_dirs(work_dir, start, end)
    result: dict[str, Any] = {
        "ok": False,
        "start": start,
        "end": end,
        "results": {},
        "errors": {},
        "work_dir": work_dir,
        "period_dir": period_dir,
    }
    log("[流程] FZ-97 取数区间 %s ~ %s 落盘=%s" % (start, end, period_dir))
    for spec in REPORTS:
        try:
            path = download_report(
                web_client,
                spec,
                start,
                end,
                period_dir,
                base_url=base_url,
                user_id=user_id,
                max_retry=max_retry,
                wait_after_commit=wait_after_commit,
                retry_pause=retry_pause,
                query_quiet_s=query_quiet_s,
                query_poll_interval=query_poll_interval,
                log=log,
            )
            result["results"][spec.key] = {
                "module": spec.key,
                "title": spec.title,
                "filename": os.path.basename(path),
                "path": path,
            }
        except Exception as exc:  # noqa: BLE001 — 记录后继续下一个表
            log("[流程] 表%s 下载失败：%s" % (spec.key, exc))
            result["errors"][spec.key] = str(exc)
    result["ok"] = len(result["results"]) == len(REPORTS) and not result["errors"]
    log(
        "[流程] FZ-97 取数结束：成功 %d 张，失败 %d 张：%s"
        % (len(result["results"]), len(result["errors"]), list(result["errors"]))
    )
    return result
