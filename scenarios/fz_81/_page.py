# -*- coding: utf-8 -*-
"""打开理赔及时率报表并原样导出。

控件和取值来自 ``81-FZ/81`` 录制（HAR + 页面 HTML），不是猜的：

- 报表 ``claimreport/reportlp/biz_comp_deal_timely_new.cpt``
- ``REPORT_TYPE`` = ``day``（日、周两次查询都是这个值；周报只是创建时间跨一周）
- ``START_TIME`` / ``END_TIME`` = 创建时间
- ``MAILTYPE`` = ``1','2``（国内、国际）
- ``INOUT_FLAG`` = 二级全部选项去掉 ``ordinaryPackage``（普通包裹）
- ``FROM_DATE`` / ``TOO_DATE`` = 支付成功时间，录制里是点击当天
- 导出请求与录制一致：``format=excel&extype=simple``

进报表仍用旧流程录过的目录搜索。页面已经在这张报表上时不再点菜单。
"""
from __future__ import annotations

import base64
import json
import os
import time
from datetime import date

from sudi_rpa.scenarios.fz_81._const import DOWNLOAD_RETRY_TIMES

REPORTLET = "claimreport/reportlp/biz_comp_deal_timely_new.cpt"
MENU_SEARCH_XPATH = '//*[@placeholder="搜索目录..."]'
MENU_ITEM_XPATH = "//*[text()='统计报表 > 理赔及时率报表（精细化管控）']"
MENU_KEYWORD = "理赔及时率报表"

# 录制 widget 接口：一级只有这两项
MAILTYPE_CODES = ("1", "2")
# 录制 widget 接口的二级全量；提交值是去掉普通包裹之后的这一列
INOUT_FLAG_ALL = (
    "standardPack",
    "normalExp",
    "currentPack",
    "ecommercePack",
    "packageExp",
    "out",
    "eEms",
    "inBusiness",
    "ordinaryPackage",
    "in",
    "preferential",
    "outPackage",
    "inPackage",
    "--",
)
INOUT_FLAG_EXCLUDE = "ordinaryPackage"
REPORT_TYPE_VALUE = "day"

_REQUIRED_WIDGETS = (
    "START_TIME",
    "END_TIME",
    "MAILTYPE",
    "INOUT_FLAG",
    "REPORT_TYPE",
    "FROM_DATE",
    "TOO_DATE",
)


class MissingPageControl(RuntimeError):
    """录制里的控件不在当前页上。"""


def inout_flag_codes() -> tuple[str, ...]:
    return tuple(code for code in INOUT_FLAG_ALL if code != INOUT_FLAG_EXCLUDE)


JS_INIT = r"""
return (function(){
  try{
    var W = window;
    function findReport(doc){
      var frames = doc.querySelectorAll('iframe');
      for (var i = 0; i < frames.length; i++) {
        var src = frames[i].src || frames[i].getAttribute('src') || '';
        if (src.indexOf('/webroot/ReportServer') !== -1 && frames[i].contentWindow) {
          return frames[i].contentWindow;
        }
        try {
          var inner = findReport(frames[i].contentDocument);
          if (inner) return inner;
        } catch (e) {}
      }
      return null;
    }
    if (location.href.indexOf('/webroot/ReportServer') === -1) {
      var inner = findReport(document);
      if (inner) W = inner;
    }
    function getParamEl(w){
      try{ var g = w._g && w._g(); if(g && g.getParameterContainer) return g.getParameterContainer(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.parameterEl) return w.contentPane.parameterEl; }catch(e){}
      try{ if(w.contentPane && w.contentPane.getParameterContainer) return w.contentPane.getParameterContainer(); }catch(e){}
      return null;
    }
    function getReport(w){ try{ if(w._g) return w._g(); }catch(e){} return w.contentPane||null; }
    function getSid(w){
      try{ if(w.FR&&w.FR.SessionMgr&&w.FR.SessionMgr.getSessionID) return w.FR.SessionMgr.getSessionID(); }catch(e){}
      try{ if(w.contentPane&&w.contentPane.sessionID) return w.contentPane.sessionID; }catch(e){}
      return null;
    }
    var pe = getParamEl(W);
    if(!pe || !pe.getWidgetByName) return JSON.stringify({ok:false, err:'拿不到参数面板'});
    window.top.__RPA81 = { W: W, pe: pe, report: getReport(W), sid: getSid(W) };
    return JSON.stringify({ok:true, sid: getSid(W)});
  }catch(e){ return JSON.stringify({ok:false, err:String(e&&e.message||e)}); }
})();
"""

JS_CLICK = r"""
return (function(){
  var xpath = arguments[0];
  var value = arguments[1];
  var el = document.evaluate(xpath, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
  if (!el) return 'NO';
  if (value) {
    el.focus();
    el.value = value;
    el.dispatchEvent(new Event('input', {bubbles:true}));
    el.dispatchEvent(new Event('change', {bubbles:true}));
  } else {
    el.click();
  }
  return 'OK';
})();
"""

JS_SET_PARAMS = r"""
return (function(){
  try{
    var st = window.top.__RPA81;
    if(!st) return JSON.stringify({ok:false, err:'未初始化'});
    var cfg = JSON.parse(arguments[0]);
    var pe = st.pe;
    function read(w){ try{ return w.getValue(); }catch(e){ return null; } }
    function asText(v){
      if (v == null) return '';
      if (Object.prototype.toString.call(v) === '[object Array]') return v.join(',');
      return String(v);
    }
    function covers(actual, codes){
      var s = asText(actual);
      for (var i = 0; i < codes.length; i++) {
        if (s.indexOf(codes[i]) === -1) return false;
      }
      return true;
    }
    function setPlain(name, value){
      var w = pe.getWidgetByName(name);
      if (!w) return {name:name, ok:false, err:'missing'};
      w.setValue(value);
      return {name:name, ok:true, value:asText(read(w))};
    }
    function setMulti(name, codes){
      var w = pe.getWidgetByName(name);
      if (!w) return {name:name, ok:false, err:'missing'};
      var cands = [codes, codes.join("','"), codes.join(',')];
      var used = '';
      for (var i = 0; i < cands.length; i++) {
        try { w.setValue(cands[i]); } catch (e) { continue; }
        if (covers(read(w), codes)) { used = String(cands[i]); break; }
      }
      return {name:name, ok:covers(read(w), codes), value:asText(read(w)), used:used};
    }
    var fields = [];
    fields.push(setPlain('REPORT_TYPE', cfg.report_type));
    fields.push(setPlain('START_TIME', cfg.start));
    fields.push(setPlain('END_TIME', cfg.end));
    fields.push(setPlain('START_MONTH', cfg.start.slice(0, 7)));
    fields.push(setPlain('END_MONTH', cfg.end.slice(0, 7)));
    fields.push(setPlain('START_YEAR', parseInt(cfg.start.slice(0, 4), 10)));
    fields.push(setPlain('END_YEAR', parseInt(cfg.end.slice(0, 4), 10)));
    fields.push(setPlain('FROM_DATE', cfg.pay_date));
    fields.push(setPlain('TOO_DATE', cfg.pay_date));
    fields.push(setMulti('MAILTYPE', cfg.mailtype));
    fields.push(setMulti('INOUT_FLAG', cfg.inout));
    if (st.report && typeof st.report.parameterCommit === 'function') st.report.parameterCommit();
    else {
      var btn = pe.getWidgetByName('SEARCH');
      if (btn && btn.doClick) btn.doClick();
      else {
        var el = st.W.document.getElementById('fr-btn-SEARCH');
        if (el) el.click();
        else return JSON.stringify({ok:false, err:'没有 parameterCommit 或查询按钮', fields:fields});
      }
    }
    return JSON.stringify({ok:true, fields:fields});
  }catch(e){ return JSON.stringify({ok:false, err:String(e&&e.message||e)}); }
})();
"""

JS_EXPORT = r"""
(function(){
  try{
    window.top.__RPA81DL = {state:'pending'};
    var st = window.top.__RPA81;
    if(!st){ window.top.__RPA81DL = {state:'error', msg:'未初始化'}; return 'error'; }
    var W = st.W, BASE = location.origin, sid = st.sid;
    try{ if(W.FR&&W.FR.SessionMgr&&W.FR.SessionMgr.getSessionID) sid = W.FR.SessionMgr.getSessionID() || sid; }catch(e){}
    var aftertoexcel = null;
    try{
      var html = W.document.documentElement.outerHTML;
      var m = html.match(/dbCommit\(\{jsConfId:"([0-9a-f\-]{30,})"/g) || [];
      if(m.length>1){ aftertoexcel = m[1].match(/"([0-9a-f\-]{30,})"/)[1]; }
    }catch(e){}
    function toB64(bytes){
      var CH=0x8000, s='';
      for(var i=0;i<bytes.length;i+=CH){ s += String.fromCharCode.apply(null, bytes.subarray(i,i+CH)); }
      return btoa(s);
    }
    (async function(){
      try{
        function post(url, body, extra){
          var h = {'Content-Type':'application/x-www-form-urlencoded; charset=UTF-8','X-Requested-With':'XMLHttpRequest'};
          if(extra){ for(var k in extra) h[k]=extra[k]; }
          return W.fetch(url,{method:'POST',headers:h,body:body,credentials:'include'});
        }
        await W.fetch(BASE+'/webroot/decision/view/report?op=export&cmd=check_register',
                      {credentials:'include', headers:{'X-Requested-With':'XMLHttpRequest'}});
        await post(BASE+'/webroot/decision/export/check/font','format=excel',{sessionID:sid});
        if(aftertoexcel){
          await post(BASE+'/webroot/decision/view/report?op=dbcommit',
                     '__parameters__='+encodeURIComponent(JSON.stringify({jsConfId:aftertoexcel})));
        }
        var resp = await post(BASE+'/webroot/decision/view/report',
                     'op=export&sessionID='+encodeURIComponent(sid)+'&format=excel&extype=simple');
        var buf = await resp.arrayBuffer();
        var u8 = new Uint8Array(buf.slice(0,4));
        if(!(u8[0]===80&&u8[1]===75&&u8[2]===3&&u8[3]===4)){
          window.top.__RPA81DL = {state:'error', msg:'非 xlsx，魔数='+u8.join(',')+', bytes='+buf.byteLength};
          return;
        }
        window.top.__RPA81DL = {state:'done', b64: toB64(new Uint8Array(buf)), sid: sid, bytes: buf.byteLength};
      }catch(e){ window.top.__RPA81DL = {state:'error', msg:String(e&&e.message||e)}; }
    })();
    return 'started';
  }catch(e){ window.top.__RPA81DL = {state:'error', msg:String(e&&e.message||e)}; return 'error'; }
})()
"""

JS_POLL = "return JSON.stringify(window.top.__RPA81DL || null)"


def _resolve_web_client(web_client=None):
    if web_client is not None:
        return web_client
    from packages.webdriver import webClient  # noqa: WPS433 — 设计器运行时

    return webClient


def _as_obj(value):
    if isinstance(value, dict):
        return value
    if isinstance(value, str) and value.strip():
        try:
            return json.loads(value)
        except json.JSONDecodeError:
            return {"ok": False, "err": value[:200]}
    return {"ok": False, "err": "返回值空"}


def _panel_ready(wc) -> bool:
    return bool(_as_obj(wc.execute_script(JS_INIT)).get("ok"))


def open_report(wc, *, log=None) -> None:
    if _panel_ready(wc):
        if log:
            log("已在理赔及时率报表页")
        return
    status = wc.execute_script(JS_CLICK, MENU_SEARCH_XPATH, MENU_KEYWORD)
    if status != "OK":
        raise RuntimeError("未点到目录搜索框：%s" % status)
    time.sleep(0.5)
    status = wc.execute_script(JS_CLICK, MENU_ITEM_XPATH, "")
    if status != "OK":
        raise RuntimeError("未点到菜单「统计报表 > 理赔及时率报表（精细化管控）」：%s" % status)
    deadline = time.time() + 20
    last = {}
    while time.time() < deadline:
        last = _as_obj(wc.execute_script(JS_INIT))
        if last.get("ok"):
            if log:
                log("报表参数面板已就绪")
            return
        time.sleep(0.5)
    raise RuntimeError("打开报表后未出现参数面板：%s" % last.get("err"))


def _require_fields(result: dict) -> None:
    fields = result.get("fields") or []
    missing = [
        item.get("name")
        for item in fields
        if item.get("name") in _REQUIRED_WIDGETS and not item.get("ok")
    ]
    if missing or not result.get("ok"):
        raise MissingPageControl(
            "设置查询条件失败：%s；字段=%s"
            % (result.get("err") or "取值未写上", fields)
        )


def apply_filters(wc, start: str, end: str, pay_date: str) -> None:
    if not _panel_ready(wc):
        raise RuntimeError("参数面板未初始化")
    payload = json.dumps(
        {
            "start": start[:10],
            "end": end[:10],
            "pay_date": pay_date[:10],
            "report_type": REPORT_TYPE_VALUE,
            "mailtype": list(MAILTYPE_CODES),
            "inout": list(inout_flag_codes()),
        },
        ensure_ascii=False,
    )
    result = _as_obj(wc.execute_script(JS_SET_PARAMS, payload))
    _require_fields(result)


def _poll_export(wc, *, timeout_s: float = 180.0) -> dict:
    deadline = time.time() + timeout_s
    last = {}
    while time.time() < deadline:
        last = _as_obj(wc.execute_script(JS_POLL))
        if last.get("state") in ("done", "error"):
            return last
        time.sleep(0.5)
    raise TimeoutError("原样导出超时，最后状态=%r" % last)


def export_raw(wc, out_path: str) -> str:
    started = wc.execute_script(JS_EXPORT)
    if started == "error":
        raise RuntimeError("导出脚本未启动")
    result = _poll_export(wc)
    if result.get("state") != "done":
        raise RuntimeError("导出失败：%s" % result.get("msg"))
    data = base64.b64decode(result["b64"])
    if not data.startswith(b"PK\x03\x04"):
        raise ValueError("导出内容不是 xlsx")
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with open(out_path, "wb") as handle:
        handle.write(data)
    return out_path


def download_raw(
    web_client,
    start: str,
    end: str,
    out_dir: str,
    *,
    download_dir: str = "",
    pay_date: str = "",
    max_retry: int = DOWNLOAD_RETRY_TIMES,
    log=None,
) -> str:
    """查询并原样导出到 ``out_dir``。控件缺失不重试。"""
    del download_dir  # 导出走报表接口，不依赖浏览器下载目录
    wc = _resolve_web_client(web_client)
    pay = (pay_date or date.today().isoformat())[:10]
    os.makedirs(out_dir, exist_ok=True)
    dest = os.path.join(out_dir, "原始导出_%s_%s.xlsx" % (start[:10], end[:10]))
    last_err: Exception | None = None
    for attempt in range(1, max_retry + 1):
        try:
            if log:
                log("下载第 %d/%d 次 %s~%s 支付成功=%s", attempt, max_retry, start, end, pay)
            open_report(wc, log=log)
            apply_filters(wc, start, end, pay)
            time.sleep(3)
            export_raw(wc, dest)
            if log:
                log("下载完成 %s", dest)
            return dest
        except MissingPageControl:
            raise
        except Exception as exc:
            last_err = exc
            if log:
                log("下载第 %d 次失败：%s", attempt, exc)
            if attempt >= max_retry:
                break
            time.sleep(2)
    raise RuntimeError("下载连续 %d 次失败：%s" % (max_retry, last_err))
