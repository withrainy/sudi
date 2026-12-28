# -*- coding: utf-8 -*-
"""GJ-12 页面取数：门户搜索「出口全程时限」→ 填条件 → 查询 → 导出汇总表。

报表页开在门户的页签 iframe 里，全部同源，因此统一在顶层文档用 JS 定位，不切换 iframe。
控件、提交字段和导出方式依据 2026-12-28 的录制。
"""
from __future__ import annotations

import base64
import datetime as dt
import json
import os
import shutil
import time
from typing import Any, Callable

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.scenarios.gj_12._const import DEMAND, QUERY, QUERY_CODES

PORTAL = SERVER_BASE + "/portal/a"
REPORT_NAME = "出口全程时限"
REPORT_URL_PART = "exportwholelimitnew/list"
TOTAL_ROW = "(//th[text()='汇总'])[1]"
MAX_RETRIES = 3
CHUNK_BYTES = 3 * 1024 * 1024
QUERY_TIMEOUT = 300
EXPORT_TIMEOUT = 900

_JS_HELPERS = r"""
function xp(doc, path){
  return doc.evaluate(path, doc, null, 9, null).singleNodeValue;
}
function tabs(){
  return Array.prototype.slice.call(document.querySelectorAll('iframe[id*="jerichotabiframe_"]'));
}
function lastDoc(){
  var all = tabs();
  try { return all.length ? all[all.length-1].contentDocument : null; } catch(e){ return null; }
}
function resultDoc(){
  var d = lastDoc(), f = d && d.querySelector('#tabFrame');
  try { return f ? f.contentDocument : null; } catch(e){ return null; }
}
function fire(el, names){
  names.forEach(function(n){ el.dispatchEvent(new Event(n, {bubbles:true})); });
}
function texts(sel){
  return Array.prototype.map.call(sel.options, function(o){ return o.text.trim(); });
}
"""


def _web() -> Any:
    from packages.webdriver import webClient
    return webClient


def _run(body: str, *args: Any) -> Any:
    """执行 JS；body 里用 A[0]… 取参数，返回值经 JSON 传回。"""
    script = (
        "return (function(A){try{" + _JS_HELPERS
        + "var r=(function(){" + body + "})();"
        + "return JSON.stringify({ok:true,value:r===undefined?null:r});"
        + "}catch(e){return JSON.stringify({ok:false,error:String(e&&e.message||e)});}"
        + "})(" + json.dumps(list(args), ensure_ascii=False) + ");"
    )
    raw = _web().execute_script(script)
    result = json.loads(raw) if isinstance(raw, str) else (raw or {})
    if not result.get("ok"):
        raise RuntimeError("页面脚本失败：%s" % result.get("error", raw))
    return result["value"]


def _wait(what: str, probe: Callable[[], Any], timeout: float, interval: float = 1) -> Any:
    deadline = time.time() + timeout
    while True:
        value = probe()
        if value:
            return value
        if time.time() >= deadline:
            raise TimeoutError("等待%s超时（%ds）" % (what, timeout))
        time.sleep(interval)


def _open_report() -> None:
    _web().open(PORTAL)
    _wait("门户搜索框", lambda: _run("return !!document.querySelector('#searchkeyword');"), 60)
    _run("""
      var close = xp(document, '//*[@class="bulletin_slide_close"][2]'); if (close) close.click();
      var drop = xp(document, "(//a[@data-toggle='dropdown'])[1]"); if (drop) drop.click();
      var box = document.querySelector('#searchkeyword');
      box.focus(); box.value = A[0]; fire(box, ['input','keydown','keyup','change']);
    """, REPORT_NAME)
    entry = "(//strong[normalize-space(.)='%s'])[2]/.." % REPORT_NAME
    _wait("报表菜单", lambda: _run("return !!xp(document, A[0]);", entry), 30)
    _run("xp(document, A[0]).click();", entry)
    _wait("报表页", lambda: _run("""
      var d = lastDoc();
      return !!(d && d.readyState === 'complete' && d.location.href.indexOf(A[0]) >= 0
                && d.querySelector('#btnSubmit') && d.querySelector('#destCountryName'));
    """, REPORT_URL_PART), 60)


def _press_multi(select_id: str, button: str) -> None:
    _run("""
      var box = lastDoc().getElementById(A[0]).parentNode; box.click();
      var b = Array.prototype.filter.call(box.querySelectorAll('button'),
        function(x){ return x.textContent.trim() === A[1]; })[0];
      if (!b) throw new Error(A[0] + ' 没有按钮 ' + A[1]);
      b.click();
    """, select_id, button)


def _select(select_id: str, wanted: tuple[str, ...]) -> None:
    """按显示文本精确选中；选项异步加载，先等齐再选，选完回读。"""
    def missing() -> list[str]:
        have = _run("return texts(lastDoc().getElementById(A[0]));", select_id)
        return [w for w in wanted if w not in have]

    try:
        _wait("%s 选项" % select_id, lambda: not missing(), 30)
    except TimeoutError:
        raise ValueError("页面 %s 缺少选项：%s" % (select_id, missing()))
    chosen = _run("""
      var s = lastDoc().getElementById(A[0]);
      Array.prototype.forEach.call(s.options, function(o){
        o.selected = A[1].indexOf(o.text.trim()) >= 0; });
      fire(s, ['change']);
      return Array.prototype.filter.call(s.options, function(o){ return o.selected; })
        .map(function(o){ return o.text.trim(); });
    """, select_id, list(wanted))
    if sorted(chosen) != sorted(wanted):
        raise ValueError("页面 %s 选择结果不符：%s" % (select_id, chosen))


def _wait_idle() -> None:
    """等报表页的异步请求结束：国家列表晚到会冲掉已选的国家。"""
    time.sleep(0.5)
    _wait("报表页加载", lambda: _run("""
      var w = lastDoc().defaultView; return !!(w.jQuery && w.jQuery.active === 0);
    """), 60)


def _choose(select_id: str, wanted: Any) -> None:
    if wanted == "全选":
        _press_multi(select_id, "全选")
        return
    _press_multi(select_id, "全不选")
    _select(select_id, wanted)


def _fill_query(start: dt.date, end: dt.date) -> None:
    # 报表页每次都新开，不点「重置」——它会整页重新加载
    _wait_idle()
    _choose("workSectName", QUERY["业务种类"])
    _choose("destContinentName", QUERY["寄达大洲"])
    _wait_idle()  # 大洲变化会重新加载国家列表
    _choose("destCountryName", QUERY["寄达国家/地区"])
    _select("transTypeName", (QUERY["运输方式"],))
    _select("timeLimitName", QUERY["N日准时率"])
    _select("TJ", (QUERY["统计信息基点"],))
    _select("jiankongtype", (QUERY["监控方式"],))
    fields = {
        "beginDate": start.strftime("%Y%m%d"),
        "endDate": end.strftime("%Y%m%d"),
        "acRate1": QUERY["达成率"][0],
        "acRate2": QUERY["达成率"][1],
    }
    actual = _run("""
      var d = lastDoc(), out = {};
      Object.keys(A[0]).forEach(function(k){
        var e = d.getElementById(k); e.value = A[0][k]; fire(e, ['input','change']); });
      Object.keys(A[0]).forEach(function(k){ out[k] = d.getElementById(k).value; });
      return out;
    """, fields)
    if actual != fields:
        raise ValueError("查询条件回读不符：%s，预期 %s" % (actual, fields))
    _wait_idle()
    # 真正参与查询的是由下拉框联动写入的隐藏字段
    hidden = _run("""
      var d = lastDoc(), out = {};
      A[0].forEach(function(k){
        out[k] = d.getElementById(k).value.split(',').filter(Boolean).sort().join(','); });
      return out;
    """, list(QUERY_CODES))
    if hidden != QUERY_CODES:
        raise ValueError("查询提交值不符：%s，预期 %s" % (hidden, QUERY_CODES))


def _query() -> None:
    """点查询，等汇总行和导出按钮出现。"""
    _run("lastDoc().getElementById('btnSubmit').click();")
    _wait("查询结果", lambda: _run("""
      var d = resultDoc();
      return !!(d && d.readyState === 'complete' && xp(d, A[0]) && d.querySelector('#btnExport'));
    """, TOTAL_ROW), QUERY_TIMEOUT)


def _export_by_form(path: str) -> bool:
    """页面有 exportForm 时直接同源提交，分块取回；没有则返回 False。"""
    started = _run("""
      var d = resultDoc(), f = d.querySelector('form#exportForm');
      if (!f || !f.getAttribute('action')) return false;
      var body = new URLSearchParams(new FormData(f)).toString();
      var slot = window.__rpaExport = {done:false, error:'', bytes:null};
      fetch(new URL(f.getAttribute('action'), d.location.href).href, {
        method:'POST', credentials:'same-origin', body:body,
        headers:{'Content-Type':'application/x-www-form-urlencoded'}
      }).then(function(r){ if(!r.ok) throw new Error('HTTP '+r.status); return r.arrayBuffer(); })
        .then(function(b){ slot.bytes = new Uint8Array(b); slot.done = true; })
        .catch(function(e){ slot.error = String(e&&e.message||e); slot.done = true; });
      return true;
    """)
    if not started:
        return False
    state = _wait("导出", lambda: _run("""
      var s = window.__rpaExport;
      return s.done ? {error:s.error, size:s.bytes ? s.bytes.length : 0} : null;
    """), EXPORT_TIMEOUT, 2)
    if state["error"]:
        raise RuntimeError("导出失败：%s" % state["error"])
    with open(path, "wb") as out:
        for offset in range(0, state["size"], CHUNK_BYTES):
            out.write(base64.b64decode(_run("""
              var b = window.__rpaExport.bytes.subarray(A[0], A[0] + A[1]), s = '';
              for (var i = 0; i < b.length; i += 32768)
                s += String.fromCharCode.apply(null, b.subarray(i, i + 32768));
              return btoa(s);
            """, offset, CHUNK_BYTES)))
    _run("window.__rpaExport = null;")
    return True


def _export_by_button(path: str) -> None:
    """点「导出」走浏览器下载；只认点击之后新出现的文件，不清空下载目录。"""
    folder = os.path.join(os.path.expanduser("~"), "Downloads")
    before = set(os.listdir(folder))
    _run("resultDoc().getElementById('btnExport').click();")
    sizes: dict[str, int] = {}

    def finished() -> str:
        for name in set(os.listdir(folder)) - before:
            full = os.path.join(folder, name)
            if name.lower().endswith((".crdownload", ".tmp")) or not os.path.isfile(full):
                continue
            size = os.path.getsize(full)
            if size and sizes.get(name) == size:
                return full
            sizes[name] = size
        return ""

    shutil.move(_wait("浏览器下载", finished, EXPORT_TIMEOUT, 3), path)


def _check_file(path: str) -> None:
    if not is_valid_download_file(path):
        raise ValueError("导出内容不是可读取的 xls 表格")


def _export(path: str) -> None:
    # 临时名保留扩展名，校验函数按扩展名识别格式
    temp = os.path.join(os.path.dirname(path), "_tmp_" + os.path.basename(path))
    try:
        try:
            if _export_by_form(temp):
                _check_file(temp)
                os.replace(temp, path)
                return
            slog.info("页面没有 exportForm，改点导出按钮")
        except Exception as exc:
            slog.warning("表单导出不可用，改点导出按钮：%s", exc)
        _export_by_button(temp)
        _check_file(temp)
        os.replace(temp, path)
    finally:
        if os.path.isfile(temp):
            os.remove(temp)


def download_summary(path: str, start: dt.date, end: dt.date) -> None:
    """下载一周汇总表，失败重试共 3 次。"""
    last_error: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            slog.info("%s 下载 %s～%s 第 %d/%d 次", DEMAND, start, end, attempt, MAX_RETRIES)
            _open_report()
            _fill_query(start, end)
            _query()
            _export(path)
            return
        except Exception as exc:
            last_error = exc
            slog.warning("%s 下载失败 第 %d/%d 次：%s", DEMAND, attempt, MAX_RETRIES, exc)
            if attempt < MAX_RETRIES:
                time.sleep(3)
    raise RuntimeError("%s 下载失败（已试 %d 次）：%s" % (DEMAND, MAX_RETRIES, last_error)) from last_error
