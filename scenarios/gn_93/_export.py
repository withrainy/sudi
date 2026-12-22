# -*- coding: utf-8 -*-
"""GN-93 CRM FineReport 报表：读取 USER_INFO 拼 URL、导出表1~表14 原始 xlsx。"""
from __future__ import annotations

import base64
import json
import os
import time
from typing import Any
from urllib.parse import urlencode

from sudi_rpa import logger as slog
from sudi_rpa.platforms.crm.const import SERVER_BASE
from sudi_rpa.platforms.crm.login import (
    read_user_info,
    user_info_complete,
)
from sudi_rpa.scenarios.gn_93._const import (
    EXPORT_FLAG,
    EXPORT_RETRY_TIMES,
    EXPORT_TIMEOUT_SEC,
    IS_STATIS_TYPE_1,
    LEVEL_FIXED,
    MAIN_REPORTLET,
    PAGE_LOAD_TIMEOUT_SEC,
    POLL_INTERVAL_SEC,
    PROV_ID_1,
    REPORT_PATH,
    RETRY_PAUSE_SEC,
    SPEC_TYPE_ID_1,
    STATISTICAL_UNIT_1,
    STATISTICAL_UNIT_2,
    STOCK_INCREASE_1,
    TABLE_BY_KEY,
    TEXTEDITOR0,
    TOP1,
    TOP_1,
    TOP_2,
    TOTAL_TYPE_1,
    WITH_THEN_LOWER_1,
)
from sudi_rpa.scenarios.gn_93._disk import (
    TableQuery,
    expected_header_text,
    is_valid_table_xlsx,
    missing_tables,
    table_path,
    table_paths,
    table_query_map,
    validate_table_xlsx,
)

_JS_REPORT_STATE = r"""
return (function(expected){
  try{
    var sid = '';
    try{
      if(window.Report && Report.SessionMgr && Report.SessionMgr.get){
        sid = Report.SessionMgr.get() || '';
      }
    }catch(e){}
    try{
      if(!sid && window.FR && FR.SessionMgr && FR.SessionMgr.getSessionID){
        sid = FR.SessionMgr.getSessionID() || '';
      }
    }catch(e){}
    try{
      if(!sid && window.contentPane && contentPane.sessionID){
        sid = contentPane.sessionID || '';
      }
    }catch(e){}
    var content = false;
    try{ content = !!document.querySelector('.pageContentDIV'); }catch(e){}
    var bodyText = '';
    try{ bodyText = document.body ? String(document.body.innerText || '') : ''; }catch(e){}
    var norm = bodyText.replace(/\s+/g, '');
    var expNorm = String(expected || '').replace(/\s+/g, '');
    var headerOk = !expNorm || norm.indexOf(expNorm) !== -1;
    return JSON.stringify({
      url: String(location.href || ''),
      title: String(document.title || ''),
      sid: String(sid || ''),
      content: content,
      headerOk: headerOk
    });
  }catch(e){
    return JSON.stringify({error: String(e && e.message || e)});
  }
})(arguments[0]);
"""

_JS_EXPORT = r"""
(function(){
  try{
    window.__RPA93DL = null;
    var W = window;
    var sid = '';
    try{
      if(W.Report && W.Report.SessionMgr && W.Report.SessionMgr.get){
        sid = W.Report.SessionMgr.get() || '';
      }
    }catch(e){}
    try{
      if(!sid && W.FR && W.FR.SessionMgr && W.FR.SessionMgr.getSessionID){
        sid = W.FR.SessionMgr.getSessionID() || '';
      }
    }catch(e){}
    try{
      if(!sid && W.contentPane && W.contentPane.sessionID){
        sid = W.contentPane.sessionID || '';
      }
    }catch(e){}
    if(!sid){
      window.__RPA93DL = {state:'error', msg:'拿不到报表 sessionID'};
      return 'error';
    }
    var BASE = W.location.origin;
    function toB64(bytes){
      var CH = 0x8000;
      var s = '';
      for(var i=0;i<bytes.length;i+=CH){
        s += String.fromCharCode.apply(null, bytes.subarray(i, i+CH));
      }
      return btoa(s);
    }
    (async function(){
      try{
        var common = {'X-Requested-With':'XMLHttpRequest', 'sessionID': sid};
        await W.fetch(BASE + '/WebReport_SD/decision/view/report?op=export&cmd=check_register',
          {credentials:'include', headers: common});
        var fontHeaders = {
          'X-Requested-With':'XMLHttpRequest',
          'sessionID': sid,
          'Content-Type':'application/x-www-form-urlencoded; charset=UTF-8'
        };
        await W.fetch(BASE + '/WebReport_SD/decision/export/check/font',
          {method:'POST', credentials:'include', headers: fontHeaders, body:'format=excel'});
        var resp = await W.fetch(BASE + '/WebReport_SD/decision/view/report', {
          method:'POST',
          credentials:'include',
          headers: {'Content-Type':'application/x-www-form-urlencoded'},
          body: 'op=export&sessionID=' + encodeURIComponent(sid) +
                '&format=excel&extype=simple'
        });
        if(!resp.ok){ throw new Error('HTTP ' + resp.status); }
        var buf = await resp.arrayBuffer();
        var u8 = new Uint8Array(buf);
        if(u8.length < 4 || !(u8[0]===80 && u8[1]===75 && u8[2]===3 && u8[3]===4)){
          var preview = '';
          try{
            preview = new TextDecoder('utf-8').decode(u8.slice(0, 300));
          }catch(e){}
          window.__RPA93DL = {
            state:'error',
            msg:'导出返回非 xlsx（bytes=' + u8.length + '）：' + preview,
            sid: sid
          };
          return;
        }
        window.__RPA93DL = {
          state:'done',
          b64: toB64(u8),
          sid: sid,
          bytes: u8.length
        };
      }catch(e){
        window.__RPA93DL = {
          state:'error',
          msg: String(e && e.message || e),
          sid: sid
        };
      }
    })();
    return 'started';
  }catch(e){
    window.__RPA93DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

_JS_POLL_EXPORT = r"""
return (window.__RPA93DL && typeof window.__RPA93DL === 'object')
  ? JSON.stringify(window.__RPA93DL)
  : (window.__RPA93DL || null);
"""

_JS_CLICK_QUERY = r"""
return (function(){
  try{
    function visible(el){
      if(!el) return false;
      var r = el.getBoundingClientRect();
      return r.width > 0 && r.height > 0;
    }
    var btn = document.querySelector('[widgetname="FORMSUBMIT"] button') ||
              document.querySelector('[widgetname=FORMSUBMIT] button');
    if(!btn){
      var buttons = document.querySelectorAll('button');
      for(var i=0;i<buttons.length;i++){
        var txt = String(
          buttons[i].innerText || buttons[i].value ||
          buttons[i].textContent || ''
        ).replace(/\s+/g, '');
        if(txt === '查询' && visible(buttons[i])){
          btn = buttons[i];
          break;
        }
      }
    }
    if(!btn){
      var all = document.querySelectorAll(
        'a,input[type=button],input[type=submit],div,span');
      for(var j=0;j<all.length;j++){
        var el = all[j];
        var t = String(
          el.innerText || el.value || el.textContent || ''
        ).replace(/\s+/g, '');
        if(t === '查询' && visible(el)){
          btn = el;
          break;
        }
      }
    }
    if(!btn) return 'NO_BUTTON';
    if(!visible(btn)) return 'HIDDEN';
    btn.click();
    return 'CLICKED';
  }catch(e){
    return 'ERR:' + String(e && e.message || e);
  }
})();
"""


def _web():
    from packages.webdriver import webClient

    return webClient


def _as_obj(value: Any) -> dict[str, Any]:
    if isinstance(value, dict):
        return value
    if isinstance(value, str) and value.strip():
        try:
            data = json.loads(value)
        except Exception:
            return {}
        return data if isinstance(data, dict) else {}
    return {}


def _user_param_values(user_info: dict[str, Any]) -> dict[str, str]:
    info = user_info if isinstance(user_info, dict) else {}
    return {
        "STAFFNAME": str(info.get("username") or "").strip(),
        "OPERATORCODE": str(
            info.get("staffCode") or info.get("code") or ""
        ).strip(),
        "ORGLEVEL": str(info.get("orgLevel") or "").strip(),
        "SERVICECODE": str(info.get("serviceCode") or "").strip(),
        "CRMSTAFFCODE": str(info.get("crmStaffCode") or "").strip(),
        "ORGID": str(info.get("orgId") or "").strip(),
    }


def build_report_params(
    user_info: dict[str, Any],
    query: TableQuery,
) -> dict[str, str]:
    """按 USER_INFO 与单表查询口径拼 FineReport 参数。"""
    if not user_info_complete(user_info):
        raise ValueError(
            "CRM USER_INFO 不完整，无法拼报表 URL：%s" % (user_info,)
        )
    upper = _user_param_values(user_info)
    params: dict[str, str] = {
        "STAFFNAME": upper["STAFFNAME"],
        "OPERATORCODE": upper["OPERATORCODE"],
        "ORGLEVEL": upper["ORGLEVEL"],
        "SERVICECODE": upper["SERVICECODE"],
        "CRMSTAFFCODE": upper["CRMSTAFFCODE"],
        "ORGID": upper["ORGID"],
        "EXPORTFLAG": EXPORT_FLAG,
        "staffName": upper["STAFFNAME"],
        "operatorCode": upper["OPERATORCODE"],
        "orgLevel": upper["ORGLEVEL"],
        "serviceCode": upper["SERVICECODE"],
        "crmStaffCode": upper["CRMSTAFFCODE"],
        "orgId": upper["ORGID"],
        "exportFlag": EXPORT_FLAG,
        "LEVEL": LEVEL_FIXED,
        "TOP1": TOP1,
        "KEY_1": "",
        "KEY_CITY_2": "",
        "IS_STATIS_TIME": " ",
        "IS_STATIS_TYPE_1": IS_STATIS_TYPE_1,
        "STOCK_INCREASE_1": STOCK_INCREASE_1,
        "IND_1ST_CATE_ID_1": query.industry1,
        "IND_2ND_CATE_ID_1": query.industry2,
        "IND_3RD_CATE_ID_1": "",
        "TOTAL_LEVEL_1": query.total_level,
        "TOTAL_TYPE_1": TOTAL_TYPE_1,
        "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
        "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
        "WITH_THEN_LOWER_1": WITH_THEN_LOWER_1,
        "PRD_1ST_CATE_ID_1": "",
        "PRD_2ND_CATE_ID_1": "",
        "PRD_3RD_CATE_ID_1": "",
        "PRD_4TH_CATE_ID_1": "",
        "PRD_5TH_CATE_ID_1": "",
        "PRD_6TH_CATE_ID_1": "",
        "PRD_7TH_CATE_ID_1": "",
        "PRD_8TH_CATE_ID_1": "",
        "SPEC_TYPE_ID_1": SPEC_TYPE_ID_1,
        "PROV_ID_1": PROV_ID_1,
        "PROV_ID": "",
        "CITY_ID": "",
        "CITY_ID_1": "",
        "COUNTY_ID": "",
        "COUNTY_ID_1": "",
        "DOT_ORG_ID": "",
        "ORG_CODE_1": "",
        "ARR_RGE_ID_1": "",
        "TEXTEDITOR0": TEXTEDITOR0,
        "TOP_1": TOP_1,
        "TOP_2": TOP_2,
        "STATIS_DATE_START_1": query.stats_start,
        "STATIS_DATE_END_1": query.stats_end,
        "CONT_DATE_START_1": query.compare_start,
        "CONT_DATE_END_1": query.compare_end,
    }
    return params


def main_query_params(
    user_info: dict[str, Any],
    data_date: str,
    table_key: str = "table1",
) -> dict[str, str]:
    query = table_query_map(data_date).get(table_key)
    if query is None:
        raise ValueError("GN-93 未知原始表：%r" % (table_key,))
    return build_report_params(user_info, query)


def _url_params(params: dict[str, Any]) -> dict[str, str]:
    out: dict[str, str] = {}
    for key, value in params.items():
        if value is None:
            continue
        if isinstance(value, bool):
            out[str(key)] = "true" if value else "false"
        else:
            out[str(key)] = str(value)
    return out


def build_url(params: dict[str, Any]) -> str:
    query = urlencode(_url_params(params))
    return (
        "%s%s?reportlet=%s&%s"
        % (SERVER_BASE, REPORT_PATH, MAIN_REPORTLET, query)
    )


def build_report_url(
    user_info: dict[str, Any],
    data_date: str,
    table_key: str,
) -> str:
    return build_url(main_query_params(user_info, data_date, table_key))


def _open_url(url: str) -> None:
    wc = _web()
    opener = getattr(wc, "open", None) or getattr(wc, "open_url", None)
    if not opener:
        raise RuntimeError("webClient 没有 open / open_url")
    opener(url)


def _click_query() -> str:
    try:
        return str(_web().execute_script(_JS_CLICK_QUERY) or "").strip()
    except Exception as exc:  # noqa: BLE001
        slog.warning("CRM 点击查询失败：%s", exc)
        return "ERR:%s" % exc


def _click_query_when_ready(
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
) -> None:
    """打开报表后先点击「查询」，等待查询按钮出现并成功点击。"""
    deadline = time.time() + max(float(timeout), 1.0)
    last = ""
    while True:
        last = _click_query()
        if last == "CLICKED":
            slog.info("GN-93 已点击查询")
            # 给查询请求/报表刷新留出启动时间，再等待新报表就绪。
            time.sleep(0.5)
            return
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 报表查询按钮未就绪（已等待 %.0fs）：%s"
                % (timeout, last or "未找到查询按钮")
            )
        time.sleep(0.5)


def _wait_report_ready(
    expected_header: str,
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
) -> str:
    deadline = time.time() + max(float(timeout), 1.0)
    last: dict[str, Any] = {}
    while True:
        try:
            last = _as_obj(
                _web().execute_script(_JS_REPORT_STATE, expected_header)
            )
        except Exception as exc:  # noqa: BLE001
            last = {"error": str(exc)}
        sid = str(last.get("sid") or "").strip()
        if sid and last.get("content") and last.get("headerOk", False):
            return sid
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 报表未就绪（已等待 %.0fs）：url=%s title=%s "
                "sid=%s content=%s headerOk=%s err=%s"
                % (
                    timeout,
                    last.get("url", ""),
                    last.get("title", ""),
                    sid,
                    last.get("content"),
                    last.get("headerOk"),
                    last.get("error", ""),
                )
            )
        time.sleep(1.0)


def _poll_export(timeout: float = EXPORT_TIMEOUT_SEC) -> dict[str, Any]:
    deadline = time.time() + max(float(timeout), 1.0)
    while True:
        try:
            value = _web().execute_script(_JS_POLL_EXPORT)
        except Exception:
            value = None
        obj = _as_obj(value)
        state = str(obj.get("state") or "")
        if state in ("done", "error"):
            return obj
        if time.time() >= deadline:
            raise TimeoutError("CRM 报表导出超时（已等待 %.0fs）" % timeout)
        time.sleep(POLL_INTERVAL_SEC)


def export_current_report(
    dest: str, table_key: str, data_date: str
) -> None:
    _web().execute_script(_JS_EXPORT)
    result = _poll_export()
    if str(result.get("state") or "") != "done":
        raise RuntimeError(
            "CRM 表%s 导出失败：%s"
            % (TABLE_BY_KEY[table_key].index, result.get("msg") or result)
        )
    try:
        data = base64.b64decode(
            str(result.get("b64") or ""), validate=True
        )
    except Exception as exc:
        raise RuntimeError(
            "CRM 表%s 导出内容不是有效 Base64：%s"
            % (TABLE_BY_KEY[table_key].index, exc)
        ) from exc
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    with open(partial, "wb") as handle:
        handle.write(data)
    if not is_valid_table_xlsx(partial, table_key, data_date):
        reasons = validate_table_xlsx(partial, table_key, data_date)
        invalid = dest + ".invalid.xlsx"
        try:
            if os.path.isfile(invalid):
                os.remove(invalid)
            os.replace(partial, invalid)
        except OSError:
            invalid = partial
        slog.warning(
            "GN-93 表%d 导出校验失败，文件已保留：%s（原因：%s）",
            TABLE_BY_KEY[table_key].index,
            invalid,
            "；".join(reasons) or "未知原因",
        )
        raise RuntimeError(
            "CRM 表%s 导出校验失败：%s（%d 字节，失败文件已保留：%s）：%s"
            % (
                TABLE_BY_KEY[table_key].index,
                os.path.basename(dest),
                len(data),
                invalid,
                "；".join(reasons) or "未知原因",
            )
        )
    os.replace(partial, dest)


def _remove_quietly(path: str) -> None:
    if path and os.path.isfile(path):
        try:
            os.remove(path)
        except OSError:
            pass


def _download_one_table(
    spec_key: str,
    query: TableQuery,
    user_info: dict[str, Any],
    data_date: str,
    folder: str,
) -> str:
    spec = TABLE_BY_KEY[spec_key]
    dest = table_path(folder, spec_key)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            url = build_report_url(user_info, data_date, spec_key)
            slog.info(
                "GN-93 导出 表%d 第 %d/%d 次",
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            _open_url(url)
            _click_query_when_ready()
            _wait_report_ready(expected_header_text(query))
            export_current_report(dest, spec_key, data_date)
            slog.info("GN-93 已落盘 表%d：%s", spec.index, dest)
            return dest
        except Exception as exc:
            last_exc = exc
            _remove_quietly(dest)
            _remove_quietly(dest + ".part")
            slog.warning(
                "GN-93 导出 表%d 第 %d/%d 次失败：%s",
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-93 表%d 连续 %d 次导出失败：%s"
        % (spec.index, EXPORT_RETRY_TIMES, last_exc)
    )


def export_tables(
    data_date: str,
    folder: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    os.makedirs(folder, exist_ok=True)
    missing = missing_tables(folder, data_date)
    if not missing:
        slog.info("GN-93 表1~表14 原始表已齐，跳过下载：%s", folder)
        return table_paths(folder)
    info = user_info if isinstance(user_info, dict) else read_user_info()
    if not user_info_complete(info):
        raise RuntimeError(
            "CRM 未登录或 USER_INFO 不完整，无法导出：%s" % (info,)
        )
    slog.info(
        "GN-93 开始导出表1~表14 data_date=%s 缺失=%s",
        data_date,
        [spec.index for spec in missing],
    )
    queries = table_query_map(data_date)
    for spec in missing:
        _download_one_table(
            spec.key,
            queries[spec.key],
            user_info=info,
            data_date=data_date,
            folder=folder,
        )
    still_missing = missing_tables(folder, data_date)
    if still_missing:
        raise RuntimeError(
            "GN-93 仍有 %d 张原始表未下载成功：表%s"
            % (
                len(still_missing),
                "、表".join(str(item.index) for item in still_missing),
            )
        )
    return table_paths(folder)
