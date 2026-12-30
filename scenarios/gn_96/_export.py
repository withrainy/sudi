# -*- coding: utf-8 -*-
"""GN-96 CRM FineReport：读取 USER_INFO 拼 URL，逐表导出原始 xlsx。

本模块负责 GN96-1（CRM 客户明细表下载）：

* 协议客户交寄情况表：直接打开明细 viewlet（汇总级别=网点），
  按 6 个专业/产品口径 ×（当月、去年同期）导出 12 张表；
* 客户收入趋势分析（月）：打开 reportlet，按同样 6 个口径 ×
  （当月、去年同期）导出 12 张表。

导出动作与 GN-93/GN-94 保持一致：打开带查询参数的报表 URL → 点击「查询」→
等待页面就绪 → 用当前报表 sessionID 调 FineReport 导出接口取 xlsx 字节。
"""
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
from sudi_rpa.scenarios.gn_96._const import (
    AGREE_DETAIL_TOTAL_LEVEL,
    AGREE_DETAIL_VIEWLET_ENCODED,
    AGREE_MAIN_REPORTLET,
    AGREE_MAIN_TOTAL_LEVEL,
    AGREE_STAT_UNIT,
    CUST_LEVEL_LEGAL,
    EXPORT_FLAG,
    EXPORT_RETRY_TIMES,
    EXPORT_TIMEOUT_SEC,
    PAGE_LOAD_TIMEOUT_SEC,
    POLL_INTERVAL_SEC,
    PRODUCT_1ST,
    PRODUCT_2ND,
    PRODUCT_3RD,
    PROV_ID_1,
    REPORT_PATH,
    REPORT_TITLE_AGREE,
    REPORT_TITLE_TREND,
    RETRY_PAUSE_SEC,
    SPEC_TYPE_LABELS,
    STOCK_INCREASE_ALL,
    TABLE_BY_KEY,
    TABLE_SPECS,
    TREND_RANGE_START,
    TREND_REPORTLET,
    TREND_STAT_UNIT_AMOUNT,
    TREND_STAT_UNIT_CUSTOMER,
    TREND_TOTAL_LEVEL,
    TREND_TOP_1,
    TOTAL_TYPE_ZONE,
    TableSpec,
    TOP_1,
)
from sudi_rpa.scenarios.gn_96._disk import (
    report_month_param,
    table_path,
    table_paths,
    validate_table_xlsx,
)

_TREND_PRODUCT_KEYS = tuple(
    "FBIS_PRD_%s_CATE_ID_1" % level
    for level in ("1ST", "2ND", "3RD", "4TH", "5TH", "6TH", "7TH", "8TH")
)
_DETAIL_PRODUCT_KEYS = _TREND_PRODUCT_KEYS[:6]
_MAIN_PRODUCT_KEYS = _TREND_PRODUCT_KEYS[:6]
_MAIN_MIN_DATE = "2023-02"


_JS_REPORT_STATE = r"""
return (function(spec){
  try{
    if (typeof spec === 'string') {
      try { spec = JSON.parse(spec); } catch(e) { spec = {}; }
    }
    spec = spec || {};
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
    function norm(s){ return String(s == null ? '' : s).replace(/\s+/g, ''); }
    var bodyText = '';
    try{ bodyText = document.body ? String(document.body.innerText || document.body.textContent || '') : ''; }catch(e){}
    var nbody = norm(bodyText);
    var texts = spec.texts || [];
    var missingTexts = [];
    for(var i=0; i<texts.length; i++){
      var t = norm(texts[i]);
      if(t && nbody.indexOf(t) === -1) missingTexts.push(texts[i]);
    }
    function widgetValue(name){
      var el = document.querySelector('[widgetname="' + name + '"]');
      if(!el) return null;
      var out = String(el.innerText || el.textContent || '');
      var ins = el.querySelectorAll('input, textarea, select');
      for(var j=0; j<ins.length; j++){
        var v = '';
        try { v = ins[j].value; } catch(e){}
        if(v === null || v === undefined || v === '') {
          v = ins[j].getAttribute('value') || '';
        }
        if(v) out += '|' + String(v);
      }
      return norm(out);
    }
    var wspec = spec.widgets || {};
    var widgetMissing = [];
    var widgets = {};
    for(var name in wspec){
      if(!Object.prototype.hasOwnProperty.call(wspec, name)) continue;
      var got = widgetValue(name);
      widgets[name] = got;
      if(got === null || got.indexOf(norm(wspec[name])) === -1) widgetMissing.push(name);
    }
    return JSON.stringify({
      url: String(location.href || ''),
      title: String(document.title || ''),
      sid: String(sid || ''),
      content: content,
      missingTexts: missingTexts,
      widgetMissing: widgetMissing,
      widgets: widgets
    });
  }catch(e){
    return JSON.stringify({error: String(e && e.message || e)});
  }
})(arguments[0]);
"""

_JS_EXPORT = r"""
(function(){
  try{
    window.__RPA96DL = null;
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
      window.__RPA96DL = {state:'error', msg:'拿不到报表 sessionID'};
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
          window.__RPA96DL = {
            state:'error',
            msg:'导出返回非 xlsx（bytes=' + u8.length + '）：' + preview,
            sid: sid
          };
          return;
        }
        window.__RPA96DL = {
          state:'done',
          b64: toB64(u8),
          sid: sid,
          bytes: u8.length
        };
      }catch(e){
        window.__RPA96DL = {
          state:'error',
          msg: String(e && e.message || e),
          sid: sid
        };
      }
    })();
    return 'started';
  }catch(e){
    window.__RPA96DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

_JS_POLL_EXPORT = r"""
return (window.__RPA96DL && typeof window.__RPA96DL === 'object')
  ? JSON.stringify(window.__RPA96DL)
  : (window.__RPA96DL || null);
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
              document.querySelector('[widgetname=FORMSUBMIT] button') ||
              document.querySelector('[widgetname="FORMSUBMIT0"] button') ||
              document.querySelector('[widgetname=FORMSUBMIT0] button');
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


def _as_spec(spec: TableSpec | str) -> TableSpec:
    if isinstance(spec, TableSpec):
        return spec
    if isinstance(spec, str) and spec in TABLE_BY_KEY:
        return TABLE_BY_KEY[spec]
    raise ValueError("GN-96 未知原始表：%r" % (spec,))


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


def _auth_params(user_info: dict[str, Any]) -> dict[str, str]:
    """登录后从 sessionStorage.USER_INFO 取的 URL 身份参数。

    录制里查询 URL 使用小写键（staffName / operatorCode / orgLevel /
    serviceCode / crmStaffCode / orgId / exportFlag），报表参数表单使用
    大写键（STAFFNAME / ... / EXPORTFLAG）；两种形式都带上。
    """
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
    }
    return params


def _empty_product_params(keys: tuple[str, ...]) -> dict[str, str]:
    return {key: "" for key in keys}


def _apply_products(
    params: dict[str, str],
    keys: tuple[str, ...],
    spec: TableSpec,
) -> None:
    """按需求表1~表6写入产品层级（快包/特快为空，其余取产品四级）。"""
    category = spec.category
    if category.product_label and category.product_4th:
        params[keys[0]] = PRODUCT_1ST
        params[keys[1]] = PRODUCT_2ND
        params[keys[2]] = PRODUCT_3RD
        params[keys[3]] = category.product_4th


def _common_region_params() -> dict[str, str]:
    return {
        "PROV_ID_1": PROV_ID_1,
        "CITY_ID_1": "",
        "COUNTY_ID_1": "",
        "DOT_ID_1": "",
    }


def agree_main_query_params(
    user_info: dict[str, Any], data_date: str
) -> dict[str, str]:
    """主表（汇总级别=省，专业=快包）查询条件（录制 parameters_d 口径）。

    主表只用于业务上打开「客户数(个)」链接进入明细；本期导出明细表时直接
    打开明细 viewlet。保留该函数用于导航/核对。
    """
    month = report_month_param(data_date, 0)
    compare = report_month_param(data_date, -1)
    params: dict[str, str] = {
        **_common_region_params(),
        **_empty_product_params(_MAIN_PRODUCT_KEYS),
        "LEVEL_2": "0",
        "MAX_DATA_DATE": month,
        "MAX_DATE": month,
        "MIN_DATE": _MAIN_MIN_DATE,
        "MONTHS": "0",
        "SPEC_TYPE_ID_1": "02",
        "STATISTICAL_UNIT_1": AGREE_STAT_UNIT,
        "STATISTICAL_UNIT_2": "0",
        "STATIS_CON_END_MON_1": compare,
        "STATIS_CON_START_MON_1": compare,
        "STATIS_END_MON_1": month,
        "STATIS_START_MON_1": month,
        "TOP_1": "1000000",
        "TOTAL_LEVEL_1": AGREE_MAIN_TOTAL_LEVEL,
        "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
    }
    params.update(_auth_params(user_info))
    return params


def agree_detail_query_params(
    user_info: dict[str, Any],
    data_date: str,
    spec: TableSpec | str,
) -> dict[str, str]:
    """协议客户交寄情况表明细（汇总级别=网点）查询条件。"""
    item = _as_spec(spec)
    if item.family != "agree":
        raise ValueError("GN-96 不是协议客户交寄情况表：%r" % (item.key,))
    month = report_month_param(data_date, item.year_offset)
    compare = report_month_param(data_date, item.year_offset - 1)
    params: dict[str, str] = {
        **_common_region_params(),
        **_empty_product_params(_DETAIL_PRODUCT_KEYS),
        "COMMON_PROV_ID": "",
        "COMMON_CITY_ID": "",
        "COMMON_COUNTY_ID": "",
        "COMMON_DOT_ID": "",
        "COND": "2",
        "LEVEL_2": "0",
        "MAX_DATA_DATE": month,
        "MONTHS": "0",
        "SPEC_TYPE_ID_1": item.category.spec_type_id,
        "STATISTICAL_UNIT_1": AGREE_STAT_UNIT,
        "STATISTICAL_UNIT_2": "0",
        "STATIS_CON_END_MON_1": compare,
        "STATIS_CON_START_MON_1": compare,
        "STATIS_END_MON_1": month,
        "STATIS_START_MON_1": month,
        "TOP_1": TOP_1,
        "TOTAL_LEVEL_1": AGREE_DETAIL_TOTAL_LEVEL,
        "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
        # 录制中从主表跳转明细时携带的 FineReport 参数
        "HEADERADDED": "true",
        "ERROR_FORMAT": "html",
        "GZIPPED": "true",
        "COUNTER.FILTERED": "true",
        "CMD": "parameters_d",
        "__pi__": "true",
    }
    _apply_products(params, _DETAIL_PRODUCT_KEYS, item)
    params.update(_auth_params(user_info))
    return params


def trend_query_params(
    user_info: dict[str, Any],
    data_date: str,
    spec: TableSpec | str,
) -> dict[str, str]:
    """客户收入趋势分析（月）查询条件。"""
    item = _as_spec(spec)
    if item.family != "trend":
        raise ValueError("GN-96 不是客户收入趋势分析表：%r" % (item.key,))
    month = report_month_param(data_date, item.year_offset)
    range_start = (
        TREND_RANGE_START if TREND_RANGE_START <= month else month
    )
    params: dict[str, str] = {
        **_common_region_params(),
        **_empty_product_params(_TREND_PRODUCT_KEYS),
        "CUST_LEVEL_1": CUST_LEVEL_LEGAL,
        "DISPLAY_INDEX_1": "",
        "MONTHS": "1",
        "SPEC_TYPE_ID_1": item.category.spec_type_id,
        "STATISTICAL_UNIT_1": TREND_STAT_UNIT_AMOUNT,
        "STATISTICAL_UNIT_2": TREND_STAT_UNIT_CUSTOMER,
        "STATIS_END_DATE_1": month,
        "STATIS_END_DATE_2": month,
        "STATIS_START_DATE_1": month,
        "STATIS_START_DATE_2": range_start,
        "STOCK_INCREASE_1": STOCK_INCREASE_ALL,
        "TOP_1": TREND_TOP_1,
        "TOTAL_LEVEL_1": TREND_TOTAL_LEVEL,
        "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
    }
    _apply_products(params, _TREND_PRODUCT_KEYS, item)
    params.update(_auth_params(user_info))
    return params


def query_params_for_spec(
    user_info: dict[str, Any],
    data_date: str,
    spec: TableSpec | str,
) -> dict[str, str]:
    item = _as_spec(spec)
    if item.family == "agree":
        return agree_detail_query_params(user_info, data_date, item)
    return trend_query_params(user_info, data_date, item)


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


def build_agree_main_url(user_info: dict[str, Any], data_date: str) -> str:
    query = urlencode(
        _url_params(agree_main_query_params(user_info, data_date))
    )
    return (
        "%s%s?reportlet=%s&%s"
        % (SERVER_BASE, REPORT_PATH, AGREE_MAIN_REPORTLET, query)
    )


def build_agree_detail_url(
    user_info: dict[str, Any], data_date: str, spec: TableSpec | str
) -> str:
    query = urlencode(
        _url_params(agree_detail_query_params(user_info, data_date, spec))
    )
    return (
        "%s%s?viewlet=%s&%s"
        % (SERVER_BASE, REPORT_PATH, AGREE_DETAIL_VIEWLET_ENCODED, query)
    )


def build_trend_url(
    user_info: dict[str, Any], data_date: str, spec: TableSpec | str
) -> str:
    query = urlencode(
        _url_params(trend_query_params(user_info, data_date, spec))
    )
    return "%s%s?reportlet=%s&%s" % (
        SERVER_BASE,
        REPORT_PATH,
        TREND_REPORTLET,
        query,
    )


def build_table_url(
    user_info: dict[str, Any], data_date: str, spec: TableSpec | str
) -> str:
    item = _as_spec(spec)
    if item.family == "agree":
        return build_agree_detail_url(user_info, data_date, item)
    return build_trend_url(user_info, data_date, item)


def expected_report_state(
    spec: TableSpec | str, data_date: str
) -> dict[str, Any]:
    """页面就绪/查询口径生效的文本与参数控件期望值（供 JS 校验）。"""
    item = _as_spec(spec)
    month = report_month_param(data_date, item.year_offset)
    # SPEC_TYPE_ID_1 控件显示的是「专业」而不是产品名：快包=02 显示快包，
    # 特快=01 显示特快。特快专递汇总等产品口径是在产品四级控件里体现的。
    spec_label = SPEC_TYPE_LABELS.get(
        item.category.spec_type_id, item.category.label
    )
    widgets: dict[str, str] = {
        "SPEC_TYPE_ID_1": spec_label,
    }
    if item.category.product_label:
        widgets["FBIS_PRD_4TH_CATE_ID_1"] = item.category.product_label
    if item.family == "agree":
        compare = report_month_param(data_date, item.year_offset - 1)
        texts = [REPORT_TITLE_AGREE, "省份编码", "网点机构编码", "协议客户名称"]
        widgets.update(
            {
                "STATIS_START_MON_1": month,
                "STATIS_CON_START_MON_1": compare,
                "TOTAL_TYPE_1": "按区划",
                "TOTAL_LEVEL_1": "网点",
                "STATISTICAL_UNIT_1": "个",
            }
        )
    else:
        texts = [
            REPORT_TITLE_TREND,
            "统计日期：%s~%s" % (month, month),
            "省份编码",
            "省份名称",
        ]
        widgets.update(
            {
                "STATIS_START_DATE_1": month,
                "STATIS_END_DATE_1": month,
                "CUST_LEVEL_1": "法定客户",
                "STOCK_INCREASE_1": "全部",
                "TOTAL_LEVEL_1": "省",
                "STATISTICAL_UNIT_1": "万",
            }
        )
    return {"texts": texts, "widgets": widgets}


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
        slog.warning("GN-96 CRM 点击查询失败：%s", exc)
        return "ERR:%s" % exc


def _click_query_when_ready(timeout: float = PAGE_LOAD_TIMEOUT_SEC) -> None:
    """打开报表后先点击「查询」，等待查询按钮出现并成功点击。"""
    deadline = time.time() + max(float(timeout), 1.0)
    last = ""
    while True:
        last = _click_query()
        if last == "CLICKED":
            slog.info("GN-96 已点击查询")
            time.sleep(0.5)
            return
        if time.time() >= deadline:
            raise TimeoutError(
                "GN-96 CRM 报表查询按钮未就绪（已等待 %.0fs）：%s"
                % (timeout, last or "未找到查询按钮")
            )
        time.sleep(0.5)


def _wait_report_ready(
    expected: dict[str, Any],
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
) -> str:
    deadline = time.time() + max(float(timeout), 1.0)
    last: dict[str, Any] = {}
    payload = json.dumps(expected, ensure_ascii=False)
    while True:
        try:
            last = _as_obj(
                _web().execute_script(_JS_REPORT_STATE, payload)
            )
        except Exception as exc:  # noqa: BLE001
            last = {"error": str(exc)}
        sid = str(last.get("sid") or "").strip()
        missing_texts = last.get("missingTexts") or []
        widget_missing = last.get("widgetMissing") or []
        if (
            sid
            and last.get("content")
            and not missing_texts
            and not widget_missing
        ):
            return sid
        if time.time() >= deadline:
            raise TimeoutError(
                "GN-96 CRM 报表未就绪（已等待 %.0fs）：url=%s title=%s "
                "sid=%s content=%s missingTexts=%s widgetMissing=%s "
                "widgets=%s err=%s"
                % (
                    timeout,
                    last.get("url", ""),
                    last.get("title", ""),
                    sid,
                    last.get("content"),
                    missing_texts,
                    widget_missing,
                    last.get("widgets", {}),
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
            raise TimeoutError("GN-96 CRM 报表导出超时（已等待 %.0fs）" % timeout)
        time.sleep(POLL_INTERVAL_SEC)


def _remove_quietly(path: str) -> None:
    if path and os.path.isfile(path):
        try:
            os.remove(path)
        except OSError:
            pass


def export_current_report(
    dest: str, spec: TableSpec | str, data_date: str = ""
) -> None:
    item = _as_spec(spec)
    _web().execute_script(_JS_EXPORT)
    result = _poll_export()
    if str(result.get("state") or "") != "done":
        raise RuntimeError(
            "GN-96 表%d 导出失败：%s"
            % (item.index, result.get("msg") or result)
        )
    try:
        data = base64.b64decode(
            str(result.get("b64") or ""), validate=True
        )
    except Exception as exc:
        raise RuntimeError(
            "GN-96 表%d 导出内容不是有效 Base64：%s" % (item.index, exc)
        ) from exc
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    with open(partial, "wb") as handle:
        handle.write(data)
    reasons = validate_table_xlsx(partial, item, data_date)
    if reasons:
        _remove_quietly(partial)
        raise RuntimeError(
            "GN-96 表%d 导出校验失败：%s（%d 字节）：%s"
            % (
                item.index,
                os.path.basename(dest),
                len(data),
                "；".join(reasons),
            )
        )
    os.replace(partial, dest)


def _download_one_table(
    spec: TableSpec,
    user_info: dict[str, Any],
    data_date: str,
    work_dir: str,
) -> str:
    dest = table_path(work_dir, spec, data_date)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            url = build_table_url(user_info, data_date, spec)
            slog.info(
                "GN-96 导出 %s 表%d 第 %d/%d 次",
                spec.family,
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            _open_url(url)
            _click_query_when_ready()
            _wait_report_ready(
                expected_report_state(spec, data_date)
            )
            export_current_report(dest, spec, data_date)
            slog.info("GN-96 已落盘 表%d：%s", spec.index, dest)
            return dest
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            _remove_quietly(dest)
            _remove_quietly(dest + ".part")
            _remove_quietly(dest + ".invalid.xlsx")
            slog.warning(
                "GN-96 导出 %s 表%d 第 %d/%d 次失败：%s",
                spec.family,
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-96 表%d 连续 %d 次导出失败：%s"
        % (spec.index, EXPORT_RETRY_TIMES, last_exc)
    )


def export_tables(
    data_date: str,
    work_dir: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    """导出该报告月缺失的原始表（已存在且校验有效的表跳过）。"""
    missing = [
        spec
        for spec in TABLE_SPECS
        if not _valid_existing(
            table_path(work_dir, spec, data_date), spec, data_date
        )
    ]
    if not missing:
        slog.info(
            "GN-96 24 张客户明细表已齐，跳过下载：%s", work_dir
        )
        return table_paths(work_dir, data_date)
    info = user_info if isinstance(user_info, dict) else read_user_info()
    if not user_info_complete(info):
        raise RuntimeError(
            "CRM 未登录或 USER_INFO 不完整，无法导出：%s" % (info,)
        )
    slog.info(
        "GN-96 开始导出 data_date=%s 缺失表=%s",
        data_date,
        [spec.key for spec in missing],
    )
    for spec in missing:
        _download_one_table(spec, info, data_date, work_dir)
    still_missing = [
        spec
        for spec in TABLE_SPECS
        if not _valid_existing(
            table_path(work_dir, spec, data_date), spec, data_date
        )
    ]
    if still_missing:
        raise RuntimeError(
            "GN-96 仍有 %d 张原始表未下载成功：%s"
            % (
                len(still_missing),
                "、".join(
                    "%s#%d" % (item.family, item.index)
                    for item in still_missing
                ),
            )
        )
    return table_paths(work_dir, data_date)


def _valid_existing(path: str, spec: TableSpec, data_date: str) -> bool:
    return not validate_table_xlsx(path, spec, data_date)
