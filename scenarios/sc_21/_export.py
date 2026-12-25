# -*- coding: utf-8 -*-
"""SC-21 CRM 导出：21/12 张 FineReport（带参 URL + fetch）+ 1 张预警简报（优先直连 API，失败回退界面 XHR 拦截）。"""
from __future__ import annotations

import base64
import json
import os
import tempfile
import time
from typing import Any
from urllib.parse import quote, urlencode

from sudi_rpa import logger as slog
from sudi_rpa.platforms.crm.const import SERVER_BASE
from sudi_rpa.platforms.crm.login import (
    read_user_info,
    user_info_complete,
)
from sudi_rpa.scenarios.sc_21._const import (
    ACC_TYPE_CURRENT_YEAR,
    C002_IS_SHOW,
    C002_IS_STATIS_TYPE_LEGAL,
    C002_SHOW_TYPE_BY_SPEC,
    C002_TEXTEDI_C,
    C006_IS_STATIS_TYPE_LEGAL,
    C006_SHOW_TYPE,
    C014_CUST_STAT_LEGAL,
    C014_FULL_SPEC,
    C014_LAST_Y_CUST_LVL,
    C014_SHOW_TYPE,
    EXPORT_FLAG,
    EXPORT_RETRY_TIMES,
    EXPORT_TIMEOUT_SEC,
    IS_CANCEL_CUST_NO,
    IS_MAX_FLAG,
    LEVEL_FIXED,
    PAGE_LOAD_TIMEOUT_SEC,
    POLL_INTERVAL_SEC,
    PROV_ID_HQ,
    PROV_ID_HQ_WITH_UNKNOWN,
    REPORT_PATH,
    RETRY_PAUSE_SEC,
    STATISTICAL_UNIT_1,
    STATISTICAL_UNIT_2,
    TOP_1,
    TOP_2,
    TOTAL_LEVEL_PROVINCE,
    TOTAL_TYPE_ZONE,
    W_ACT_BELONG_PLATE,
    W_ACT_BUSI_1,
    W_ACT_CREATE_LVL_ALL,
    W_ACT_LEVEL_60,
    W_ACT_STATUS_RUNNING,
    W_ACT_UNIT_AMT,
    W_ACT_UNIT_NUM,
    W_INCOME_D_CY,
    W_INCOME_D_LY,
    W_INCOME_D_STATIS_TIME,
    W_INCOME_D_STOCK_ALL,
    W_MONITOR_CREATE_LEVEL,
    W_MONITOR_SHOW_LEVEL,
    W_MONITOR_TOTAL_LEVEL_PROV,
    W_MONITOR_UNIT_AMT,
    W_MONITOR_UNIT_NUM,
    W_TARGET_AAA,
    W_TARGET_DECIMAL_1,
    W_TARGET_DECIMAL_2,
    W_TARGET_PROV_ALL,
    W_TARGET_TYPE_ISSUED,
    W_TARGET_UNIT_AMT,
    W_TARGET_UNIT_CUST,
    W_TEAM_AMT_TYPE,
    W_TEAM_BUSI_CODE,
    W_TEAM_CUST_STATUS,
    W_TEAM_CUST_TYPE,
    W_TEAM_DTL_SHOW_1,
    W_TEAM_DTL_TOP_1,
    W_TEAM_MARKETER_TYPE,
    W_TEAM_NATURE,
    W_TEAM_SALE_EMP_SIGN,
    W_TEAM_TOTAL_LEVEL_PROV,
    WARNING_API_PATH,
    WARNING_API_TIMEOUT_SEC,
    WARNING_BUSINESS_LINE_DEFAULT,
    WARNING_GROUP_ID,
    WARNING_PAGE_PATH,
    WARNING_RULE_GROUP,
    WARNING_SUMMARY_TAB,
    WARNING_UI_TIMEOUT_SEC,
    WITH_THEN_LOWER_YES,
)
from sudi_rpa.scenarios.sc_21._disk import (
    TableSpec,
    build_table_specs,
    build_weekly_table_specs,
    existing_valid_table,
    is_valid_table_file,
    missing_tables,
    month_last_day,
    prev_month_str,
    resolve_target_path,
    resolved_table_paths,
    sniff_table_bytes,
    weekly_missing_tables,
    weekly_resolved_table_paths,
)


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


def _atomic_write(path: str, data: bytes) -> None:
    directory = os.path.dirname(path) or os.curdir
    os.makedirs(directory, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(
        prefix="." + os.path.basename(path) + ".part.",
        dir=directory,
    )
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(data)
        os.replace(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


# ================= 身份参数与 URL 构造 =================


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


def build_warning_user_info_header(user_info: dict[str, Any]) -> str:
    """把 sessionStorage.USER_INFO 组装成预警简报接口所需的 userInfo 请求头。"""
    info = user_info if isinstance(user_info, dict) else {}
    busi = str(
        info.get("industryType") or WARNING_BUSINESS_LINE_DEFAULT
    ).strip()
    pairs = [
        ("ID", str(info.get("id") or "").strip()),
        ("NAME", quote(str(info.get("username") or "").strip(), safe="")),
        ("ORG_ID", str(info.get("orgId") or "").strip()),
        ("ORG_NAME", quote(str(info.get("orgName") or "").strip(), safe="")),
        (
            "CODE",
            str(info.get("staffCode") or info.get("code") or "").strip(),
        ),
        ("STAFF_ID", str(info.get("staffId") or "").strip()),
        (
            "DISTRICT_ID",
            str(info.get("districtId") or info.get("regionId") or "").strip(),
        ),
        ("DISTRICT_TYPE_ID", str(info.get("districtTypeId") or "").strip()),
        ("SERVICE_CODE", str(info.get("serviceCode") or "").strip()),
        ("ORG_CODE", str(info.get("orgCode") or "").strip()),
        ("busiCode", busi),
    ]
    return "&".join("%s=%s" % (k, v) for k, v in pairs if v != "")


def _identity_query_params(user_info: dict[str, Any]) -> dict[str, str]:
    if not user_info_complete(user_info):
        raise ValueError("CRM USER_INFO 不完整，无法拼报表 URL：%s" % (user_info,))
    u = _user_param_values(user_info)
    return {
        "fine_username": u["CRMSTAFFCODE"],
        "STAFFNAME": u["STAFFNAME"],
        "OPERATORCODE": u["OPERATORCODE"],
        "ORGLEVEL": u["ORGLEVEL"],
        "SERVICECODE": u["SERVICECODE"],
        "CRMSTAFFCODE": u["CRMSTAFFCODE"],
        "ORGID": u["ORGID"],
        "EXPORTFLAG": EXPORT_FLAG,
        "staffName": u["STAFFNAME"],
        "operatorCode": u["OPERATORCODE"],
        "orgLevel": u["ORGLEVEL"],
        "serviceCode": u["SERVICECODE"],
        "crmStaffCode": u["CRMSTAFFCODE"],
        "orgId": u["ORGID"],
        "exportFlag": EXPORT_FLAG,
    }


def build_report_params(
    user_info: dict[str, Any],
    spec: TableSpec,
) -> dict[str, str]:
    """按 USER_INFO 与单表口径拼 FineReport 查询参数（全部来自 HAR 实测）。"""
    if spec.kind == "warning":
        raise ValueError("预警简报不是 FineReport 报表：%s" % spec.key)

    params = _identity_query_params(user_info)

    if spec.kind == "c002":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "SHOW_TYPE_1": C002_SHOW_TYPE_BY_SPEC,
                "IS_STATIS_TYPE_1": C002_IS_STATIS_TYPE_LEGAL,
                "IS_SHOW_1": C002_IS_SHOW,
                "IS_STATIS_TIME": spec.is_statis_time,
                "STOCK_INCREASE_1": spec.stock_increase,
                "WITH_THEN_LOWER_1": WITH_THEN_LOWER_YES,
                "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
                "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
                "PROV_ID_1": PROV_ID_HQ,
                "PROV_ID_11": PROV_ID_HQ,
                "TOP_1": TOP_1,
                "TOP_2": TOP_2,
                "TEXTEDI_C": C002_TEXTEDI_C,
                "STATIS_DATE_START_1": spec.start_month,
                "STATIS_DATE_END_1": spec.end_month,
                "CONT_DATE_START_1": spec.compare_start,
                "CONT_DATE_END_1": spec.compare_end,
                "LEVEL_START_1": spec.end_month,
            }
        )
    elif spec.kind == "c006":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "IS_STATIS_TYPE_1": C006_IS_STATIS_TYPE_LEGAL,
                "IS_CANCEL_CUST_1": IS_CANCEL_CUST_NO,
                "SHOW_TYPE_1": C006_SHOW_TYPE,
                "WITH_THEN_LOWER_1": WITH_THEN_LOWER_YES,
                "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
                "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
                "PROV_ID_1": PROV_ID_HQ,
                "PROV_ID_2": PROV_ID_HQ,
                "TOP_1": TOP_1,
                "SPEC_TYPE_ID_1": spec.spec_type_id,
                "LOST_CUST_TYPE_1": spec.lost_cust_type,
                "STATIS_DATE_START_1": spec.start_month,
                "STATIS_DATE_END_1": spec.end_month,
                "CONT_DATE_START_1": spec.compare_start,
                "CONT_DATE_END_1": spec.compare_end,
                "CUST_MAST_DATE_1": month_last_day(spec.end_month),
                "LEVEL_START_1": prev_month_str(spec.end_month),
                "LEVEL_END_1": spec.compare_end,
            }
        )
    elif spec.kind == "c014":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "CUST_STAT": C014_CUST_STAT_LEGAL,
                "FULL_SPEC": C014_FULL_SPEC,
                "LAST_Y_CUST_LVL_1": C014_LAST_Y_CUST_LVL,
                "SHOW_TYPE_1": C014_SHOW_TYPE,
                "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
                "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
                "PROV_ID_1": PROV_ID_HQ,
                "TOP_1": TOP_1,
                "STATIS_MONTH_1": spec.start_month,
                "STAT_DATE_2": month_last_day(spec.start_month),
            }
        )
    elif spec.kind == "c005":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "ACC_TYPE_1": ACC_TYPE_CURRENT_YEAR,
                "IS_CANCEL_CUST_1": IS_CANCEL_CUST_NO,
                "WITH_THEN_LOWER_1": WITH_THEN_LOWER_YES,
                "IS_MAX": IS_MAX_FLAG,
                "PROV_ID_1": PROV_ID_HQ_WITH_UNKNOWN,
                "STAT_DATE": spec.start_month,
                "STAT_DATE_1": prev_month_str(spec.start_month),
            }
        )
    elif spec.kind == "c001":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "ACC_TYPE_1": ACC_TYPE_CURRENT_YEAR,
                "IS_CANCEL_CUST_1": IS_CANCEL_CUST_NO,
                "WITH_THEN_LOWER_1": WITH_THEN_LOWER_YES,
                "IS_MAX": IS_MAX_FLAG,
                "PROV_ID_1": PROV_ID_HQ_WITH_UNKNOWN,
                "PROV_ID_2": PROV_ID_HQ_WITH_UNKNOWN,
                "STATIS_MONTH_1": spec.start_month,
                "TIME_1": month_last_day(spec.start_month),
            }
        )
    elif spec.kind in ("w_act_prov", "w_act_nat"):
        u = _user_param_values(user_info)
        params.update(
            {
                "BUSI_1": W_ACT_BUSI_1,
                "LEVEL": "2" if spec.kind == "w_act_prov" else "1",
                "LEVEL_1": "1",
                "ACTIVE_CREATE_LVL": W_ACT_CREATE_LVL_ALL,
                "ACTIVE_LEVEL_1": W_ACT_LEVEL_60,
                "ACTIVITY_STATUS_1": W_ACT_STATUS_RUNNING,
                "BELONG_PLATE_1": W_ACT_BELONG_PLATE,
                "UNIT_AMT_1": W_ACT_UNIT_AMT,
                "UNIT_NUM_1": W_ACT_UNIT_NUM,
                "AAA": "1",
                "BBB": "0",
                "CCC": "0",
                "DDD": "0",
                "QUANXIAN": "||||||||%s||%s" % (u["ORGID"], u["OPERATORCODE"]),
                "START_DATE": spec.start_month,
                "STATIS_DATE_1": spec.end_month,
                "STATIS_DATE_2": spec.end_month,
            }
        )
    elif spec.kind == "w_target":
        params.update(
            {
                "LEVEL": "2",
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "STATISTICAL_UNIT_1": W_TARGET_UNIT_AMT,
                "STATISTICAL_UNIT_2": W_TARGET_UNIT_CUST,
                "DECIMAL_1": W_TARGET_DECIMAL_1,
                "DECIMAL_2": W_TARGET_DECIMAL_2,
                "TARGET_TYPE_1": W_TARGET_TYPE_ISSUED,
                "TOP_1": TOP_1,
                "PROV_ID_2": W_TARGET_PROV_ALL,
                "AAA": W_TARGET_AAA,
                "ZYD": "1",
                "ZZY": "1",
                "STAT_DATE_1": spec.end_month,
            }
        )
    elif spec.kind in ("w_team_sum", "w_team_dtl"):
        u = _user_param_values(user_info)
        params.update(
            {
                "TOTAL_LEVEL_1": W_TEAM_TOTAL_LEVEL_PROV,
                "CUST_STATUS_1": W_TEAM_CUST_STATUS,
                "CUST_TYPE_1": W_TEAM_CUST_TYPE,
                "AMT_TYPE_1": W_TEAM_AMT_TYPE,
                "NATURE_1": W_TEAM_NATURE,
                "SALE_EMP_SIGN_1": W_TEAM_SALE_EMP_SIGN,
                "BUSI_CODE_1": W_TEAM_BUSI_CODE,
                "MARKETER_TYPE_1": W_TEAM_MARKETER_TYPE,
                "QUANXIAN": "||||||||%s||%s" % (u["ORGID"], u["OPERATORCODE"]),
                "STATIS_DATE_1": spec.end_month,
            }
        )
        if spec.kind == "w_team_dtl":
            params["SHOW_1"] = W_TEAM_DTL_SHOW_1
            params["TOP_1"] = W_TEAM_DTL_TOP_1
    elif spec.kind in ("w_stock", "w_compete"):
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": W_MONITOR_TOTAL_LEVEL_PROV,
                "SHOW_LEVEL_1": W_MONITOR_SHOW_LEVEL,
                "CREATE_LEVEL_1": W_MONITOR_CREATE_LEVEL,
                "UNIT_AMT_1": W_MONITOR_UNIT_AMT,
                "UNIT_NUM_1": W_MONITOR_UNIT_NUM,
                "STATIS_MONTH_1": spec.end_month,
            }
        )
    elif spec.kind == "w_income_d":
        params.update(
            {
                "LEVEL": LEVEL_FIXED,
                "TOTAL_LEVEL_1": TOTAL_LEVEL_PROVINCE,
                "TOTAL_TYPE_1": TOTAL_TYPE_ZONE,
                "IS_STATIS_TYPE_1": C002_IS_STATIS_TYPE_LEGAL,
                "SHOW_TYPE_1": C002_SHOW_TYPE_BY_SPEC,
                "STOCK_INCREASE_1": W_INCOME_D_STOCK_ALL,
                "IS_STATIS_TIME": W_INCOME_D_STATIS_TIME,
                "IS_SHOW_1": C002_IS_SHOW,
                "CY": W_INCOME_D_CY,
                "LY": W_INCOME_D_LY,
                "WITH_THEN_LOWER_1": WITH_THEN_LOWER_YES,
                "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
                "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
                "PROV_ID_1": PROV_ID_HQ,
                "PROV_ID_11": PROV_ID_HQ,
                "TOP_1": TOP_1,
                "TOP_2": TOP_2,
                "TEXTEDI_C": C002_TEXTEDI_C,
                "STATIS_DATE_START_1": spec.start_month,
                "STATIS_DATE_END_1": spec.end_month,
                "CONT_DATE_START_1": spec.compare_start,
                "CONT_DATE_END_1": spec.compare_end,
                "LEVEL_START_1": prev_month_str(spec.end_month[:7]),
            }
        )
    else:
        raise ValueError("SC-21 未知报表类型：%r" % (spec.kind,))

    return params


def build_report_url(user_info: dict[str, Any], spec: TableSpec) -> str:
    params = build_report_params(user_info, spec)
    tail_pairs: list[tuple[str, str]] = []
    if spec.op:
        tail_pairs.append(("op", spec.op))
    for key, value in params.items():
        if value is None:
            continue
        tail_pairs.append((str(key), str(value)))
    query = urlencode(tail_pairs)
    if spec.viewlet_encoded:
        return "%s%s?viewlet=%s&%s" % (
            SERVER_BASE,
            REPORT_PATH,
            spec.viewlet_encoded,
            query,
        )
    return "%s%s?%s" % (
        SERVER_BASE,
        REPORT_PATH,
        urlencode([("reportlet", spec.reportlet)] + tail_pairs),
    )


# ================= 帆软报表页面交互 + 同源 fetch 导出 =================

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
      var all = document.querySelectorAll('a,input[type=button],input[type=submit],div,span');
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

_JS_REPORT_STATE = r"""
return (function(){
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
    var loading = !!document.querySelector(
      '.fr-loading,.ui-state-loading,.fr-mask-loading'
    );
    var hasContent = !!(
      document.querySelector('.pageContentDIV') ||
      document.querySelector('.x-table') ||
      document.querySelector('.frozen-corner') ||
      document.querySelector('.content-container table')
    );
    return JSON.stringify({
      url: String(location.href || ''),
      title: String(document.title || ''),
      sid: String(sid || ''),
      loading: loading,
      content: hasContent
    });
  }catch(e){
    return JSON.stringify({error: String(e && e.message || e)});
  }
})();
"""

_JS_FR_EXPORT = r"""
(function(){
  try{
    window.__RPA21DL = null;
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
      window.__RPA21DL = {state:'error', msg:'拿不到报表 sessionID'};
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
        window.__RPA21DL = {
          state:'done',
          b64: toB64(u8),
          sid: sid,
          bytes: u8.length
        };
      }catch(e){
        window.__RPA21DL = {
          state:'error',
          msg: String(e && e.message || e),
          sid: sid
        };
      }
    })();
    return 'started';
  }catch(e){
    window.__RPA21DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

_JS_POLL_FR_EXPORT = r"""
return (window.__RPA21DL && typeof window.__RPA21DL === 'object')
  ? JSON.stringify(window.__RPA21DL)
  : (window.__RPA21DL || null);
"""


def _open_url(url: str) -> None:
    wc = _web()
    opener = getattr(wc, "open", None) or getattr(wc, "open_url", None)
    if not opener:
        raise RuntimeError("webClient 没有 open / open_url")
    opener(url)


def _click_query_when_ready(
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
) -> None:
    deadline = time.time() + max(float(timeout), 1.0)
    last = ""
    while True:
        try:
            last = str(_web().execute_script(_JS_CLICK_QUERY) or "").strip()
        except Exception as exc:  # noqa: BLE001
            last = "ERR:%s" % exc
        if last == "CLICKED":
            time.sleep(0.8)
            return
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 报表查询按钮未就绪（已等待 %.0fs）：%s" % (timeout, last)
            )
        time.sleep(0.5)


def _wait_report_ready(timeout: float = PAGE_LOAD_TIMEOUT_SEC) -> str:
    deadline = time.time() + max(float(timeout), 1.0)
    last: dict[str, Any] = {}
    stable_since: float | None = None
    while True:
        try:
            last = _as_obj(_web().execute_script(_JS_REPORT_STATE))
        except Exception as exc:  # noqa: BLE001
            last = {"error": str(exc)}
        sid = str(last.get("sid") or "").strip()
        ready = bool(sid and last.get("content") and not last.get("loading"))
        if ready:
            if stable_since is None:
                stable_since = time.time()
            elif time.time() - stable_since >= 0.6:
                return sid
        else:
            stable_since = None
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 报表未就绪（已等待 %.0fs）：url=%s sid=%s content=%s loading=%s err=%s"
                % (
                    timeout,
                    last.get("url", ""),
                    sid,
                    last.get("content"),
                    last.get("loading"),
                    last.get("error", ""),
                )
            )
        time.sleep(0.5)


def _poll_fr_export(timeout: float = EXPORT_TIMEOUT_SEC) -> dict[str, Any]:
    deadline = time.time() + max(float(timeout), 1.0)
    while True:
        try:
            value = _web().execute_script(_JS_POLL_FR_EXPORT)
        except Exception:
            value = None
        obj = _as_obj(value)
        state = str(obj.get("state") or "")
        if state in ("done", "error"):
            return obj
        if time.time() >= deadline:
            raise TimeoutError("CRM 报表导出超时（已等待 %.0fs）" % timeout)
        time.sleep(POLL_INTERVAL_SEC)


def _save_validated_table(data: bytes, target: str, label: str) -> str:
    sniff = sniff_table_bytes(data, label)
    final, note = resolve_target_path(target, sniff)
    if note:
        slog.warning("SC-21 %s：%s", label, note)
    _atomic_write(final, data)
    if not is_valid_table_file(final):
        try:
            os.remove(final)
        except OSError:
            pass
        raise ValueError("SC-21 %s 落盘校验失败：%s" % (label, final))
    return final


def _export_one_finereport(
    spec: TableSpec,
    user_info: dict[str, Any],
    folder: str,
) -> str:
    target = os.path.join(folder, spec.filename)
    url = build_report_url(user_info, spec)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "SC-21 导出 [%d] %s 第 %d/%d 次",
                spec.index,
                spec.filename,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            _open_url(url)
            _click_query_when_ready()
            _wait_report_ready()
            _web().execute_script(_JS_FR_EXPORT)
            res = _poll_fr_export()
            if str(res.get("state") or "") != "done":
                raise RuntimeError(
                    "FineReport 导出失败：%s" % (res.get("msg") or res)
                )
            raw = base64.b64decode(str(res.get("b64") or ""), validate=True)
            final = _save_validated_table(raw, target, spec.filename)
            slog.info(
                "SC-21 已落盘 [%d] %s (%d 字节)",
                spec.index,
                os.path.basename(final),
                len(raw),
            )
            return final
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            slog.warning(
                "SC-21 导出 [%d] %s 第 %d/%d 次失败：%s",
                spec.index,
                spec.filename,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "SC-21 [%d] %s 连续 %d 次导出失败：%s"
        % (spec.index, spec.filename, EXPORT_RETRY_TIMES, last_exc)
    )


# ================= 预警简报：优先直连 API，失败回退界面 XHR 拦截 =================

_JS_WARNING_API_FETCH = r"""
return (function(opts){
  window.__RPA21WARN_API = {done:false, ok:false, b64:'', code:'', msg:''};
  function tryDecode(v){ try{ return decodeURIComponent(v); }catch(e){ return String(v); } }
  function cookieVal(name){
    try{
      var parts = document.cookie.split(';');
      for(var i=0;i<parts.length;i++){
        var p = parts[i].replace(/^\s+/, '');
        var eq = p.indexOf('=');
        if(eq > 0 && p.slice(0, eq) === name) return tryDecode(p.slice(eq + 1));
      }
    }catch(e){}
    return '';
  }
  function toB64(bytes){
    var CH = 0x8000, s = '';
    for(var i=0;i<bytes.length;i+=CH){
      s += String.fromCharCode.apply(null, bytes.subarray(i, i+CH));
    }
    return btoa(s);
  }
  var sid = cookieVal('session_id');
  var sign = cookieVal('sign');
  var headers = {
    'Content-Type': 'application/json;charset=UTF-8',
    'BusinessLine': opts.businessLine || 'B'
  };
  if(sid) headers['SessionId'] = sid;
  if(sign) headers['Sign'] = sign;
  if(opts.userInfoHeader) headers['userInfo'] = opts.userInfoHeader;

  var targetUrl = (window.location && window.location.origin ? window.location.origin : '') + (opts.path || '');
  (async function(){
    try{
      var resp = await fetch(targetUrl, {
        method: 'POST',
        credentials: 'same-origin',
        headers: headers,
        body: JSON.stringify(opts.body)
      });
      var buf = await resp.arrayBuffer();
      var u8 = new Uint8Array(buf);
      if(!resp.ok){
        window.__RPA21WARN_API = {done:true, ok:false, b64:'', code:String(resp.status), msg:'HTTP ' + resp.status};
        return;
      }
      window.__RPA21WARN_API = {done:true, ok:true, b64:toB64(u8), bytes:u8.length, sid:!!sid, sign:!!sign};
    }catch(e){
      window.__RPA21WARN_API = {done:true, ok:false, b64:'', code:'fetch_error', msg:String(e && e.message || e)};
    }
  })();
  return {started:true, has_sid:!!sid, has_sign:!!sign};
})(arguments[0]);
"""

_JS_WARNING_HOOK_EXPORT = r"""
return (function(){
  window.__rpa21_warn_b64 = '';
  window.__rpa21_warn_state = 'idle';
  if(window.__rpa21_warn_hooked) return {installed:true, reused:true};
  window.__rpa21_warn_hooked = true;
  function toB64(bytes){
    var CH = 0x8000, s = '';
    for(var i=0;i<bytes.length;i+=CH){
      s += String.fromCharCode.apply(null, bytes.subarray(i, i+CH));
    }
    return btoa(s);
  }
  function take(bytes){
    if(bytes && bytes.length > 1 && bytes[0] === 80 && bytes[1] === 75){
      window.__rpa21_warn_b64 = toB64(bytes);
      window.__rpa21_warn_state = 'ok';
      return true;
    }
    window.__rpa21_warn_state = 'not_xlsx';
    return false;
  }
  var origOpen = XMLHttpRequest.prototype.open;
  var origSend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function(m, u){
    try{ this.__rpa21_u = String(u || ''); }catch(e){}
    return origOpen.apply(this, arguments);
  };
  XMLHttpRequest.prototype.send = function(){
    var xhr = this;
    try{
      if(String(xhr.__rpa21_u || '').indexOf('exportSummaryData') >= 0){
        xhr.addEventListener('load', function(){
          try{
            var resp = xhr.response;
            if(resp instanceof ArrayBuffer){
              take(new Uint8Array(resp));
            }else if(resp instanceof Blob){
              var fr = new FileReader();
              fr.onload = function(){ try{ take(new Uint8Array(fr.result)); }catch(e){ window.__rpa21_warn_state = 'blob_err'; } };
              fr.readAsArrayBuffer(resp);
            }else{
              window.__rpa21_warn_state = 'unknown_type';
            }
          }catch(e){
            window.__rpa21_warn_state = 'err:' + String(e && e.message || e);
          }
        });
      }
    }catch(e){}
    return origSend.apply(this, arguments);
  };
  return {installed:true};
})();
"""

_JS_WARNING_UI_CLICK = r"""
return (function(opts){
  var year = String(opts.year || '');
  var monthNum = String(parseInt(opts.month || '0', 10));
  var group = String(opts.group || '');
  var tabText = String(opts.tab || '按收入预警汇总表');
  var log = [];
  window.__rpa21_warn_ui = {steps:log, done:false, ok:false};
  function note(s){ log.push(String(s)); }
  function sleep(ms){ return new Promise(function(r){ setTimeout(r, ms); }); }
  function txt(el){ return el ? (el.innerText || '').replace(/\s+/g, '').trim() : ''; }
  function visible(el){
    if(!el) return false;
    try{
      var st = window.getComputedStyle(el);
      if(st.display === 'none' || st.visibility === 'hidden') return false;
      if(!el.offsetParent && st.position !== 'fixed') return false;
      var r = el.getBoundingClientRect();
      return r.width > 0 && r.height > 0;
    }catch(e){ return false; }
  }
  function realClick(el){
    if(!el) return false;
    try{ el.scrollIntoView({block:'center'}); }catch(e){}
    var r = el.getBoundingClientRect();
    var o = {bubbles:true, cancelable:true, view:window,
             clientX:r.left + r.width/2, clientY:r.top + r.height/2, button:0};
    try{ el.dispatchEvent(new MouseEvent('mousedown', o)); }catch(e){}
    try{ el.dispatchEvent(new MouseEvent('mouseup', o)); }catch(e){}
    try{ el.dispatchEvent(new MouseEvent('click', o)); }catch(e){}
    return true;
  }
  function firstVisible(sel){
    var nodes = document.querySelectorAll(sel);
    for(var i=0;i<nodes.length;i++){ if(visible(nodes[i])) return nodes[i]; }
    return null;
  }
  function pickGlobal(want, tags){
    var nodes = document.querySelectorAll(tags || 'a, li');
    var best = null;
    for(var i=0;i<nodes.length;i++){
      var el = nodes[i];
      if(!visible(el) || txt(el) !== want) continue;
      var r = el.getBoundingClientRect();
      var area = r.width * r.height;
      if(!best || area < best.area) best = {el:el, area:area};
    }
    return best ? best.el : null;
  }
  var scopeEl = null;
  function inPane(sel, want){
    if(!scopeEl) return null;
    var nodes = scopeEl.querySelectorAll(sel);
    for(var i=0;i<nodes.length;i++){
      if(!visible(nodes[i])) continue;
      if(want === undefined || txt(nodes[i]) === want) return nodes[i];
    }
    return null;
  }
  function click(el, tag){
    if(!el || !visible(el)){ note(tag + ':MISS'); return false; }
    realClick(el);
    note(tag + ':OK');
    return true;
  }
  function finish(ok){ window.__rpa21_warn_ui.ok = !!ok; window.__rpa21_warn_ui.done = true; }

  (async function(){
    try{
      var tabEl = null;
      for(var w=0;w<40 && !tabEl;w++){
        var links = document.querySelectorAll('a');
        for(var t=0;t<links.length;t++){
          if(visible(links[t]) && txt(links[t]) === tabText){ tabEl = links[t]; break; }
        }
        if(!tabEl) await sleep(500);
      }
      if(!click(tabEl, 'tab')){ finish(false); return; }
      await sleep(1200);
      for(var p=0;p<25 && !scopeEl;p++){
        var panes = document.querySelectorAll('.tab-pane.active');
        if(panes.length) scopeEl = panes[0];
        else await sleep(300);
      }
      if(!scopeEl){ note('no_pane'); finish(false); return; }

      var gp = inPane('span.select__placeholder', '请选择规则组');
      var selBox = gp ? gp.closest('.select') : null;
      if(!selBox){ note('no_selBox'); finish(false); return; }
      realClick(selBox);
      await sleep(700);
      if(!firstVisible('.select__menu')){
        realClick(selBox.querySelector('.select__selection') || gp);
        await sleep(900);
      }
      var optEl = null;
      var openMenu = firstVisible('.select__menu');
      if(openMenu){
        var ma = openMenu.querySelectorAll('a');
        for(var m=0;m<ma.length;m++){ if(txt(ma[m]) === group){ optEl = ma[m]; break; } }
      }
      if(!optEl) optEl = pickGlobal(group, 'a, li');
      if(!click(optEl, 'group')){ finish(false); return; }
      await sleep(800);

      var input = inPane('input[placeholder="请选择月"]') || inPane('.date-picker input');
      var box = input ? input.closest('.date-picker') : null;
      if(!box){ note('no_picker'); finish(false); return; }
      realClick(input);
      await sleep(900);
      var dmenu = firstVisible('.dropdown__menu.date-pick');
      if(!dmenu){
        realClick(box.querySelector('.input-wrap') || input);
        await sleep(1000);
        dmenu = firstVisible('.dropdown__menu.date-pick');
      }
      if(!dmenu){ note('no_date_menu'); finish(false); return; }
      var yearLabel = firstVisible('.date-pick__month-panel .date-pick__header-label')
                   || firstVisible('.date-pick__header-label');
      if(txt(yearLabel) !== year){
        if(!click(yearLabel, 'yearHeader')){ finish(false); return; }
        await sleep(800);
        if(!click(pickGlobal(year, 'a, td'), 'pickYear')){ finish(false); return; }
        await sleep(800);
      }
      var monthEl = firstVisible('a[month="' + monthNum + '"]');
      if(!monthEl){
        var cn = ['一','二','三','四','五','六','七','八','九','十','十一','十二'][parseInt(monthNum, 10) - 1];
        if(cn) monthEl = pickGlobal(cn + '月', 'a, td');
      }
      if(!click(monthEl, 'pickMonth')){ finish(false); return; }
      await sleep(600);
      click(firstVisible('.date-pick__footer button') || pickGlobal('确定', 'button, span'), 'confirm');
      await sleep(800);

      var q = inPane('button', '查询') || inPane('span', '查询') || pickGlobal('查询', 'button, span');
      if(!click(q, 'query')){ finish(false); return; }
      await sleep(2500);
      click(inPane('a', '表格展现') || pickGlobal('表格展现', 'a'), 'gridTab');
      await sleep(2000);

      var exportEl = null;
      for(var k=0;k<100;k++){
        exportEl = inPane('button', '导出') || inPane('span', '导出') || pickGlobal('导出', 'button, span');
        if(exportEl) break;
        await sleep(1500);
      }
      if(!click(exportEl, 'export')){ finish(false); return; }
      finish(true);
    }catch(e){
      note('ERR:' + String(e && e.message || e));
      finish(false);
    }
  })();
  return {started:true};
})(arguments[0]);
"""


def _check_warning_json_error(data: bytes) -> str:
    """若接口返回 JSON 业务错误（HTTP 200 但 code != 9000），返回错误信息。"""
    try:
        payload = json.loads(data.decode("utf-8", "ignore"))
    except Exception:
        return ""
    if not isinstance(payload, dict):
        return ""
    code = str(payload.get("code") or "").strip()
    if code and code not in ("0", "9000"):
        msg = payload.get("message") or payload.get("messageBody") or ""
        return "code=%s %s" % (code, str(msg)[:120])
    return ""


def _export_warning_via_api(
    spec: TableSpec,
    user_info: dict[str, Any],
    target: str,
) -> str:
    """直连 POST /keyCustomersWarning/v2/rules/exportSummaryData。"""
    month_compact = spec.start_month.replace("-", "")
    busi = str(
        user_info.get("industryType") or WARNING_BUSINESS_LINE_DEFAULT
    ).strip()
    user_header = build_warning_user_info_header(user_info)
    started = _web().execute_script(
        _JS_WARNING_API_FETCH,
        {
            "path": WARNING_API_PATH,
            "businessLine": busi,
            "userInfoHeader": user_header,
            "body": {
                "groupId": WARNING_GROUP_ID,
                "warningMonth": month_compact,
            },
        },
    )
    slog.info("SC-21 预警简报直连发起：%s", started)
    deadline = time.time() + WARNING_API_TIMEOUT_SEC
    state: dict[str, Any] = {}
    while time.time() < deadline:
        state = _as_obj(
            _web().execute_script("return window.__RPA21WARN_API || null;")
        )
        if state.get("done"):
            break
        time.sleep(POLL_INTERVAL_SEC)
    if not state.get("done"):
        raise TimeoutError("预警简报 API 请求超时")
    if not state.get("ok") or not state.get("b64"):
        raise RuntimeError(
            "预警简报 API 失败：code=%s msg=%s"
            % (state.get("code", ""), state.get("msg", ""))
        )
    raw = base64.b64decode(str(state["b64"]), validate=True)
    err = _check_warning_json_error(raw)
    if err:
        raise RuntimeError("预警简报 API 返回业务错误：%s" % err)
    return _save_validated_table(raw, target, spec.filename)


def _export_warning_via_ui(spec: TableSpec, target: str) -> str:
    """兜底：打开预警简报页，挂载 XHR 拦截器并点击导出。"""
    _open_url("%s%s" % (SERVER_BASE, WARNING_PAGE_PATH))
    time.sleep(2.0)
    _web().execute_script(_JS_WARNING_HOOK_EXPORT)
    year, month = spec.start_month.split("-")[:2]
    _web().execute_script(
        _JS_WARNING_UI_CLICK,
        {
            "year": year,
            "month": month,
            "group": WARNING_RULE_GROUP,
            "tab": WARNING_SUMMARY_TAB,
        },
    )
    deadline = time.time() + WARNING_UI_TIMEOUT_SEC
    status: dict[str, Any] = {}
    while time.time() < deadline:
        status = _as_obj(
            _web().execute_script("return window.__rpa21_warn_ui || null;")
        )
        if status.get("done"):
            break
        time.sleep(1.0)
    if not status.get("ok"):
        steps = status.get("steps") or []
        raise RuntimeError(
            "预警简报界面操作未完成：%s" % " -> ".join(str(x) for x in steps[-8:])
        )
    hook_deadline = time.time() + 45
    while time.time() < hook_deadline:
        hooked = _as_obj(
            _web().execute_script(
                "return {s: window.__rpa21_warn_state, b: window.__rpa21_warn_b64};"
            )
        )
        if hooked.get("s") == "ok" and hooked.get("b"):
            raw = base64.b64decode(str(hooked["b"]), validate=True)
            return _save_validated_table(raw, target, spec.filename)
        if str(hooked.get("s") or "") not in ("", "idle"):
            raise RuntimeError("预警简报 XHR 拦截失败：%s" % hooked.get("s"))
        time.sleep(0.5)
    raise TimeoutError("预警简报 XHR 拦截超时")


def _export_warning(
    spec: TableSpec,
    user_info: dict[str, Any],
    folder: str,
) -> str:
    target = os.path.join(folder, spec.filename)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "SC-21 导出预警简报（直连 API）第 %d/%d 次",
                attempt,
                EXPORT_RETRY_TIMES,
            )
            final = _export_warning_via_api(spec, user_info, target)
            slog.info("SC-21 预警简报直连成功：%s", os.path.basename(final))
            return final
        except Exception as api_exc:  # noqa: BLE001
            slog.warning(
                "SC-21 预警简报直连第 %d/%d 次失败，尝试界面兜底：%s",
                attempt,
                EXPORT_RETRY_TIMES,
                api_exc,
            )
            try:
                final = _export_warning_via_ui(spec, target)
                slog.info("SC-21 预警简报界面兜底成功：%s", os.path.basename(final))
                return final
            except Exception as ui_exc:  # noqa: BLE001
                last_exc = RuntimeError(
                    "直连失败(%s)；界面兜底失败(%s)" % (api_exc, ui_exc)
                )
                slog.warning(
                    "SC-21 预警简报第 %d/%d 次均失败：%s",
                    attempt,
                    EXPORT_RETRY_TIMES,
                    last_exc,
                )
                if attempt < EXPORT_RETRY_TIMES:
                    time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "SC-21 预警简报连续 %d 次导出失败：%s" % (EXPORT_RETRY_TIMES, last_exc)
    )


# ================= 批量导出入口 =================


def export_tables(
    data_date: str,
    folder: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    """导出指定报告月的全部缺失表（非 1 月 22 张，1 月 13 张）。"""
    os.makedirs(folder, exist_ok=True)
    missing = missing_tables(folder, data_date)
    if not missing:
        slog.info("SC-21 全部月报已齐，跳过下载：%s", folder)
        return resolved_table_paths(folder, data_date)


def export_weekly_tables(
    data_date: str,
    folder: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    """导出指定统计日期的 8 张周报。"""
    os.makedirs(folder, exist_ok=True)
    missing = weekly_missing_tables(folder, data_date)
    if not missing:
        slog.info("SC-21 周报 8 张表已齐，跳过下载：%s", folder)
        return weekly_resolved_table_paths(folder, data_date)

    info = user_info if isinstance(user_info, dict) else read_user_info()
    if not user_info_complete(info):
        raise RuntimeError("CRM 未登录或 USER_INFO 不完整，无法导出：%s" % (info,))

    total = len(build_weekly_table_specs(data_date))
    slog.info(
        "SC-21 周报开始导出 data_date=%s 待导出=%d/%d",
        data_date,
        len(missing),
        total,
    )

    errors: list[str] = []
    for spec in missing:
        if existing_valid_table(folder, spec):
            continue
        try:
            _export_one_finereport(spec, info, folder)
        except Exception as exc:  # noqa: BLE001
            slog.error(
                "SC-21 周报导出失败 [%d] %s：%s", spec.index, spec.filename, exc
            )
            errors.append("%s: %s" % (spec.filename, exc))

    still_missing = weekly_missing_tables(folder, data_date)
    if still_missing:
        names = "、".join(item.filename for item in still_missing)
        detail = "；".join(errors[:5])
        raise RuntimeError(
            "SC-21 周报仍有 %d/%d 张表未导出成功：%s%s"
            % (
                len(still_missing),
                total,
                names,
                ("（%s）" % detail) if detail else "",
            )
        )
    return weekly_resolved_table_paths(folder, data_date)

    info = user_info if isinstance(user_info, dict) else read_user_info()
    if not user_info_complete(info):
        raise RuntimeError("CRM 未登录或 USER_INFO 不完整，无法导出：%s" % (info,))

    total = len(build_table_specs(data_date))
    slog.info(
        "SC-21 开始导出 data_date=%s 待导出=%d/%d",
        data_date,
        len(missing),
        total,
    )

    errors: list[str] = []
    for spec in missing:
        if existing_valid_table(folder, spec):
            continue
        try:
            if spec.kind == "warning":
                _export_warning(spec, info, folder)
            else:
                _export_one_finereport(spec, info, folder)
        except Exception as exc:  # noqa: BLE001
            slog.error("SC-21 导出失败 [%d] %s：%s", spec.index, spec.filename, exc)
            errors.append("%s: %s" % (spec.filename, exc))

    still_missing = missing_tables(folder, data_date)
    if still_missing:
        names = "、".join(item.filename for item in still_missing)
        detail = "；".join(errors[:5])
        raise RuntimeError(
            "SC-21 仍有 %d/%d 张表未导出成功：%s%s"
            % (
                len(still_missing),
                total,
                names,
                ("（%s）" % detail) if detail else "",
            )
        )
    return resolved_table_paths(folder, data_date)


def export_weekly_tables(
    data_date: str,
    folder: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    """导出指定统计日期的 8 张周报。"""
    os.makedirs(folder, exist_ok=True)
    missing = weekly_missing_tables(folder, data_date)
    if not missing:
        slog.info("SC-21 周报 8 张表已齐，跳过下载：%s", folder)
        return weekly_resolved_table_paths(folder, data_date)

    info = user_info if isinstance(user_info, dict) else read_user_info()
    if not user_info_complete(info):
        raise RuntimeError("CRM 未登录或 USER_INFO 不完整，无法导出：%s" % (info,))

    total = len(build_weekly_table_specs(data_date))
    slog.info(
        "SC-21 周报开始导出 data_date=%s 待导出=%d/%d",
        data_date,
        len(missing),
        total,
    )

    errors: list[str] = []
    for spec in missing:
        if existing_valid_table(folder, spec):
            continue
        try:
            _export_one_finereport(spec, info, folder)
        except Exception as exc:  # noqa: BLE001
            slog.error(
                "SC-21 周报导出失败 [%d] %s：%s", spec.index, spec.filename, exc
            )
            errors.append("%s: %s" % (spec.filename, exc))

    still_missing = weekly_missing_tables(folder, data_date)
    if still_missing:
        names = "、".join(item.filename for item in still_missing)
        detail = "；".join(errors[:5])
        raise RuntimeError(
            "SC-21 周报仍有 %d/%d 张表未导出成功：%s%s"
            % (
                len(still_missing),
                total,
                names,
                ("（%s）" % detail) if detail else "",
            )
        )
    return weekly_resolved_table_paths(folder, data_date)
