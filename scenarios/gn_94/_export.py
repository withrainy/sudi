# -*- coding: utf-8 -*-
"""GN-94 CRM FineReport 报表：读取 USER_INFO 拼 URL、逐省导出原始 xlsx。"""
from __future__ import annotations

import base64
import html
import json
import os
import re
import time
from typing import Any
from urllib.parse import parse_qs, urlencode, urlparse

from sudi_rpa import logger as slog
from sudi_rpa.platforms.crm.const import SERVER_BASE
from sudi_rpa.platforms.crm.login import (
    read_user_info,
    user_info_complete,
)
from sudi_rpa.scenarios.gn_94._const import (
    DETAIL_VIEWLET_ENCODED,
    EXPORT_FLAG,
    EXPORT_RETRY_TIMES,
    EXPORT_ROW_COUNT,
    EXPORT_TIMEOUT_SEC,
    IND_1ST_CATE_ID,
    MAIN_REPORTLET,
    MAIN_TOP_1,
    PAGE_LOAD_TIMEOUT_SEC,
    POLL_INTERVAL_SEC,
    PRD_1ST_CATE_ID,
    PRD_2ND_CATE_ID,
    PRD_3RD_CATE_ID,
    PRD_4TH_CATE_ID,
    PROVINCE_COUNT,
    PROVINCE_LIST,
    PROV_ORG_RANGE,
    REPORT_PATH,
    RETRY_PAUSE_SEC,
    SPEC_TYPE_ID,
    STATISTICAL_UNIT_1,
    STATISTICAL_UNIT_2,
    STOCK_INCREASE,
    TEXTEDITOR0_C_VALUE,
    TOP_FACTOR,
    TOTAL_LEVEL,
    TOTAL_TYPE,
    WITH_THEN_LOWER,
)
from sudi_rpa.scenarios.gn_94._disk import (
    is_valid_province_xlsx,
    missing_provinces,
    province_path,
    report_query_period,
)

_DETAIL_PATH_MARKER = "004_ST_CMS_FBIS_TR_CUST_DTL_ANALY_M_1.cpt"

_JS_MAIN_READY = r"""
return (function(){
  try{
    var spans = document.querySelectorAll('span.linkspan');
    var names = __PROVINCE_NAMES__;
    for(var i=0;i<spans.length;i++){
      var oc = spans[i].getAttribute('onclick') || '';
      if(oc.indexOf('__DETAIL_MARKER__') !== -1) return 'YES';
      var txt = String(spans[i].innerText || spans[i].textContent || '')
        .replace(/\s+/g, '');
      if(txt && names.indexOf(txt) !== -1) return 'YES';
    }
    return 'NO';
  }catch(e){
    return 'ERR:' + String(e && e.message || e);
  }
})();
"""
_JS_MAIN_READY = _JS_MAIN_READY.replace(
    "__DETAIL_MARKER__", _DETAIL_PATH_MARKER
).replace(
    "__PROVINCE_NAMES__",
    json.dumps([name for _code, name in PROVINCE_LIST], ensure_ascii=False),
)

_JS_GET_PAGE_HTML = (
    "return document.documentElement ? document.documentElement.outerHTML : '';"
)

_JS_PAGE_STATE = r"""
return (function(provinceCode, provinceName){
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
    var provinceOk = true;
    try{
      var bodyText = document.body ? String(document.body.innerText || '') : '';
      if(provinceName){
        provinceOk = bodyText.indexOf(provinceName) !== -1;
      }else if(provinceCode){
        provinceOk = String(location.href || '').indexOf(
          'PROV_ID_1_1=' + provinceCode) !== -1;
      }
    }catch(e){}
    return JSON.stringify({
      url: String(location.href || ''),
      title: String(document.title || ''),
      sid: String(sid || ''),
      content: content,
      provinceOk: provinceOk
    });
  }catch(e){
    return JSON.stringify({error: String(e && e.message || e)});
  }
})(arguments[0], arguments[1]);
"""

_JS_EXPORT = r"""
(function(){
  try{
    window.__RPA94DL = null;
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
      window.__RPA94DL = {state:'error', msg:'拿不到报表 sessionID'};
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
          window.__RPA94DL = {
            state:'error',
            msg:'导出返回非 xlsx（bytes=' + u8.length + '）：' + preview,
            sid: sid
          };
          return;
        }
        window.__RPA94DL = {
          state:'done',
          b64: toB64(u8),
          sid: sid,
          bytes: u8.length
        };
      }catch(e){
        window.__RPA94DL = {
          state:'error',
          msg: String(e && e.message || e),
          sid: sid
        };
      }
    })();
    return 'started';
  }catch(e){
    window.__RPA94DL = {state:'error', msg:String(e && e.message || e)};
    return 'error';
  }
})()
"""

_JS_POLL_EXPORT = r"""
return (window.__RPA94DL && typeof window.__RPA94DL === 'object')
  ? JSON.stringify(window.__RPA94DL)
  : (window.__RPA94DL || null);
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


def _strip_tags(fragment: str) -> str:
    text = re.sub(r"<[^>]+>", " ", fragment or "")
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def _page_params_from_html(page_html: str) -> dict[str, str]:
    """从录制/实时页面里兜底提取主表查询条件与登录身份参数。

    新页面保存后可能不再保留 span 的 onclick，需从控件值和 canonical URL
    还原当前查询条件（日期、TOP_1/TOP_2）与身份参数。
    """
    params: dict[str, str] = {}
    text = page_html or ""
    widget_keys = (
        "STATIS_DATE_START_1",
        "STATIS_DATE_END_1",
        "CONT_DATE_START_1",
        "CONT_DATE_END_1",
        "TOP_1",
        "TOP_2",
    )
    for key in widget_keys:
        match = re.search(
            r"widgetname=" + re.escape(key) + r"\b(.*?)(?=widgetname=|\Z)",
            text,
            re.S | re.I,
        )
        if not match:
            continue
        segment = match.group(1)
        input_match = re.search(r"<input\b[^>]*>", segment, re.I)
        if not input_match:
            continue
        value_match = re.search(
            r"""\bvalue=(?:"([^"]*)"|'([^']*)'|([^\s>]+))""",
            input_match.group(0),
            re.I,
        )
        if not value_match:
            continue
        value = next(
            (g for g in value_match.groups() if g is not None), ""
        )
        value = html.unescape(value).strip()
        if value:
            params[key] = value
    canonical = re.search(
        r"""<link\b[^>]*rel=["']?canonical["']?[^>]*href=["']([^"']+)["']""",
        text,
        re.I,
    )
    if canonical:
        query = parse_qs(
            urlparse(html.unescape(canonical.group(1))).query
        )
        mapping = {
            "staffName": "STAFFNAME",
            "operatorCode": "OPERATORCODE",
            "orgLevel": "ORGLEVEL",
            "serviceCode": "SERVICECODE",
            "crmStaffCode": "CRMSTAFFCODE",
            "orgId": "ORGID",
            "exportFlag": "EXPORTFLAG",
        }
        for source, target in mapping.items():
            values = query.get(source)
            if values:
                params[target] = str(values[0])
                params[source] = str(values[0])
    return params


def _parse_link_para(onclick: str) -> dict[str, Any]:
    onclick = html.unescape(onclick or "")
    match = re.search(
        r'\[\{"data":"(.*?)","name":"[^"]*"\}\]',
        onclick,
        re.S,
    )
    if not match:
        return {}
    try:
        data = json.loads('"' + match.group(1) + '"')
    except Exception:
        return {}
    pos = data.find("FR.doHyperlinkByPost(")
    if pos < 0:
        return {}
    rest = data[pos + len("FR.doHyperlinkByPost("):]
    try:
        obj, _end = json.JSONDecoder().raw_decode(rest)
    except Exception:
        return {}
    para = obj.get("para") if isinstance(obj, dict) else None
    if isinstance(para, dict):
        return dict(para)
    return {}


def parse_province_links(page_html: str) -> list[dict[str, Any]]:
    links: list[dict[str, Any]] = []
    seen: set[str] = set()
    page_params: dict[str, str] | None = None
    for match in re.finditer(
        r"<span\b([^>]*)>(.*?)</span>",
        page_html or "",
        re.S | re.I,
    ):
        attrs, inner = match.group(1), match.group(2)
        onclick_match = re.search(
            r"""onclick=(?:"([^"]*)"|'([^']*)')""",
            attrs,
            re.S | re.I,
        )
        if not onclick_match:
            continue
        raw = (
            onclick_match.group(1)
            if onclick_match.group(1) is not None
            else onclick_match.group(2)
        )
        if _DETAIL_PATH_MARKER not in html.unescape(raw or ""):
            continue
        para = _parse_link_para(raw or "")
        if not para:
            continue
        code = str(para.get("PROV_ID_1_1") or "").strip()
        if not re.fullmatch(r"\d{6}", code) or code in seen:
            continue
        name = _strip_tags(inner)
        if not name:
            continue
        seen.add(code)
        links.append(
            {
                "code": code,
                "name": name,
                "params": para,
            }
        )
    # 新录制页面（SingleFile 保存）不保留 onclick，只能按表格结构识别
    # span.linkspan 内的省名，并从页面控件/URL 还原查询条件与身份参数。
    if len(links) < PROVINCE_COUNT:
        province_by_name = {
            name: code for code, name in PROVINCE_LIST
        }
        for match in re.finditer(
            r"<span\b([^>]*)>(.*?)</span>",
            page_html or "",
            re.S | re.I,
        ):
            attrs, inner = match.group(1), match.group(2)
            if "linkspan" not in attrs:
                continue
            name = _strip_tags(inner)
            code = province_by_name.get(name)
            if not code or code in seen:
                continue
            if page_params is None:
                page_params = _page_params_from_html(page_html)
            seen.add(code)
            links.append(
                {
                    "code": code,
                    "name": name,
                    "params": dict(page_params),
                }
            )
    order = {
        code: index for index, (code, _name) in enumerate(PROVINCE_LIST)
    }
    links.sort(key=lambda link: order.get(link["code"], PROVINCE_COUNT))
    return links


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


def _base_report_params(
    user_info: dict[str, Any],
    data_date: str,
    *,
    top_1: str,
) -> dict[str, str]:
    if not user_info_complete(user_info):
        raise ValueError(
            "CRM USER_INFO 不完整，无法拼报表 URL："
            f"{user_info!r}"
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
        "LEVEL": "1",
        "TOP1": "''",
        "KEY_1": "",
        "KEY_CITY_2": "",
        "IS_STATIS_TIME": " ",
        "STOCK_INCREASE_1": STOCK_INCREASE,
        "IND_1ST_CATE_ID_1": IND_1ST_CATE_ID,
        "IND_2ND_CATE_ID_1": "",
        "IND_3RD_CATE_ID_1": "",
        "TOTAL_LEVEL_1": TOTAL_LEVEL,
        "TOTAL_TYPE_1": TOTAL_TYPE,
        "STATISTICAL_UNIT_1": STATISTICAL_UNIT_1,
        "STATISTICAL_UNIT_2": STATISTICAL_UNIT_2,
        "WITH_THEN_LOWER_1": WITH_THEN_LOWER,
        "PRD_1ST_CATE_ID_1": PRD_1ST_CATE_ID,
        "PRD_2ND_CATE_ID_1": PRD_2ND_CATE_ID,
        "PRD_3RD_CATE_ID_1": PRD_3RD_CATE_ID,
        "PRD_4TH_CATE_ID_1": PRD_4TH_CATE_ID,
        "PRD_5TH_CATE_ID_1": "",
        "PRD_6TH_CATE_ID_1": "",
        "PRD_7TH_CATE_ID_1": "",
        "PRD_8TH_CATE_ID_1": "",
        "SPEC_TYPE_ID_1": SPEC_TYPE_ID,
        "PROV_ID_1": PROV_ORG_RANGE,
        "PROV_ID": "",
        "CITY_ID": "",
        "CITY_ID_1": "",
        "COUNTY_ID": "",
        "COUNTY_ID_1": "",
        "DOT_ORG_ID": "",
        "ORG_CODE_1": "",
        "ARR_RGE_ID_1": "",
        "TEXTEDITOR0_C": TEXTEDITOR0_C_VALUE,
        "TOP_1": str(top_1),
        "TOP_2": str(int(top_1) * TOP_FACTOR),
    }
    params.update(report_query_period(data_date))
    return params


def main_query_params(
    user_info: dict[str, Any], data_date: str
) -> dict[str, str]:
    return _base_report_params(
        user_info, data_date, top_1=MAIN_TOP_1
    )


def detail_query_params(
    user_info: dict[str, Any],
    data_date: str,
    province_code: str,
) -> dict[str, str]:
    params = _base_report_params(
        user_info, data_date, top_1=EXPORT_ROW_COUNT
    )
    params.update(
        {
            "PROV_ID_1_1": str(province_code),
            "CITY_ID_1_1": "",
            "COUNTY_ID_1_1": "",
            "AD_2ND_ORG_ID_1_1": "",
            "AD_3RD_ORG_ID_1_1": "",
            "AD_4TH_ORG_ID_1_1": "",
            "DOT_ORG_ID_1_1": "",
            "IND_1ST_CATE_ID_1_1": IND_1ST_CATE_ID,
            "IND_2ND_CATE_ID_1_1": "",
            "IND_3RD_CATE_ID_1_1": "",
            "CUST_MAST_NAME_1": "",
            "BUSI_REL_CODE_1": "",
            "BUSI_REL_NAME_1": "",
            "CUST_MAST_CODE_1": "",
            "HEADERADDED": "true",
            "ERROR_FORMAT": "html",
            "GZIPPED": "true",
            "COUNTER.FILTERED": "true",
        }
    )
    return params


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


def build_main_url(
    user_info: dict[str, Any], data_date: str
) -> str:
    params = main_query_params(user_info, data_date)
    query = urlencode(_url_params(params))
    return (
        f"{SERVER_BASE}{REPORT_PATH}?reportlet={MAIN_REPORTLET}&"
        f"{query}"
    )


def build_detail_url(params: dict[str, Any]) -> str:
    query = urlencode(_url_params(params))
    return (
        f"{SERVER_BASE}{REPORT_PATH}?viewlet={DETAIL_VIEWLET_ENCODED}&"
        f"{query}"
    )


def _open_url(url: str) -> None:
    wc = _web()
    opener = getattr(wc, "open", None) or getattr(wc, "open_url", None)
    if not opener:
        raise RuntimeError("webClient 没有 open / open_url")
    opener(url)


def _click_query() -> bool:
    try:
        result = str(
            _web().execute_script(_JS_CLICK_QUERY) or ""
        ).strip()
    except Exception as exc:  # noqa: BLE001
        slog.warning("CRM 点击查询失败：%s", exc)
        return False
    return result == "CLICKED"


def _wait_main_links(
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
    expected_query: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    deadline = time.time() + max(float(timeout), 1.0)
    last_err = ""
    clicked = False
    while True:
        try:
            if not clicked:
                clicked = _click_query()
            ready = str(_web().execute_script(_JS_MAIN_READY) or "").strip()
            if ready == "YES":
                page_html = str(
                    _web().execute_script(_JS_GET_PAGE_HTML) or ""
                )
                links = parse_province_links(page_html)
                if links:
                    mismatched: dict[str, tuple[str, str]] = {}
                    if expected_query:
                        page_params = _page_params_from_html(page_html)
                        for key, expected in expected_query.items():
                            if key not in page_params:
                                continue
                            actual = page_params[key]
                            if str(actual) != str(expected):
                                mismatched[key] = (
                                    str(expected),
                                    str(actual),
                                )
                    if not mismatched:
                        return links
                    last_err = "查询条件未生效：%s" % mismatched
            elif ready.startswith("ERR:"):
                last_err = ready
        except Exception as exc:
            last_err = str(exc)
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 主报表未加载出省份链接（已等待 %.0fs）：%s"
                % (timeout, last_err or "未找到省份链接")
            )
        time.sleep(1.0)


def _wait_detail_ready(
    province_code: str = "",
    province_name: str = "",
    timeout: float = PAGE_LOAD_TIMEOUT_SEC,
) -> str:
    deadline = time.time() + max(float(timeout), 1.0)
    last: dict[str, Any] = {}
    clicked = False
    while True:
        try:
            if not clicked:
                clicked = _click_query()
            last = _as_obj(
                _web().execute_script(
                    _JS_PAGE_STATE,
                    province_code or "",
                    province_name or "",
                )
            )
        except Exception as exc:
            last = {"error": str(exc)}
        sid = str(last.get("sid") or "").strip()
        if (
            sid
            and last.get("content")
            and last.get("provinceOk", True)
        ):
            return sid
        if time.time() >= deadline:
            raise TimeoutError(
                "CRM 明细报表未就绪（已等待 %.0fs）：url=%s title=%s "
                "sid=%s content=%s provinceOk=%s"
                % (
                    timeout,
                    last.get("url", ""),
                    last.get("title", ""),
                    sid,
                    last.get("content"),
                    last.get("provinceOk"),
                )
            )
        time.sleep(1.0)


def _poll_export(
    timeout: float = EXPORT_TIMEOUT_SEC,
) -> dict[str, Any]:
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
    dest: str, province_name: str
) -> None:
    _web().execute_script(_JS_EXPORT)
    result = _poll_export()
    if str(result.get("state") or "") != "done":
        raise RuntimeError(
            "CRM 明细导出失败：%s"
            % (result.get("msg") or result)
        )
    try:
        data = base64.b64decode(
            str(result.get("b64") or ""), validate=True
        )
    except Exception as exc:
        raise RuntimeError(
            "CRM 明细导出内容不是有效 Base64：%s" % exc
        ) from exc
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    with open(partial, "wb") as handle:
        handle.write(data)
    if not is_valid_province_xlsx(partial, province_name):
        try:
            os.remove(partial)
        except OSError:
            pass
        raise RuntimeError(
            "CRM 明细导出校验失败：%s（%d 字节）"
            % (os.path.basename(dest), len(data))
        )
    os.replace(partial, dest)


def _province_params_from_link(
    link: dict[str, Any],
    user_info: dict[str, Any],
    data_date: str,
    province_code: str,
) -> dict[str, Any]:
    params = detail_query_params(user_info, data_date, province_code)
    params.update(dict(link.get("params") or {}))
    params["PROV_ID_1_1"] = str(province_code)
    params["TOP_1"] = EXPORT_ROW_COUNT
    params["TOP_2"] = str(int(EXPORT_ROW_COUNT) * TOP_FACTOR)
    params["EXPORTFLAG"] = EXPORT_FLAG
    params["CMD"] = "parameters_d"
    params["__pi__"] = True
    params["ERROR_FORMAT"] = "html"
    params["HEADERADDED"] = "true"
    params["GZIPPED"] = "true"
    params["COUNTER.FILTERED"] = "true"
    return params


def _download_one_province(
    province: dict[str, str],
    link: dict[str, Any],
    user_info: dict[str, Any],
    data_date: str,
) -> str:
    code = province["code"]
    name = province["name"]
    dest = province["path"]
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            params = _province_params_from_link(
                link,
                user_info=user_info,
                data_date=data_date,
                province_code=code,
            )
            url = build_detail_url(params)
            slog.info(
                "GN-94 导出 %s(%s) 第 %d/%d 次",
                name,
                code,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            _open_url(url)
            _wait_detail_ready(code, name)
            export_current_report(dest, name)
            slog.info("GN-94 已落盘省表：%s", dest)
            return dest
        except Exception as exc:
            last_exc = exc
            if os.path.isfile(dest):
                try:
                    os.remove(dest)
                except OSError:
                    pass
            partial = dest + ".part"
            if os.path.isfile(partial):
                try:
                    os.remove(partial)
                except OSError:
                    pass
            slog.warning(
                "GN-94 导出 %s(%s) 第 %d/%d 次失败：%s",
                name,
                code,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-94 省表 %s(%s) 连续 %d 次导出失败：%s"
        % (name, code, EXPORT_RETRY_TIMES, last_exc)
    )


def export_provinces(
    data_date: str,
    folder: str,
    *,
    user_info: dict[str, Any] | None = None,
) -> list[str]:
    os.makedirs(folder, exist_ok=True)
    missing = missing_provinces(folder, data_date)
    if not missing:
        slog.info("GN-94 31 个省明细表已齐，跳过下载：%s", folder)
        return [
            province_path(folder, data_date, index, name)
            for index, (_code, name) in enumerate(PROVINCE_LIST, start=1)
        ]
    info = (
        user_info if isinstance(user_info, dict) else read_user_info()
    )
    if not user_info_complete(info):
        raise RuntimeError(
            "CRM 未登录或 USER_INFO 不完整，无法导出："
            f"{info!r}"
        )
    slog.info(
        "GN-94 打开主报表查询条件 data_date=%s 缺失省表=%d",
        data_date,
        len(missing),
    )
    _open_url(build_main_url(info, data_date))
    links = _wait_main_links(
        expected_query=report_query_period(data_date)
    )
    by_code = {
        str(link.get("code") or ""): link for link in links
    }
    expected_codes = {code for code, _name in PROVINCE_LIST}
    actual_codes = set(by_code.keys())
    if len(links) != PROVINCE_COUNT or actual_codes != expected_codes:
        raise RuntimeError(
            "GN-94 主报表省份链接异常：数量=%d，缺少=%s，多出=%s"
            % (
                len(links),
                sorted(expected_codes - actual_codes),
                sorted(actual_codes - expected_codes),
            )
        )
    for province in missing:
        code = province["code"]
        link = by_code.get(code)
        if not link:
            raise RuntimeError("GN-94 主报表缺少省份链接：%s" % code)
        _download_one_province(
            province,
            link,
            user_info=info,
            data_date=data_date,
        )
    still_missing = missing_provinces(folder, data_date)
    if still_missing:
        raise RuntimeError(
            "GN-94 仍有 %d 个省表未下载成功：%s"
            % (
                len(still_missing),
                "、".join(item["name"] for item in still_missing),
            )
        )
    return [
        province_path(folder, data_date, index, name)
        for index, (_code, name) in enumerate(PROVINCE_LIST, start=1)
    ]
