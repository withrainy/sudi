# -*- coding: utf-8 -*-
"""GN-38 资费管理平台报表取数：portal 菜单 → RPT 报表页 → 查询/导出。

一切请求都在浏览器当前页面内发起（portal 同源 / 报表页同源），复用
``platforms.xinyidai.download.page_request``（自动带 Cookie、免证书）。
"""
from __future__ import annotations

import base64
import json
import os
import time
from typing import Any
from urllib.parse import quote

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.ems_postage.const import (
    PORTAL_BASE,
    PORTAL_MENU_URL,
    REPORT_BASE,
    REPORT_HOST,
)
from sudi_rpa.platforms.xinyidai.download import page_request, save_file
from sudi_rpa.scenarios.gn_38._const import (
    EXPORT_RETRY_TIMES,
    EXPORT_TIMEOUT_SEC,
    FORMAT_TYPE_GE,
    MODE_LABELS,
    MODE_MENU_IDS,
    MODE_ORDER,
    ORG_DISPLAY_VALUE,
    ORG_HIDDEN_VALUE,
    PAGE_READY_TIMEOUT_SEC,
    POLL_INTERVAL_SEC,
    QUERY_TIMEOUT_SEC,
    RETRY_PAUSE_SEC,
    RPT_EXPORT_PATH,
    RPT_HEADER_PATH,
    RPT_QUERY_PATH,
    RPT_SEARCH_PATH,
    TABLE_SPECS,
    TableSpec,
    product_hidden_value,
)
from sudi_rpa.scenarios.gn_38._disk import (
    raw_path,
    report_day_bounds_param,
    report_month_param,
    validate_table_xlsx,
)

_AJAX_HEADERS = {"X-Requested-With": "XMLHttpRequest"}


def _web():
    from packages.webdriver import webClient

    return webClient


def _as_obj(value: Any) -> dict[str, Any]:
    if isinstance(value, dict):
        return value
    if isinstance(value, str) and value.strip():
        try:
            data = json.loads(value)
        except Exception:  # noqa: BLE001
            return {}
        return data if isinstance(data, dict) else {}
    return {}


def _decode_b64_text(value: Any) -> str:
    if not isinstance(value, str) or not value:
        return ""
    try:
        return base64.b64decode(value).decode("utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        return ""


def _remove_quietly(path: str) -> None:
    for candidate in (path, path + ".part", path + ".part.xlsx"):
        if candidate and os.path.isfile(candidate):
            try:
                os.remove(candidate)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# 页面状态 / 导航
# ---------------------------------------------------------------------------

JS_PAGE_STATE = r"""
return (function () {
  try {
    var body = (document.body ? (document.body.innerText || '') : '')
      .replace(/\s+/g, ' ').trim();
    var rpt = document.getElementById('rptId');
    return JSON.stringify({
      ok: true,
      url: String(location.href || ''),
      host: String(location.host || ''),
      title: String(document.title || ''),
      ready: String(document.readyState || ''),
      has_login: !!document.getElementById('username'),
      has_portal_form: !!document.getElementById('formId'),
      has_report: !!(document.getElementById('conditionCol')
                     && document.getElementById('rptId')),
      rptId: rpt ? String(rpt.value || '') : '',
      body_head: body.slice(0, 120)
    });
  } catch (e) {
    return JSON.stringify({ok: false, err: String(e && e.message || e)});
  }
})();
"""


def _page_state() -> dict[str, Any]:
    try:
        return _as_obj(_web().execute_script(JS_PAGE_STATE))
    except Exception:  # noqa: BLE001
        return {}


def _wait_state(predicate, timeout: float, desc: str) -> dict[str, Any]:
    deadline = time.time() + max(float(timeout), 1.0)
    last: dict[str, Any] = {}
    while True:
        last = _page_state()
        if last.get("has_login"):
            raise LoginError(
                "寄递资费平台登录会话已失效（当前为登录页）：%s"
                % last.get("url", "")
            )
        if last.get("ok") and predicate(last):
            return last
        if time.time() >= deadline:
            raise TimeoutError(
                "GN-38 等待%s超时（已等待 %.0fs）：%s"
                % (desc, timeout, str(last)[:500])
            )
        time.sleep(POLL_INTERVAL_SEC)


def _wait_portal_ready(timeout: float = 60) -> dict[str, Any]:
    return _wait_state(
        lambda s: bool(s.get("has_portal_form"))
        and "multAnalysis" in str(s.get("url") or "")
        and str(s.get("ready") or "") == "complete",
        timeout,
        "portal 菜单页",
    )


def _wait_report_ready(
    timeout: float = PAGE_READY_TIMEOUT_SEC,
) -> dict[str, Any]:
    return _wait_state(
        lambda s: bool(s.get("has_report"))
        and str(s.get("ready") or "") == "complete"
        and (
            REPORT_HOST in str(s.get("host") or "")
            or "/rptweb/" in str(s.get("url") or "")
        ),
        timeout,
        "报表页",
    )


def ensure_portal_page() -> dict[str, Any]:
    state = _page_state()
    url = str(state.get("url") or "")
    if state.get("has_portal_form") and "multAnalysis" in url:
        return state
    slog.info("GN-38 打开边际贡献查询菜单页：%s", PORTAL_MENU_URL)
    _web().open(PORTAL_MENU_URL)
    return _wait_portal_ready()


def fetch_postage_report(menu_id: int) -> dict[str, Any]:
    """调用 portal 菜单接口，拿报表地址与用户参数。"""
    url = "%s/ems-postage-app/menu/addPostageRecord/%d" % (
        PORTAL_BASE,
        int(menu_id),
    )
    b64 = page_request(
        method="GET",
        path=url,
        headers=_AJAX_HEADERS,
        fetch_timeout=90,
    )
    text = _decode_b64_text(b64)
    try:
        obj = json.loads(text)
    except Exception as exc:  # noqa: BLE001
        if "请输入用户名" in text or "login" in text.lower()[:2000]:
            raise LoginError("寄递资费平台登录会话已失效") from exc
        raise RuntimeError(
            "GN-38 portal 菜单接口返回非 JSON：%s"
            % text[:300].replace("\n", " ")
        ) from exc
    if not isinstance(obj, dict) or not obj.get("success"):
        raise RuntimeError(
            "GN-38 portal 菜单接口返回失败：%s" % str(obj)[:400]
        )
    report = obj.get("postageReport") or {}
    report_url = str(report.get("reportUrl") or "").strip()
    if not report_url:
        raise RuntimeError("GN-38 portal 菜单接口缺少 reportUrl：%s" % str(obj)[:400])
    param = obj.get("param") or {}
    return {
        "report_url": report_url,
        "item_code": str(obj.get("itemCode") or "").strip(),
        "user_id": str(param.get("userId") or "").strip(),
        "org_code": str(param.get("orgCode") or "").strip(),
        "report_name": str(report.get("reportName") or "").strip(),
        "menu_id": int(menu_id),
    }


JS_SUBMIT_REPORT_FORM = r"""
return (function () {
  try {
    var cfg = __CFG__;
    var form = document.createElement('form');
    form.method = 'POST';
    form.action = cfg.url;
    form.target = '_self';
    form.style.display = 'none';
    function add(name, value) {
      var input = document.createElement('input');
      input.type = 'hidden';
      input.name = name;
      input.value = value;
      form.appendChild(input);
    }
    add('itemCode', cfg.item_code);
    add('alos_userId', cfg.user_id);
    add('alos_orgCode', cfg.org_code);
    add('client', '3');
    document.body.appendChild(form);
    form.submit();
    return JSON.stringify({ok: true});
  } catch (e) {
    return JSON.stringify({ok: false, err: String(e && e.message || e)});
  }
})();
"""


def open_report_page(mode: str) -> dict[str, Any]:
    """打开指定数据来源（事后/事中）的 新量收-普通查询 报表页。"""
    menu_id = MODE_MENU_IDS.get(mode)
    if menu_id is None:
        raise ValueError("GN-38 未知数据来源：%r" % (mode,))
    ensure_portal_page()
    info = fetch_postage_report(menu_id)
    report_url = info["report_url"]
    if report_url.startswith("/"):
        report_url = PORTAL_BASE + report_url
    cfg = {
        "url": report_url,
        "item_code": info["item_code"],
        "user_id": info["user_id"],
        "org_code": info["org_code"],
    }
    script = JS_SUBMIT_REPORT_FORM.replace(
        "__CFG__", json.dumps(cfg, ensure_ascii=False)
    )
    result = _as_obj(_web().execute_script(script))
    if not result.get("ok"):
        raise RuntimeError(
            "GN-38 提交报表表单失败：%s" % result.get("err")
        )
    state = _wait_report_ready()
    slog.info(
        "GN-38 已进入报表页 mode=%s report=%s url=%s",
        mode,
        info.get("report_name") or "",
        state.get("url", ""),
    )
    info["state"] = state
    return info


# ---------------------------------------------------------------------------
# 查询条件 / 查询 / 导出
# ---------------------------------------------------------------------------

JS_PREPARE_PAYLOAD = r"""
return (function () {
  try {
    var cfg = __CFG__;
    function setVal(id, value) {
      var el = document.getElementById(id);
      if (el) el.value = value;
    }
    setVal('hid_clctOrgCode', cfg.org_hidden);
    setVal('clctOrgCodeId', cfg.org_display);
    setVal('hid_productCode', cfg.product_hidden);
    setVal('productCodeId', cfg.product_display);
    if (cfg.month) {
      setVal('monthCode_start', cfg.month);
      setVal('monthCode_end', cfg.month);
    }
    if (cfg.day_start) {
      setVal('dayCode_start', cfg.day_start);
      setVal('dayCode_end', cfg.day_end);
    }
    var ft = document.getElementById('formatType');
    if (ft) ft.value = cfg.format_type || '##';

    var dims = document.querySelectorAll('input[name="rptDim"]');
    for (var i = 0; i < dims.length; i++) {
      if (dims[i].value === 'orgName' || dims[i].value === 'productName') {
        dims[i].checked = true;
      }
    }

    function isArr(v) {
      return Object.prototype.toString.call(v) === '[object Array]';
    }
    function empty(v) {
      return v === null || v === undefined || v === ''
        || (isArr(v) && v.length === 0);
    }
    var conditionCol = document.getElementById('conditionCol');
    var condition = conditionCol ? eval('(' + conditionCol.value + ')') : [];
    var initCondition = document.getElementById('initCondition');
    var initJson = initCondition ? eval('(' + initCondition.value + ')') : [];
    var param = {};
    if (isArr(initJson)) {
      for (var a = 0; a < initJson.length; a++) {
        param[initJson[a].paramName] = initJson[a].paramValue;
      }
    }
    for (var j = 0; j < condition.length; j++) {
      var c = condition[j];
      var field = c.aliasField;
      var t = String(c.conditionType);
      if (t === '4' || t === '6' || t === '9') {
        var es = document.getElementById(field + '_start');
        var ee = document.getElementById(field + '_end');
        param[field + '_start'] = es ? es.value : '';
        param[field + '_end'] = ee ? ee.value : '';
      } else if (t === '5') {
        var eh = document.getElementById('hid_' + field);
        param['hid_' + field] = eh ? eh.value : '';
      } else if (t === '7') {
        var em = document.getElementById(field);
        var fv = em ? em.value : '';
        if (!empty(fv)) param[field] = fv;
      } else {
        var e0 = document.getElementById(field);
        param[field] = e0 ? e0.value : '';
      }
    }
    var idx = [];
    var idxEls = document.querySelectorAll('input[name="rptIdx"]:checked');
    for (var b = 0; b < idxEls.length; b++) idx.push(idxEls[b].value);
    var dimList = [];
    var dimEls = document.querySelectorAll('input[name="rptDim"]:checked');
    for (var k = 0; k < dimEls.length; k++) dimList.push(dimEls[k].value);
    var rptIdEl = document.getElementById('rptId');
    var rptId = rptIdEl ? rptIdEl.value : '';
    param.rptIdx = idx.join(',');
    param.rptDim = dimList.join(',');
    param.rptId = rptId;
    var dynamicFormate = ft ? ft.value : '##';
    return JSON.stringify({
      ok: true,
      rptId: rptId,
      param: param,
      dynamicFormate: dynamicFormate,
      formatType: dynamicFormate,
      orgHidden: (document.getElementById('hid_clctOrgCode') || {}).value || '',
      productHidden: (document.getElementById('hid_productCode') || {}).value || '',
      url: String(location.href || '')
    });
  } catch (e) {
    return JSON.stringify({ok: false, err: String(e && e.message || e)});
  }
})();
"""


def prepare_payload(
    mode: str,
    data_date: str,
    spec: TableSpec,
    codes,
    *,
    product_display: str = "",
) -> dict[str, Any]:
    """设置页面查询条件并生成与页面 analysisQuery 一致的请求参数。"""
    cfg: dict[str, Any] = {
        "org_hidden": ORG_HIDDEN_VALUE,
        "org_display": ORG_DISPLAY_VALUE,
        "product_hidden": product_hidden_value(spec, codes),
        "product_display": product_display or spec.display_name,
        "format_type": FORMAT_TYPE_GE,
    }
    if mode == "post":
        cfg["month"] = report_month_param(data_date)
    else:
        start, end = report_day_bounds_param(data_date)
        cfg["day_start"] = start
        cfg["day_end"] = end
    script = JS_PREPARE_PAYLOAD.replace(
        "__CFG__", json.dumps(cfg, ensure_ascii=False)
    )
    result = _as_obj(_web().execute_script(script))
    if not result.get("ok"):
        raise RuntimeError(
            "GN-38 设置查询条件失败：%s" % result.get("err")
        )
    return result


def query_has_data(data: Any) -> bool:
    if not isinstance(data, dict):
        return False
    status = str(data.get("status") or "").strip()
    if status == "0":
        return False
    try:
        total = int(data.get("total") or 0)
    except (TypeError, ValueError):
        total = 0
    rows = data.get("rows") or []
    return total > 0 or bool(rows)


def query_report(
    payload: dict[str, Any], *, timeout: float = QUERY_TIMEOUT_SEC
) -> dict[str, Any]:
    """按页面 analysisQuery 流程先重置表头，再查询数据。"""
    rpt_id = str(payload.get("rptId") or "").strip()
    param = payload.get("param") or {}
    dynamic_formate = str(
        payload.get("dynamicFormate") or FORMAT_TYPE_GE
    )
    header_form = {
        "rptId": rpt_id,
        "rptIdx": param.get("rptIdx", ""),
        "rptDim": param.get("rptDim", ""),
        "dynamicFormate": dynamic_formate,
    }
    page_request(
        method="POST",
        path=REPORT_BASE + RPT_HEADER_PATH,
        form=header_form,
        headers=_AJAX_HEADERS,
        fetch_timeout=120,
    )
    body = dict(param)
    body.setdefault("page", "1")
    body.setdefault("rows", "500")
    b64 = page_request(
        method="POST",
        path=REPORT_BASE + RPT_QUERY_PATH,
        form=body,
        headers=_AJAX_HEADERS,
        fetch_timeout=timeout,
    )
    text = _decode_b64_text(b64)
    try:
        data = json.loads(text)
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(
            "GN-38 查询返回非 JSON：%s"
            % text[:300].replace("\n", " ")
        ) from exc
    if not isinstance(data, dict):
        raise RuntimeError("GN-38 查询返回结构异常：%s" % str(data)[:300])
    return data


def search_products(
    terms,
    rpt_id: str,
    *,
    attempts: int = EXPORT_RETRY_TIMES,
) -> tuple[list[str], list[str]]:
    """按搜索关键字取所有匹配的产品编码（剔除数据表）。"""
    ids: list[str] = []
    names: list[str] = []
    seen: set[str] = set()
    rpt = str(rpt_id or "").strip()
    for term in terms or ():
        text = str(term or "").strip()
        if not text:
            continue
        encoded = quote(quote(text, safe=""), safe="")
        path = REPORT_BASE + RPT_SEARCH_PATH.format(
            rpt_id=rpt, term=encoded
        )
        arr: Any = None
        last_exc: Exception | None = None
        for attempt in range(1, max(1, int(attempts)) + 1):
            try:
                b64 = page_request(
                    method="POST",
                    path=path,
                    form={},
                    headers=_AJAX_HEADERS,
                    fetch_timeout=120,
                )
                raw = _decode_b64_text(b64).strip()
                arr = json.loads(raw) if raw else []
                last_exc = None
                break
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                slog.warning(
                    "GN-38 产品搜索失败 term=%s attempt=%d/%d：%s",
                    text,
                    attempt,
                    attempts,
                    exc,
                )
                if attempt < attempts:
                    time.sleep(RETRY_PAUSE_SEC)
        if last_exc is not None:
            raise RuntimeError(
                "GN-38 产品搜索失败 term=%s：%s" % (text, last_exc)
            )
        if isinstance(arr, dict):
            arr = arr.get("rows") or arr.get("data") or []
        if not isinstance(arr, list):
            arr = []
        matched = 0
        for item in arr:
            if not isinstance(item, dict):
                continue
            code = str(item.get("id") or "").strip()
            if not code or code in seen:
                continue
            seen.add(code)
            ids.append(code)
            name = str(item.get("name") or "").strip()
            if name:
                names.append(name)
            matched += 1
        slog.info(
            "GN-38 产品搜索 term=%s 匹配=%d 个", text, matched
        )
    if not ids:
        raise RuntimeError(
            "GN-38 剔除数据产品搜索未匹配到任何产品：%s"
            % "、".join(str(t) for t in (terms or ()))
        )
    return ids, names


def download_table(
    dest: str,
    payload: dict[str, Any],
    *,
    timeout: float = EXPORT_TIMEOUT_SEC,
) -> str:
    """POST downLoadExcel，校验后落盘。"""
    param = dict(payload.get("param") or {})
    b64 = page_request(
        method="POST",
        path=REPORT_BASE + RPT_EXPORT_PATH,
        form=param,
        headers={},
        fetch_timeout=timeout,
    )
    staged = dest + ".part.xlsx"
    _remove_quietly(dest)
    try:
        save_file(staged, b64)
        reasons = validate_table_xlsx(staged)
        if reasons:
            raise RuntimeError(
                "GN-38 导出校验失败：%s（%s）"
                % (os.path.basename(dest), "；".join(reasons))
            )
        os.replace(staged, dest)
    except Exception:
        _remove_quietly(dest)
        _remove_quietly(staged)
        raise
    slog.info("GN-38 已落盘：%s", dest)
    return dest


def _export_one(
    mode: str,
    data_date: str,
    folder: str,
    spec: TableSpec,
    codes,
    *,
    pre_payload: dict[str, Any] | None = None,
    product_display: str = "",
) -> str:
    dest = raw_path(folder, mode, spec, data_date)
    if validate_table_xlsx(dest) == []:
        slog.info("GN-38 表%d 已存在且有效，跳过：%s", spec.index, dest)
        return dest
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            if attempt == 1 and pre_payload is not None:
                payload = pre_payload
            else:
                payload = prepare_payload(
                    mode,
                    data_date,
                    spec,
                    codes,
                    product_display=product_display,
                )
                data = query_report(payload)
                if not query_has_data(data):
                    raise RuntimeError(
                        "未查询到数据（%s）"
                        % (data.get("msg") or data.get("status") or "")
                    )
            slog.info(
                "GN-38 导出 mode=%s 表%d %s 第 %d/%d 次",
                mode,
                spec.index,
                spec.label,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            return download_table(dest, payload)
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            _remove_quietly(dest)
            slog.warning(
                "GN-38 导出 mode=%s 表%d 第 %d/%d 次失败：%s",
                mode,
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-38 表%d（%s）连续 %d 次下载失败：%s"
        % (spec.index, spec.label, EXPORT_RETRY_TIMES, last_exc)
    )


def _probe_mode(
    mode: str, data_date: str
) -> tuple[dict[str, Any], bool, dict[str, Any]]:
    """打开数据来源并查询表1，判断是否有数据。返回 (payload, has_data, data)。"""
    open_report_page(mode)
    probe = TABLE_SPECS[0]
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            payload = prepare_payload(
                mode, data_date, probe, probe.product_codes
            )
            data = query_report(payload)
            return payload, query_has_data(data), data
        except LoginError:
            raise
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            slog.warning(
                "GN-38 %s 探查询第 %d/%d 次失败：%s",
                MODE_LABELS.get(mode, mode),
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-38 %s 查询失败：%s" % (MODE_LABELS.get(mode, mode), last_exc)
    )


def download_tables(
    data_date: str, folder: str
) -> tuple[str, list[str]]:
    """优先事后；事后查询不到数据则自动切换到事中。

    Returns:
        ``(mode, paths)``，mode 为 ``post`` 或 ``mid``。
    """
    chosen_mode = ""
    probe_payload: dict[str, Any] = {}
    rpt_id = ""
    last_data: dict[str, Any] = {}
    last_exc: Exception | None = None
    for mode in MODE_ORDER:
        try:
            payload, has_data, data = _probe_mode(mode, data_date)
        except LoginError:
            raise
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            slog.warning(
                "GN-38 %s 探查询失败，尝试下一数据来源：%s",
                MODE_LABELS.get(mode, mode),
                exc,
            )
            continue
        last_data = data
        if not has_data:
            slog.info(
                "GN-38 %s 未查询到数据，跳过：%s",
                MODE_LABELS.get(mode, mode),
                data.get("msg") or data.get("status") or "",
            )
            continue
        chosen_mode = mode
        probe_payload = payload
        rpt_id = str(payload.get("rptId") or "").strip()
        break
    if not chosen_mode:
        raise RuntimeError(
            "GN-38 事后/事中均未查询到数据：%s"
            % (
                last_data.get("msg")
                or last_data.get("status")
                or last_exc
                or ""
            )
        )

    slog.info(
        "GN-38 选用数据来源=%s 开始导出四张原始表",
        MODE_LABELS.get(chosen_mode, chosen_mode),
    )
    os.makedirs(folder, exist_ok=True)
    paths: list[str] = []
    for index, spec in enumerate(TABLE_SPECS):
        display = spec.display_name
        if spec.search_terms:
            codes, names = search_products(spec.search_terms, rpt_id)
            if names:
                display = ",".join(names)
        else:
            codes = spec.product_codes
        paths.append(
            _export_one(
                chosen_mode,
                data_date,
                folder,
                spec,
                codes,
                pre_payload=probe_payload if index == 0 else None,
                product_display=display,
            )
        )
    return chosen_mode, paths
