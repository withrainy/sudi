# -*- coding: utf-8 -*-
"""GN-96-2 寄递资费管理平台取数：报表页触发离线下载 → 离线列表查任务 → 下载。

关键流程（录制 10.3.51.209 触发下载 / 10.2.194.235 离线下载列表）：

1. portal 菜单「边际贡献查询」→ ``addPostageRecord/119`` 获取当前报表地址；
2. 表单提交进入 rptweb 报表页（隐藏域 rptId / userId / itemCode）；
3. ``POST /rptweb/rptTools/showRpt/offLineDownLoad`` 触发离线下载，
   ``aliasRptName`` 即离线任务名（平台再追加 ``_{userId}_{时间戳}.xlsx``）；
4. 打开录制里的离线下载列表 ``/pcsChild/task/list``，按文件名查询；
   状态「已下载」→ 下载 ``/pcsChild/task/download?sid=...``；
   没有可用任务 → 按第 3 步重新触发；
5. 下载后校验 xlsx 的「参数」sheet（机构/产品/起止月份）与关键表头。
"""
from __future__ import annotations

import base64
import json
import os
import re
import time
from dataclasses import dataclass
from html.parser import HTMLParser
from typing import Any
from urllib.parse import urlencode, urlparse

from sudi_rpa import logger as slog
from sudi_rpa.errors import LoginError
from sudi_rpa.platforms.ems_postage.const import (
    PORTAL_BASE,
    PORTAL_MENU_URL,
    REPORT_HOST,
    REPORT_BASE,
)
from sudi_rpa.platforms.xinyidai.download import page_request, save_file
from sudi_rpa.scenarios.gn_96._margin_const import (
    DEFAULT_ITEM_CODE,
    DEFAULT_RPT_ID,
    EXPORT_RETRY_TIMES,
    FORMAT_TYPE,
    HTTP_POLL_INTERVAL_SEC,
    INDUSTRY_CODE,
    INDUSTRY_LABEL,
    MARGIN_EMPTY_FIELDS,
    MARGIN_MENU_ID,
    MARKET_CODE,
    MARKET_LABEL,
    NULL_FIELD,
    OFFLINE_BASE,
    OFFLINE_DOWNLOAD_TIMEOUT_SEC,
    OFFLINE_HOST,
    OFFLINE_MAX_LIST_PAGES,
    OFFLINE_PAGE_TIMEOUT_SEC,
    OFFLINE_POLL_INTERVAL_SEC,
    OFFLINE_REQUEST_TIMEOUT_SEC,
    OFFLINE_STATUS_READY,
    OFFLINE_TASK_DOWNLOAD_PATH,
    OFFLINE_TASK_LIST_PATH,
    OFFLINE_TASK_TIMEOUT_SEC,
    OFFLINE_TRIGGER_PATH,
    ORG_DISPLAY,
    ORG_HIDDEN,
    PORTAL_READY_TIMEOUT_SEC,
    POSTAGE_RECORD_PATH,
    PROJECT_CODE,
    PROJECT_LABEL,
    REPORT_READY_TIMEOUT_SEC,
    RETRY_PAUSE_SEC,
    RPT_DIM_FIELDS,
    RPT_IDX_FIELDS,
    RPT_READY_ORG_CODE,
    MarginTableSpec,
    quote_codes,
)
from sudi_rpa.scenarios.gn_96._margin_disk import (
    missing_tables,
    report_month_param,
    table_alias,
    table_path,
    table_paths,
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


def is_ems_host(url: str) -> bool:
    """当前 URL 是否属于寄递资费管理平台/客户损益服务/报表服务。"""
    try:
        host = (urlparse(str(url or "").strip()).hostname or "").lower()
    except Exception:  # noqa: BLE001
        return False
    return host in (
        "10.4.233.215",  # 统一认证登录
        "10.2.194.235",  # 客户损益服务 portal
        REPORT_HOST,  # 10.3.51.209 rptweb 报表
        "10.3.51.208",  # pcsChild 离线下载
    )


# ---------------------------------------------------------------------------
# 页面状态 / 导航
# ---------------------------------------------------------------------------

JS_PAGE_STATE = r"""
return (function () {
  try {
    function val(id) {
      var el = document.getElementById(id);
      return el ? String(el.value == null ? '' : el.value) : '';
    }
    var body = (document.body ? (document.body.innerText || '') : '')
      .replace(/\s+/g, ' ').trim();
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
      rptId: val('rptId'),
      userId: val('userId'),
      itemCode: val('itemCode'),
      has_offline_form: !!(document.getElementById('form')
                           && document.querySelector('input[name="fileName"]')),
      has_offline_table: !!(document.querySelector('table')
                            && body.indexOf('任务状态') >= 0),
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
                "GN-96-2 等待%s超时（已等待 %.0fs）：%s"
                % (desc, timeout, str(last)[:500])
            )
        time.sleep(HTTP_POLL_INTERVAL_SEC)


def ensure_portal_page(timeout: float = PORTAL_READY_TIMEOUT_SEC) -> dict[str, Any]:
    state = _page_state()
    url = str(state.get("url") or "")
    if state.get("has_portal_form") and "multAnalysis" in url:
        return state
    slog.info("GN-96-2 打开边际贡献查询菜单页：%s", PORTAL_MENU_URL)
    _web().open(PORTAL_MENU_URL)
    return _wait_state(
        lambda s: bool(s.get("has_portal_form"))
        and "multAnalysis" in str(s.get("url") or "")
        and str(s.get("ready") or "") == "complete",
        timeout,
        "portal 菜单页",
    )


def fetch_margin_report(menu_id: int = MARGIN_MENU_ID) -> dict[str, Any]:
    """portal 菜单接口：拿客户明细报表地址与当前登录用户参数。"""
    ensure_portal_page()
    url = PORTAL_BASE + POSTAGE_RECORD_PATH.format(menu_id=int(menu_id))
    b64 = page_request(
        method="POST",
        path=url,
        headers=_AJAX_HEADERS,
        fetch_timeout=OFFLINE_REQUEST_TIMEOUT_SEC,
    )
    text = _decode_b64_text(b64)
    try:
        obj = json.loads(text)
    except Exception as exc:  # noqa: BLE001
        if "请输入用户名" in text or "/login" in text.lower()[:2000]:
            raise LoginError("寄递资费平台登录会话已失效") from exc
        raise RuntimeError(
            "GN-96-2 portal 菜单接口返回非 JSON：%s"
            % text[:300].replace("\n", " ")
        ) from exc
    if not isinstance(obj, dict) or not obj.get("success"):
        raise RuntimeError(
            "GN-96-2 portal 菜单接口返回失败：%s" % str(obj)[:400]
        )
    report = obj.get("postageReport") or {}
    report_url = str(report.get("reportUrl") or "").strip()
    if not report_url:
        raise RuntimeError(
            "GN-96-2 portal 菜单接口缺少 reportUrl：%s" % str(obj)[:400]
        )
    param = obj.get("param") or {}
    user_id = str(param.get("userId") or "").strip()
    if not user_id:
        raise RuntimeError(
            "GN-96-2 portal 菜单接口缺少 userId：%s" % str(obj)[:400]
        )
    return {
        "report_url": report_url,
        "item_code": str(obj.get("itemCode") or "").strip()
        or DEFAULT_ITEM_CODE,
        "user_id": user_id,
        "org_code": str(param.get("orgCode") or "").strip()
        or RPT_READY_ORG_CODE,
        "report_name": str(report.get("reportName") or "").strip(),
        "menu_id": int(menu_id),
        "rpt_id": DEFAULT_RPT_ID,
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


def open_report_page(info: dict[str, Any]) -> dict[str, Any]:
    """提交报表入口表单进入 rptweb 报表页，回填页面隐藏域信息。"""
    report_url = str(info.get("report_url") or "").strip()
    if not report_url:
        raise ValueError("GN-96-2 缺少报表地址（reportUrl）")
    if report_url.startswith("/"):
        report_url = PORTAL_BASE + report_url
    cfg = {
        "url": report_url,
        "item_code": str(info.get("item_code") or DEFAULT_ITEM_CODE),
        "user_id": str(info.get("user_id") or ""),
        "org_code": str(info.get("org_code") or RPT_READY_ORG_CODE),
    }
    script = JS_SUBMIT_REPORT_FORM.replace(
        "__CFG__", json.dumps(cfg, ensure_ascii=False)
    )
    result = _as_obj(_web().execute_script(script))
    if not result.get("ok"):
        raise RuntimeError(
            "GN-96-2 提交报表表单失败：%s" % result.get("err")
        )
    state = _wait_state(
        lambda s: bool(s.get("has_report"))
        and str(s.get("ready") or "") == "complete"
        and (
            REPORT_HOST in str(s.get("host") or "")
            or "/rptweb/" in str(s.get("url") or "")
        ),
        REPORT_READY_TIMEOUT_SEC,
        "客户明细报表页",
    )
    out = dict(info)
    if state.get("rptId"):
        out["rpt_id"] = str(state.get("rptId"))
    if state.get("userId"):
        out["user_id"] = str(state.get("userId"))
    if state.get("itemCode"):
        out["item_code"] = str(state.get("itemCode"))
    slog.info(
        "GN-96-2 已进入客户明细报表页 rptId=%s userId=%s itemCode=%s",
        out.get("rpt_id"),
        out.get("user_id"),
        out.get("item_code"),
    )
    return out


# ---------------------------------------------------------------------------
# 离线下载列表（10.3.51.208:8002 / pcsChild/task/list）
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class OfflineTask:
    """离线下载列表中的一行任务。"""

    seq: int
    filename: str
    status: str
    sid: str = ""
    created_at: str = ""
    finished_at: str = ""
    progress: str = ""
    description: str = ""


class _OfflineTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[dict[str, Any]]] = []
        self._row: list[dict[str, Any]] | None = None
        self._cell: dict[str, Any] | None = None

    def handle_starttag(self, tag: str, attrs) -> None:
        tag = tag.lower()
        if tag == "tr":
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = {"text": [], "onclicks": []}
        elif self._cell is not None and tag in ("input", "button", "a"):
            attr_map = {str(k).lower(): v for k, v in attrs}
            onclick = attr_map.get("onclick")
            if onclick:
                self._cell["onclicks"].append(str(onclick))

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell["text"].append(data)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in ("td", "th") and self._cell is not None:
            text = re.sub(
                r"\s+", " ", "".join(self._cell["text"])
            ).strip()
            if self._row is not None:
                self._row.append(
                    {
                        "text": text,
                        "onclicks": list(self._cell["onclicks"]),
                    }
                )
            self._cell = None
        elif tag == "tr" and self._row is not None:
            if self._row:
                self.rows.append(self._row)
            self._row = None


def _find_col(header: list[str], *keywords: str) -> int:
    for index, text in enumerate(header):
        if any(keyword in text for keyword in keywords):
            return index
    return -1


def parse_task_list(html_text: str) -> list[OfflineTask]:
    """解析离线下载列表 HTML，返回任务行（不含表头）。"""
    parser = _OfflineTableParser()
    try:
        parser.feed(html_text or "")
        parser.close()
    except Exception:  # noqa: BLE001
        return []
    rows = parser.rows
    header_index = -1
    header: list[str] = []
    for index, row in enumerate(rows):
        texts = [str(cell.get("text") or "") for cell in row]
        if any("文件名" in text for text in texts) and any(
            "任务状态" in text for text in texts
        ):
            header_index = index
            header = texts
            break
    if header_index < 0:
        return []

    idx_filename = _find_col(header, "文件名")
    idx_status = _find_col(header, "任务状态")
    idx_seq = _find_col(header, "编号")
    idx_created = _find_col(header, "创建时间")
    idx_finished = _find_col(header, "完成时间")
    idx_progress = _find_col(header, "下载进度")
    idx_desc = _find_col(header, "描述")
    tasks: list[OfflineTask] = []
    for row in rows[header_index + 1:]:
        if idx_filename < 0 or idx_status < 0:
            continue
        if len(row) <= max(idx_filename, idx_status):
            continue
        filename = str(row[idx_filename].get("text") or "").strip()
        if not filename:
            continue
        seq_text = (
            str(row[idx_seq].get("text") or "").strip()
            if idx_seq >= 0 and len(row) > idx_seq
            else ""
        )
        if not seq_text.isdigit():
            continue
        sid = ""
        for cell in row:
            for onclick in cell.get("onclicks") or ():
                matched = re.search(
                    r"download\s*\(\s*(\d+)\s*\)", str(onclick)
                )
                if matched:
                    sid = matched.group(1)
                    break
            if sid:
                break

        def _cell(index: int) -> str:
            if index < 0 or index >= len(row):
                return ""
            return str(row[index].get("text") or "").strip()

        tasks.append(
            OfflineTask(
                seq=int(seq_text),
                filename=filename,
                status=str(row[idx_status].get("text") or "").strip(),
                sid=sid,
                created_at=_cell(idx_created),
                finished_at=_cell(idx_finished),
                progress=_cell(idx_progress),
                description=_cell(idx_desc),
            )
        )
    return tasks


def parse_task_total(html_text: str) -> int:
    matched = re.search(r"\bcount\s*:\s*(\d+)", html_text or "")
    return int(matched.group(1)) if matched else 0


def parse_task_page_size(html_text: str) -> int:
    # 录制分页脚本：如下 `size:10, //每页展示条数`；带逗号避免误匹配 CSS 的
    # `font-size:12px` 等文本。
    matched = re.search(r"\bsize\s*:\s*(\d+)\s*,", html_text or "")
    if matched:
        size = int(matched.group(1))
        if size > 0:
            return size
    return 10


def offline_list_url(info: dict[str, Any]) -> str:
    query = urlencode(
        {
            "itemCode": str(info.get("item_code") or DEFAULT_ITEM_CODE),
            "alos_userId": str(info.get("user_id") or ""),
        }
    )
    return OFFLINE_BASE + OFFLINE_TASK_LIST_PATH + "?" + query


def open_offline_page(
    info: dict[str, Any], timeout: float = OFFLINE_PAGE_TIMEOUT_SEC
) -> dict[str, Any]:
    url = offline_list_url(info)
    _web().open(url)
    return _wait_state(
        lambda s: str(s.get("ready") or "") == "complete"
        and (
            OFFLINE_HOST in str(s.get("host") or "")
            or "/pcsChild/" in str(s.get("url") or "")
        )
        and (
            bool(s.get("has_offline_form"))
            or bool(s.get("has_offline_table"))
            or "离线下载" in str(s.get("title") or "")
        ),
        timeout,
        "离线下载列表页",
    )


def list_tasks_page(
    alias: str, page: int, info: dict[str, Any]
) -> tuple[list[OfflineTask], int, int]:
    """POST 离线列表查询（form: sqlCurrentPage + fileName）。"""
    query = urlencode(
        {
            "alos_userId": str(info.get("user_id") or ""),
            "itemCode": str(info.get("item_code") or DEFAULT_ITEM_CODE),
        }
    )
    url = (
        OFFLINE_BASE
        + OFFLINE_TASK_LIST_PATH
        + "?"
        + query
    )
    b64 = page_request(
        method="POST",
        path=url,
        form={"sqlCurrentPage": str(page), "fileName": str(alias or "")},
        headers=_AJAX_HEADERS,
        fetch_timeout=OFFLINE_REQUEST_TIMEOUT_SEC,
    )
    text = _decode_b64_text(b64)
    if not text:
        raise RuntimeError("GN-96-2 离线下载列表返回为空")
    if "离线下载页" not in text and "任务状态" not in text:
        if "请输入用户名" in text or "/login" in text.lower()[:2000]:
            raise LoginError("寄递资费平台登录会话已失效")
        raise RuntimeError(
            "GN-96-2 离线下载列表返回异常：%s"
            % text[:300].replace("\n", " ")
        )
    return (
        parse_task_list(text),
        parse_task_total(text),
        parse_task_page_size(text),
    )


def matches_task_alias(
    filename: str, alias: str, user_id: str = ""
) -> bool:
    """离线任务文件名是否属于指定 alias：``{alias}_{userId}_{时间戳}.xlsx``。"""
    name = os.path.basename(str(filename or "").strip())
    if not name.lower().endswith(".xlsx"):
        return False
    stem = name[:-5]
    if stem == alias:
        return True
    if not stem.startswith(alias + "_"):
        return False
    rest = stem[len(alias) + 1:]
    if not rest:
        return False
    if user_id:
        prefix = str(user_id) + "_"
        if not rest.startswith(prefix):
            return False
        rest = rest[len(prefix):]
    return bool(rest) and rest.replace("_", "").isdigit()


def find_matching_tasks(
    alias: str, info: dict[str, Any]
) -> list[OfflineTask]:
    """按 alias 查询离线下载列表（翻页），返回匹配指定文件名的任务。"""
    user_id = str(info.get("user_id") or "")
    all_rows: list[OfflineTask] = []
    seen: set[tuple[Any, ...]] = set()
    page = 1
    while page <= OFFLINE_MAX_LIST_PAGES:
        rows, total, size = list_tasks_page(alias, page, info)
        if not rows:
            break
        for row in rows:
            key = (
                row.sid,
                row.filename,
                row.seq,
                row.created_at,
            )
            if key in seen:
                continue
            seen.add(key)
            all_rows.append(row)
        if total > 0:
            if page * size >= total:
                break
        elif len(rows) < size:
            break
        page += 1
    return [
        row
        for row in all_rows
        if matches_task_alias(row.filename, alias, user_id)
    ]


def decide_task_action(
    tasks: list[OfflineTask],
) -> tuple[str, OfflineTask | None]:
    """按任务状态决定动作：download（已下载）/ wait（下载中）/ trigger。

    * 存在「已下载」且有 sid：点击下载（多条时取最新一条）；
    * 无已下载但存在非失败任务：等待平台生成；
    * 无任务或只有「下载失败」：重新触发离线下载。
    """
    ready = [
        task
        for task in tasks
        if str(task.status or "").strip() == OFFLINE_STATUS_READY
        and str(task.sid or "").strip()
    ]
    if ready:
        return (
            "download",
            max(ready, key=lambda t: (t.created_at or "", t.seq)),
        )
    pending = [
        task
        for task in tasks
        if str(task.status or "").strip() != OFFLINE_STATUS_READY
        and "失败" not in str(task.status or "")
    ]
    if pending:
        return "wait", None
    return "trigger", None


# ---------------------------------------------------------------------------
# 触发离线下载
# ---------------------------------------------------------------------------

def build_offline_payload(
    spec: MarginTableSpec,
    data_date: str,
    alias: str = "",
    *,
    rpt_id: str = DEFAULT_RPT_ID,
    user_id: str = "",
    item_code: str = DEFAULT_ITEM_CODE,
) -> dict[str, str]:
    """按录制 offLineDownLoad 的 44 个字段拼表单。"""
    month = report_month_param(data_date, spec.year_offset)
    target_alias = alias or table_alias(spec, data_date)
    payload: dict[str, str] = {
        "hid_clctOrgCode": ORG_HIDDEN,
        "clctOrgCodeId": ORG_DISPLAY,
        "hid_productCode": quote_codes(spec.product_codes),
        "productCodeId": spec.product_name,
        "monthCode_start": month,
        "monthCode_end": month,
    }
    for field in MARGIN_EMPTY_FIELDS:
        payload[field] = ""
    payload.update(
        {
            "hid_p_industry_code": INDUSTRY_CODE,
            "p_industry_codeId": INDUSTRY_LABEL,
            "hid_emsMarketCode": MARKET_CODE,
            "emsMarketCodeId": MARKET_LABEL,
            "hid_projectCode": PROJECT_CODE,
            "projectCodeId": PROJECT_LABEL,
            "formatType": FORMAT_TYPE,
            "nullField": NULL_FIELD,
            "rptIdx": ",".join(RPT_IDX_FIELDS),
            "rptDim": ",".join(RPT_DIM_FIELDS),
            "rptId": str(rpt_id or DEFAULT_RPT_ID),
            "userId": str(user_id or ""),
            "itemCode": str(item_code or DEFAULT_ITEM_CODE),
            "aliasRptName": target_alias,
        }
    )
    return payload


def trigger_offline_download(
    info: dict[str, Any],
    spec: MarginTableSpec,
    data_date: str,
    alias: str = "",
) -> dict[str, Any]:
    payload = build_offline_payload(
        spec,
        data_date,
        alias,
        rpt_id=str(info.get("rpt_id") or DEFAULT_RPT_ID),
        user_id=str(info.get("user_id") or ""),
        item_code=str(info.get("item_code") or DEFAULT_ITEM_CODE),
    )
    b64 = page_request(
        method="POST",
        path=REPORT_BASE + OFFLINE_TRIGGER_PATH,
        form=payload,
        headers=_AJAX_HEADERS,
        fetch_timeout=OFFLINE_REQUEST_TIMEOUT_SEC,
    )
    text = _decode_b64_text(b64)
    try:
        data = json.loads(text)
    except Exception as exc:  # noqa: BLE001
        if "请输入用户名" in text or "login" in text.lower()[:2000]:
            raise LoginError("寄递资费平台登录会话已失效") from exc
        raise RuntimeError(
            "GN-96-2 离线下载触发返回非 JSON：%s"
            % text[:300].replace("\n", " ")
        ) from exc
    if not isinstance(data, dict) or str(data.get("status")) != "1":
        raise RuntimeError(
            "GN-96-2 离线下载触发失败：%s" % str(data)[:400]
        )
    return data


def _trigger_with_retry(
    info: dict[str, Any],
    spec: MarginTableSpec,
    data_date: str,
    alias: str,
) -> dict[str, Any]:
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "GN-96-2 触发离线下载 表%d（%s）第 %d/%d 次：%s",
                spec.index,
                spec.file_label,
                attempt,
                EXPORT_RETRY_TIMES,
                alias,
            )
            return trigger_offline_download(info, spec, data_date, alias)
        except LoginError:
            raise
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            slog.warning(
                "GN-96-2 触发离线下载 表%d 第 %d/%d 次失败：%s",
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-96-2 表%d 连续 %d 次触发离线下载失败：%s"
        % (spec.index, EXPORT_RETRY_TIMES, last_exc)
    )


# ---------------------------------------------------------------------------
# 下载离线任务文件
# ---------------------------------------------------------------------------

def download_task_file(
    task: OfflineTask,
    spec: MarginTableSpec,
    data_date: str,
    dest: str,
) -> str:
    """从离线任务下载（点击下载等价 GET /pcsChild/task/download?sid=）。"""
    if not task.sid:
        raise RuntimeError(
            "GN-96-2 表%d 离线任务缺少 sid：%s"
            % (spec.index, task.filename)
        )
    last_exc: Exception | None = None
    url = OFFLINE_BASE + OFFLINE_TASK_DOWNLOAD_PATH
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        staged = dest + ".part.xlsx"
        try:
            slog.info(
                "GN-96-2 下载离线任务 表%d（%s）第 %d/%d 次 sid=%s",
                spec.index,
                spec.file_label,
                attempt,
                EXPORT_RETRY_TIMES,
                task.sid,
            )
            b64 = page_request(
                method="GET",
                path=url,
                params={"sid": str(task.sid)},
                headers={},
                fetch_timeout=OFFLINE_DOWNLOAD_TIMEOUT_SEC,
            )
            _remove_quietly(staged)
            save_file(staged, b64)
            reasons = validate_table_xlsx(staged, spec, data_date)
            if reasons:
                raise RuntimeError(
                    "GN-96-2 表%d 导出校验失败：%s"
                    % (spec.index, "；".join(reasons))
                )
            os.replace(staged, dest)
            slog.info(
                "GN-96-2 已落盘 表%d：%s", spec.index, dest
            )
            return dest
        except LoginError:
            _remove_quietly(staged)
            raise
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            _remove_quietly(staged)
            _remove_quietly(dest)
            slog.warning(
                "GN-96-2 下载离线任务 表%d 第 %d/%d 次失败：%s",
                spec.index,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-96-2 表%d（%s）从离线下载列表下载连续 %d 次失败：%s"
        % (spec.index, spec.file_label, EXPORT_RETRY_TIMES, last_exc)
    )


def _wait_and_download_pending(
    data_date: str,
    work_dir: str,
    info: dict[str, Any],
    pending: dict[str, tuple[MarginTableSpec, str]],
    *,
    timeout: float = OFFLINE_TASK_TIMEOUT_SEC,
) -> None:
    """轮询离线列表，把待完成/新触发的任务下载到本地。"""
    deadline = time.time() + max(float(timeout), 1.0)
    last_status: dict[str, str] = {}
    while pending:
        for key, (spec, alias) in list(pending.items()):
            tasks = find_matching_tasks(alias, info)
            action, task = decide_task_action(tasks)
            status_text = "、".join(
                sorted({t.status or "?" for t in tasks})
            ) or "列表中暂无任务"
            if last_status.get(key) != status_text:
                last_status[key] = status_text
                slog.info(
                    "GN-96-2 离线任务 表%d 状态：%s",
                    spec.index,
                    status_text,
                )
            if action == "download" and task is not None:
                dest = table_path(work_dir, spec, data_date)
                download_task_file(task, spec, data_date, dest)
                pending.pop(key, None)
            elif action == "trigger" and tasks:
                # 已有任务但全部失败：本轮报错，下一轮会按「无可用任务」重新触发。
                raise RuntimeError(
                    "GN-96-2 表%d 离线下载任务失败：%s"
                    % (
                        spec.index,
                        "、".join(
                            "%s(%s)" % (t.filename, t.status or t.description)
                            for t in tasks
                        )[:500],
                    )
                )
        if not pending:
            break
        if time.time() >= deadline:
            raise TimeoutError(
                "GN-96-2 等待离线下载任务完成超时（已等待 %.0fs）：%s"
                % (
                    timeout,
                    "；".join(
                        "表%d:%s"
                        % (spec.index, last_status.get(key, "未查询到任务"))
                        for key, (spec, _alias) in pending.items()
                    ),
                )
            )
        time.sleep(OFFLINE_POLL_INTERVAL_SEC)


def download_margin_tables(
    data_date: str,
    work_dir: str,
    *,
    info: dict[str, Any] | None = None,
) -> list[str]:
    """GN96-2 下载入口：优先复用离线列表已完成任务，缺失任务再触发。"""
    missing = missing_tables(work_dir, data_date)
    if not missing:
        slog.info(
            "GN-96-2 12 张边际贡献客户明细表已齐，跳过下载：%s", work_dir
        )
        return table_paths(work_dir, data_date)
    os.makedirs(work_dir, exist_ok=True)
    if not isinstance(info, dict):
        info = fetch_margin_report()

    # 先看离线下载列表：已下载的直接下载；进行中的等待；没有可用任务才触发。
    open_offline_page(info)
    pending: dict[str, tuple[MarginTableSpec, str]] = {}
    to_trigger: list[MarginTableSpec] = []
    for spec in missing:
        alias = table_alias(spec, data_date)
        tasks = find_matching_tasks(alias, info)
        action, task = decide_task_action(tasks)
        slog.info(
            "GN-96-2 表%d（%s）离线列表检查：%s",
            spec.index,
            spec.file_label,
            "已下载" if action == "download" else action,
        )
        if action == "download" and task is not None:
            dest = table_path(work_dir, spec, data_date)
            download_task_file(task, spec, data_date, dest)
            continue
        if action == "wait":
            pending[spec.key] = (spec, alias)
            continue
        to_trigger.append(spec)

    if to_trigger:
        info = open_report_page(info)
        for spec in to_trigger:
            alias = table_alias(spec, data_date)
            _trigger_with_retry(info, spec, data_date, alias)
            pending[spec.key] = (spec, alias)
        if pending:
            open_offline_page(info)

    if pending:
        _wait_and_download_pending(
            data_date, work_dir, info, pending
        )

    still_missing = missing_tables(work_dir, data_date)
    if still_missing:
        raise RuntimeError(
            "GN-96-2 仍有 %d 张原始表未下载成功：%s"
            % (
                len(still_missing),
                "、".join(
                    "表%d(%s)" % (item.index, item.file_label)
                    for item in still_missing
                ),
            )
        )
    return table_paths(work_dir, data_date)
