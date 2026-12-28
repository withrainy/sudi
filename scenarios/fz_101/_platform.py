# -*- coding: utf-8 -*-
"""FZ-101 内网服质平台：上传指定模板 → 工单下载 → 合并收寄信息。

平台接口来自录制 HAR ``10.5.166.250（上传文件/导出文件）.har``：
- ``POST /jdfz/so-novel-biz/douyinMailQuery/uploadFile``（multipart: uploadFile）
- ``POST /jdfz/so-novel-biz/customQuery/getTaskUrlList?size=..&current=1``
- ``GET  /jdfz/so-novel-biz/customQuery/download/{id}`` → zip（可能嵌套 zip）→ xlsx

页面内用异步 fetch + 槽位（``window.top.__RPA101OP``）通信，Python 轮询/分块读取，
避免 execute_script 返回超大字符串或依赖 Promise 同步等待。
"""
from __future__ import annotations

import base64
import io
import json
import os
import time
import zipfile
from typing import Any, Mapping
from urllib.parse import quote

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.scenarios.fz_101._compat import (
    QUALITY_LOGIN_KIND,
    LoginError,
    quality_login,
)
from sudi_rpa.scenarios.fz_101._const import (
    FUNCTION_ID_DOUYIN,
    FUNCTION_ID_QUERY,
    TASK_LIST_PATH,
    TASK_DOWNLOAD_PATH,
    TASK_PAGE_SIZE,
    TASK_POLL_INTERVAL,
    TASK_TIMEOUT,
    UPLOAD_TEMPLATE_HEADERS,
    DOUYIN_UPLOAD_PATH,
    QUERY_MAIL_HEADER,
    QUERY_ORDER_HEADER,
    QUERY_OUTPUT_COLUMNS,
)
from sudi_rpa.scenarios.fz_101._fs import replace_file

JS_PICK_SESSION = r"""
return JSON.stringify((function(){
  var out = {token:'', userId:'', origin:'', url:''};
  try{
    var info = JSON.parse(localStorage.getItem('loginInfo') || '{}');
    if(info){
      out.token = String(info.token || '').trim();
      out.userId = String(info.userId || '').trim();
    }
  }catch(e){}
  try{
    if(!out.token){
      var parts = String(document.cookie || '').split(';');
      for(var i=0;i<parts.length;i++){
        var kv = parts[i].trim().split('=');
        if(kv.length >= 2 && (kv[0] === 'auth_token' || kv[0] === '__mtp_auth_token__')){
          out.token = decodeURIComponent(kv.slice(1).join('=')); break;
        }
      }
    }
  }catch(e){}
  try{
    out.origin = String(location.origin || '');
    out.url = String(location.href || '');
  }catch(e){}
  return out;
})());
"""

JS_OP_UPLOAD = r"""
var token = arguments[0];
var filename = arguments[1];
var b64 = arguments[2];
var apiPath = arguments[3];
var funcId = arguments[4];
window.top.__RPA101OP = {state:'pending'};
function _randCode(){
  try{ if(window.crypto && crypto.randomUUID) return crypto.randomUUID(); }catch(e){}
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function(c){
    var r = Math.random() * 16 | 0; var v = c === 'x' ? r : (r & 0x3 | 0x8);
    return v.toString(16);
  });
}
(function(){
  try{
    var bin = atob(b64);
    var len = bin.length;
    var bytes = new Uint8Array(len);
    for(var i=0;i<len;i++){ bytes[i] = bin.charCodeAt(i); }
    var file = new File([bytes], filename, {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    var fd = new FormData();
    fd.append('uploadFile', file, filename);
    var headers = {
      'Accept':'application/json, text/plain, */*',
      'X-Token':token,
      'Functionid':funcId,
      'Rand-Code':_randCode()
    };
    fetch(apiPath, {method:'POST', headers:headers, body:fd, credentials:'include'})
      .then(function(r){
        return r.text().then(function(t){
          window.top.__RPA101OP = {state:'done', status:r.status, text:t};
        });
      })
      .catch(function(e){
        window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
      });
  }catch(e){
    window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
  }
  return 'started';
})();
"""

JS_OP_LIST_TASKS = r"""
var token = arguments[0];
var listPath = arguments[1];
var funcId = arguments[2];
var size = arguments[3];
var current = arguments[4];
window.top.__RPA101OP = {state:'pending'};
function _randCode(){
  try{ if(window.crypto && crypto.randomUUID) return crypto.randomUUID(); }catch(e){}
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function(c){
    var r = Math.random() * 16 | 0; var v = c === 'x' ? r : (r & 0x3 | 0x8);
    return v.toString(16);
  });
}
(function(){
  try{
    var url = listPath + '?size=' + encodeURIComponent(size) + '&current=' + encodeURIComponent(current);
    var headers = {
      'Accept':'application/json, text/plain, */*',
      'Content-Type':'application/json;charset=UTF-8',
      'X-Token':token,
      'Functionid':funcId,
      'Rand-Code':_randCode()
    };
    fetch(url, {method:'POST', headers:headers, credentials:'include',
                body: JSON.stringify({ossObiectName:'', date:[]})})
      .then(function(r){
        return r.text().then(function(t){
          window.top.__RPA101OP = {state:'done', status:r.status, text:t};
        });
      })
      .catch(function(e){
        window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
      });
  }catch(e){
    window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
  }
  return 'started';
})();
"""

JS_OP_DOWNLOAD = r"""
var token = arguments[0];
var url = arguments[1];
var funcId = arguments[2];
window.top.__RPA101OP = {state:'pending'};
function _randCode(){
  try{ if(window.crypto && crypto.randomUUID) return crypto.randomUUID(); }catch(e){}
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function(c){
    var r = Math.random() * 16 | 0; var v = c === 'x' ? r : (r & 0x3 | 0x8);
    return v.toString(16);
  });
}
(function(){
  try{
    var headers = {
      'Accept':'application/json, text/plain, */*',
      'X-Token':token,
      'Functionid':funcId,
      'Rand-Code':_randCode()
    };
    fetch(url, {method:'GET', headers:headers, credentials:'include'})
      .then(function(r){
        if(!r.ok){
          return r.text().then(function(t){
            throw new Error('HTTP ' + r.status + ' ' + String(t || '').slice(0, 200));
          });
        }
        return r.arrayBuffer();
      })
      .then(function(buf){
        var u8 = new Uint8Array(buf);
        var CH = 0x8000;
        var s = '';
        for(var i=0;i<u8.length;i+=CH){
          s += String.fromCharCode.apply(null, u8.subarray(i, i + CH));
        }
        window.top.__RPA101OP = {state:'done', bytes:u8.length, b64:btoa(s)};
      })
      .catch(function(e){
        window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
      });
  }catch(e){
    window.top.__RPA101OP = {state:'error', error:String(e && e.message || e)};
  }
  return 'started';
})();
"""

JS_OP_POLL = r"""
return JSON.stringify((function(){
  var op = window.top.__RPA101OP || null;
  if(!op) return {state:'none'};
  if(op.state === 'done'){
    if(op.b64 !== undefined && op.b64 !== null){
      return {state:'done', bytes:op.bytes || 0, b64len:String(op.b64.length), has_b64:true};
    }
    return {state:'done', status:op.status, text:op.text || ''};
  }
  return {state:op.state, status:op.status, error:op.error || ''};
})());
"""

JS_OP_READ_B64 = r"""
var start = arguments[0];
var length = arguments[1];
return (function(){
  var op = window.top.__RPA101OP || null;
  if(!op || op.state !== 'done' || !op.b64) return '';
  return String(op.b64).slice(start, start + length);
})();
"""

JS_OP_CLEAR = r"""
return (function(){ try{ window.top.__RPA101OP = null; }catch(e){} return 'OK'; })();
"""

JS_PLATFORM_READY = r"""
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


def resolve_web_client(web_client: Any = None) -> Any:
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
            return {"_raw": value}
        return obj if isinstance(obj, dict) else {"value": obj}
    return {}


def ensure_platform_logged_in(config: Any, web_client: Any = None) -> None:
    """登录服质平台（同一次调度多场景共用登录会话）。"""
    session = getattr(config, "login_session", None)
    by_kind = session.get("by_login_kind") if isinstance(session, dict) else None
    if isinstance(by_kind, dict) and by_kind.get(QUALITY_LOGIN_KIND):
        slog.info("服质登录已共用（login_kind=%s），跳过登录", QUALITY_LOGIN_KIND)
        return
    if not str(getattr(config, "user_id", "") or "").strip():
        raise LoginError("登录信息缺少用户编号")
    if getattr(config, "password", None) is None:
        raise LoginError("登录信息缺少用户密码")
    ok = quality_login(
        login_name=config.user_id,
        password=config.password,
        work_dir=config.work_dir,
        web_client=web_client,
        log_info=slog.info,
        log_error=slog.error,
    )
    if not ok:
        raise LoginError("服质平台登录失败")
    if isinstance(by_kind, dict):
        by_kind[QUALITY_LOGIN_KIND] = True
    elif isinstance(session, dict):
        session.setdefault("by_login_kind", {})[QUALITY_LOGIN_KIND] = True


def pick_platform_session(web_client: Any = None) -> dict[str, str]:
    wc = resolve_web_client(web_client)
    obj = _as_obj(wc.execute_script(JS_PICK_SESSION))
    return {
        "token": str(obj.get("token") or "").strip(),
        "userId": str(obj.get("userId") or "").strip(),
        "origin": str(obj.get("origin") or "").strip(),
        "url": str(obj.get("url") or "").strip(),
    }


def restore_quality_home(
    web_client: Any = None,
    *,
    timeout_s: float = 60.0,
    poll_interval: float = 0.5,
) -> bool:
    """回到带菜单/头像的服质主页面，让壳的统一 logout 能点到退出登录。

    只导航、不注销；真正的注销仍由壳在 ``execute_step`` 结束后按
    ``login_kinds`` 调用 ``sudi_rpa.logout`` 完成。
    """
    try:
        from sudi_rpa.scenarios.fz_101._compat import quality_home_page

        home_page = quality_home_page()
        wc = resolve_web_client(web_client)
    except Exception as exc:  # noqa: BLE001
        slog.warning(
            "[注销准备] 无法取得服质主页面/浏览器（壳 logout 可能无法点击）：%s",
            exc,
        )
        return False
    candidates = [home_page]
    try:
        from urllib.parse import parse_qs, unquote

        if "#/login" in home_page and "redirect=" in home_page:
            fragment = home_page.split("#", 1)[1]
            query = fragment.split("?", 1)[1] if "?" in fragment else ""
            redirect = unquote(parse_qs(query).get("redirect", [""])[0])
            if redirect.startswith("/") and "://" not in redirect:
                direct = home_page.split("#", 1)[0] + "#" + redirect
                if direct != home_page:
                    candidates.append(direct)
    except Exception:
        pass
    deadline = time.time() + max(float(timeout_s), 0.1)
    for index, url in enumerate(candidates):
        try:
            wc.open(url)
        except Exception as exc:  # noqa: BLE001
            slog.warning("[注销准备] 打开服质主页面失败：%s", exc)
            continue
        target_deadline = (
            deadline
            if index == len(candidates) - 1
            else min(
                deadline, time.time() + max(float(timeout_s) * 0.6, 0.1)
            )
        )
        while True:
            try:
                if wc.execute_script(JS_PLATFORM_READY) == "YES":
                    slog.info(
                        "[注销准备] 已回服质主页面（头像/菜单已就绪），壳 logout 可点击退出登录"
                    )
                    return True
            except Exception:
                pass
            if time.time() >= target_deadline:
                break
            time.sleep(poll_interval)
    slog.warning(
        "[注销准备] 回主页面后未等到头像/菜单就绪（%.0fs）", timeout_s
    )
    return False


def _run_js_op(
    web_client: Any,
    start_script: str,
    args: tuple[Any, ...],
    *,
    timeout_s: float = 60.0,
    poll_interval: float = 0.2,
) -> dict[str, Any]:
    wc = resolve_web_client(web_client)
    try:
        wc.execute_script(start_script, *args)
    except Exception as exc:
        raise RuntimeError("启动页面接口调用失败：%s" % exc) from exc
    deadline = time.time() + max(0.1, float(timeout_s))
    while True:
        state = _as_obj(wc.execute_script(JS_OP_POLL))
        status = str(state.get("state") or "")
        if status == "done":
            return state
        if status in ("error", "none"):
            raise RuntimeError(
                "页面接口调用失败：%s"
                % (state.get("error") or ("无响应" if status == "none" else state))
            )
        if time.time() >= deadline:
            raise RuntimeError("等待页面接口响应超时（%.0fs）" % timeout_s)
        time.sleep(poll_interval)


def _clear_op(web_client: Any) -> None:
    try:
        resolve_web_client(web_client).execute_script(JS_OP_CLEAR)
    except Exception:
        pass


def _parse_op_json(state: Mapping[str, Any], what: str) -> dict[str, Any]:
    text = str(state.get("text") or "")
    try:
        payload = json.loads(text)
    except (TypeError, ValueError) as exc:
        raise RuntimeError(
            "%s 返回非 JSON（HTTP %s）：%s"
            % (what, state.get("status"), text[:300])
        ) from exc
    if not isinstance(payload, dict):
        raise RuntimeError("%s 返回结构异常：%r" % (what, payload))
    return payload


def list_platform_tasks(
    web_client: Any,
    token: str,
    *,
    size: int = TASK_PAGE_SIZE,
    current: int = 1,
    timeout_s: float = 60.0,
) -> list[dict[str, Any]]:
    state = _run_js_op(
        web_client,
        JS_OP_LIST_TASKS,
        (
            token,
            TASK_LIST_PATH,
            FUNCTION_ID_QUERY,
            str(size),
            str(current),
        ),
        timeout_s=timeout_s,
    )
    try:
        payload = _parse_op_json(state, "工单任务列表")
        if payload.get("code") != 0:
            raise RuntimeError(
                "工单任务列表失败：code=%s msg=%s"
                % (payload.get("code"), payload.get("msg"))
            )
        records = (
            (payload.get("data") or {}).get("records")
            if isinstance(payload.get("data"), Mapping)
            else []
        )
        return [dict(item) for item in (records or []) if isinstance(item, Mapping)]
    finally:
        _clear_op(web_client)


def upload_platform_template(
    web_client: Any,
    token: str,
    upload_path: str,
    *,
    timeout_s: float = 120.0,
) -> str:
    with open(upload_path, "rb") as stream:
        data = stream.read()
    if not data:
        raise RuntimeError("上传模板为空：%s" % upload_path)
    b64 = base64.b64encode(data).decode("ascii")
    filename = os.path.basename(upload_path)
    state = _run_js_op(
        web_client,
        JS_OP_UPLOAD,
        (
            token,
            filename,
            b64,
            DOUYIN_UPLOAD_PATH,
            FUNCTION_ID_DOUYIN,
        ),
        timeout_s=timeout_s,
    )
    try:
        payload = _parse_op_json(state, "上传抖音邮件查询模板")
        if payload.get("code") != 0:
            raise RuntimeError(
                "上传模板失败：code=%s msg=%s"
                % (payload.get("code"), payload.get("msg"))
            )
        return str(payload.get("data") or "")
    finally:
        _clear_op(web_client)


def download_platform_task(
    web_client: Any,
    token: str,
    record_id: str,
    *,
    timeout_s: float = 300.0,
    chunk_size: int = 256 * 1024,
) -> bytes:
    url = TASK_DOWNLOAD_PATH + quote(str(record_id), safe="")
    state = _run_js_op(
        web_client,
        JS_OP_DOWNLOAD,
        (token, url, FUNCTION_ID_QUERY),
        timeout_s=timeout_s,
    )
    try:
        if not state.get("has_b64"):
            raise RuntimeError("工单下载未返回文件内容")
        b64len = int(str(state.get("b64len") or "0"))
        total = int(str(state.get("bytes") or "0"))
        if b64len <= 0 or total <= 0:
            raise RuntimeError("工单下载结果为空")
        parts: list[str] = []
        offset = 0
        wc = resolve_web_client(web_client)
        while offset < b64len:
            length = min(int(chunk_size), b64len - offset)
            chunk = wc.execute_script(JS_OP_READ_B64, offset, length)
            text = str(chunk or "")
            if not text:
                raise RuntimeError("读取下载内容分块失败 offset=%d" % offset)
            parts.append(text)
            offset += len(text)
        raw_text = "".join(parts)
        if len(raw_text) != b64len:
            raise RuntimeError(
                "工单下载 base64 长度不符：%d != %d" % (len(raw_text), b64len)
            )
        data = base64.b64decode(raw_text, validate=True)
        if len(data) != total:
            raise RuntimeError(
                "工单下载字节数不符：%d != %d" % (len(data), total)
            )
        return data
    finally:
        _clear_op(web_client)


def extract_xlsx_from_zip_bytes(data: bytes) -> list[tuple[str, bytes]]:
    """递归解出 zip/zip/xlsx（平台工单下载为嵌套 zip）。"""
    found: list[tuple[str, bytes]] = []

    def walk(blob: bytes, depth: int) -> None:
        if depth > 5:
            return
        try:
            with zipfile.ZipFile(io.BytesIO(blob)) as archive:
                names = archive.namelist()
                if "xl/workbook.xml" in names:
                    found.append(("workbook.xlsx", blob))
                    return
                for name in names:
                    lower = name.lower()
                    if lower.endswith("/"):
                        continue
                    if not lower.endswith((".zip", ".xlsx", ".xlsm")):
                        continue
                    child = archive.read(name)
                    try:
                        with zipfile.ZipFile(io.BytesIO(child)) as probe:
                            probe.namelist()
                    except zipfile.BadZipFile:
                        continue
                    walk(child, depth + 1)
        except zipfile.BadZipFile as exc:
            raise RuntimeError("下载结果不是有效 zip/xlsx：%s" % exc) from exc

    walk(data, 0)
    return found


def validate_query_xlsx(path: str) -> dict[str, Any]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = workbook.worksheets[0]
        if hasattr(worksheet, "reset_dimensions"):
            worksheet.reset_dimensions()
        rows = worksheet.iter_rows(values_only=True)
        header_raw = next(rows, None)
        if header_raw is None:
            raise ValueError("查询结果为空")
        header = [str(value or "").strip() for value in header_raw]
        required = [QUERY_MAIL_HEADER, QUERY_ORDER_HEADER] + list(
            QUERY_OUTPUT_COLUMNS
        )
        missing = [name for name in required if name not in header]
        if missing:
            raise ValueError("查询结果缺少列：%s" % ",".join(missing))
        row_count = 0
        for row in rows:
            if row and any(value is not None and str(value).strip() for value in row):
                row_count += 1
        return {"headers": header, "row_count": row_count}
    finally:
        workbook.close()


def wait_for_new_task(
    web_client: Any,
    token: str,
    before_keys: set[tuple[str, str]],
    *,
    timeout_s: float = TASK_TIMEOUT,
    poll_interval: float = TASK_POLL_INTERVAL,
) -> dict[str, Any]:
    deadline = time.time() + max(1.0, float(timeout_s))
    last_seen: list[dict[str, Any]] = []
    while True:
        records = list_platform_tasks(web_client, token)
        last_seen = records
        for record in records:
            key = (
                str(record.get("taskId") or ""),
                str(record.get("taskName") or ""),
            )
            if key in before_keys:
                continue
            status = str(record.get("executeStatus") or "")
            status_name = str(record.get("executeStatusName") or "")
            if status == "30" and str(record.get("id") or "").strip():
                return record
            if status == "40" or "失败" in status_name:
                raise RuntimeError(
                    "平台任务失败：taskName=%s taskRunEndTime=%s"
                    % (record.get("taskName"), record.get("taskRunEndTime"))
                )
        if time.time() >= deadline:
            names = [str(item.get("taskName") or "") for item in last_seen[:3]]
            raise RuntimeError(
                "等待平台工单下载任务超时（%.0fs），最近任务=%s"
                % (timeout_s, names)
            )
        time.sleep(max(0.1, float(poll_interval)))


def _task_keys(records: list[Mapping[str, Any]]) -> set[tuple[str, str]]:
    keys: set[tuple[str, str]] = set()
    for record in records:
        keys.add(
            (
                str(record.get("taskId") or ""),
                str(record.get("taskName") or ""),
            )
        )
    return keys


def platform_query_and_download(
    web_client: Any,
    token: str,
    upload_path: str,
    query_dir: str,
    *,
    label: str = "1",
    retries: int = 3,
    retry_delay: float = 2.0,
    poll_interval: float = TASK_POLL_INTERVAL,
    timeout_s: float = TASK_TIMEOUT,
) -> dict[str, Any]:
    """上传一份模板 → 轮询工单下载任务 → 下载并解出查询结果 xlsx。"""
    os.makedirs(query_dir, exist_ok=True)
    attempts = max(1, int(retries or 1))
    errors: list[str] = []
    for attempt in range(1, attempts + 1):
        try:
            before = _task_keys(list_platform_tasks(web_client, token))
            upload_reply = upload_platform_template(
                web_client, token, upload_path
            )
            slog.info(
                "FZ-101 平台上传成功 label=%s attempt=%s reply=%s",
                label,
                attempt,
                upload_reply,
            )
            record = wait_for_new_task(
                web_client,
                token,
                before,
                timeout_s=timeout_s,
                poll_interval=poll_interval,
            )
            record_id = str(record.get("id") or "").strip()
            data = download_platform_task(web_client, token, record_id)
            zip_path = os.path.join(query_dir, "查询结果%s.zip" % label)
            with open(zip_path, "wb") as stream:
                stream.write(data)
            xlsx_items = extract_xlsx_from_zip_bytes(data)
            if not xlsx_items:
                raise RuntimeError("平台工单下载包内未找到 xlsx")
            # 若有多份取第一份，实际每次查询只有一份
            name, content = xlsx_items[0]
            query_path = os.path.join(query_dir, "查询结果%s.xlsx" % label)
            temp_path = query_path + ".part.xlsx"
            with open(temp_path, "wb") as stream:
                stream.write(content)
            try:
                info = validate_query_xlsx(temp_path)
            except Exception:
                if os.path.isfile(temp_path):
                    os.remove(temp_path)
                raise
            replace_file(temp_path, query_path)
            slog.info(
                "FZ-101 平台工单下载成功 label=%s task=%s file=%s rows=%s",
                label,
                record.get("taskName"),
                name,
                info.get("row_count"),
            )
            return {
                "query_path": query_path,
                "zip_path": zip_path,
                "task_name": str(record.get("taskName") or ""),
                "task_id": str(record.get("taskId") or ""),
                "record_id": record_id,
                "rows": int(info.get("row_count") or 0),
                "headers": info.get("headers") or [],
            }
        except Exception as exc:
            errors.append(
                "第%d次：%s: %s" % (attempt, type(exc).__name__, exc)
            )
            slog.warning(
                "FZ-101 平台查询失败 label=%s（第%s/%s次）：%s",
                label,
                attempt,
                attempts,
                exc,
            )
            if attempt < attempts:
                time.sleep(max(0.0, float(retry_delay or 0)))
    raise RuntimeError(
        "平台查询失败 label=%s（已重试 %s 次）：%s"
        % (label, attempts, errors[-1] if errors else "")
    )


# ---------------------------------------------------------------------------
# 上传模板 / 查询结果合并（openpyxl）
# ---------------------------------------------------------------------------
def id_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def _open_read_sheet(path: str) -> tuple[Any, Any]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook.worksheets[0]
    if hasattr(worksheet, "reset_dimensions"):
        worksheet.reset_dimensions()
    return workbook, worksheet


def build_upload_template(input_path: str, output_path: str) -> dict[str, Any]:
    """从结果表抽取 邮件号 + 工单号，写成平台指定上传模板。"""
    workbook, worksheet = _open_read_sheet(input_path)
    try:
        rows_iter = worksheet.iter_rows(values_only=True)
        header_raw = next(rows_iter, None)
        if header_raw is None:
            raise ValueError("结果文件为空：%s" % input_path)
        header = [str(value or "").strip() for value in header_raw]
        if QUERY_MAIL_HEADER not in header or "工单号" not in header:
            raise ValueError(
                "结果文件表头缺少 邮件号/工单号：%s" % input_path
            )
        mail_col = header.index(QUERY_MAIL_HEADER)
        order_col = header.index("工单号")
        out_rows: list[tuple[str, str]] = []
        for row in rows_iter:
            if row is None:
                continue
            mail = id_text(row[mail_col] if mail_col < len(row) else None)
            order = id_text(row[order_col] if order_col < len(row) else None)
            if not mail and not order:
                continue
            out_rows.append((mail, order))
    finally:
        workbook.close()
    if not out_rows:
        raise ValueError("结果文件没有可上传的数据：%s" % input_path)

    folder = os.path.dirname(os.path.abspath(output_path))
    if folder:
        os.makedirs(folder, exist_ok=True)
    out_book = openpyxl.Workbook()
    out_sheet = out_book.active
    out_sheet.title = "sheet1"
    out_sheet.append(list(UPLOAD_TEMPLATE_HEADERS))
    for mail, order in out_rows:
        out_sheet.append([mail, order])
    for col in (1, 2):
        for row_index in range(2, len(out_rows) + 2):
            out_sheet.cell(row=row_index, column=col).number_format = "@"
    temp_path = output_path + ".part.xlsx"
    out_book.save(temp_path)
    out_book.close()
    replace_file(temp_path, output_path)
    return {
        "path": output_path,
        "rows": len(out_rows),
        "headers": list(UPLOAD_TEMPLATE_HEADERS),
    }


def load_query_lookup(query_path: str) -> tuple[list[str], dict[tuple[str, str], list[Any]]]:
    workbook = openpyxl.load_workbook(query_path, read_only=True, data_only=True)
    try:
        worksheet = workbook.worksheets[0]
        if hasattr(worksheet, "reset_dimensions"):
            worksheet.reset_dimensions()
        rows_iter = worksheet.iter_rows(values_only=True)
        header_raw = next(rows_iter, None)
        if header_raw is None:
            raise ValueError("查询结果为空：%s" % query_path)
        header = [str(value or "").strip() for value in header_raw]
        mail_col = header.index(QUERY_MAIL_HEADER)
        order_col = header.index(QUERY_ORDER_HEADER)
        query_cols = [header.index(name) for name in QUERY_OUTPUT_COLUMNS]
        lookup: dict[tuple[str, str], list[Any]] = {}
        for row in rows_iter:
            if row is None:
                continue
            mail = id_text(row[mail_col] if mail_col < len(row) else None)
            order = id_text(row[order_col] if order_col < len(row) else None)
            if not mail and not order:
                continue
            values = [
                row[index] if index < len(row) else None
                for index in query_cols
            ]
            lookup.setdefault((mail, order), values)
        return header, lookup
    finally:
        workbook.close()


def merge_query_into_result(
    input_path: str,
    query_path: str,
    output_path: str,
) -> dict[str, Any]:
    """将平台查询出的收寄信息列追加到原结果表，保留原列与原格式。"""
    query_header, lookup = load_query_lookup(query_path)
    workbook = openpyxl.load_workbook(input_path, data_only=True)
    try:
        worksheet = workbook.worksheets[0]
        # 第一个 sheet 表头
        header_values = [worksheet.cell(row=1, column=col).value for col in range(1, worksheet.max_column + 1)]
        header = [str(value or "").strip() for value in header_values]
        if QUERY_MAIL_HEADER not in header or "工单号" not in header:
            raise ValueError("原结果表缺少 邮件号/工单号：%s" % input_path)
        mail_col = header.index(QUERY_MAIL_HEADER) + 1
        order_col = header.index("工单号") + 1
        last_header_col = 0
        for col in range(1, worksheet.max_column + 1):
            value = worksheet.cell(row=1, column=col).value
            if value is not None and str(value).strip():
                last_header_col = col
        start_col = last_header_col + 1
        for offset, name in enumerate(QUERY_OUTPUT_COLUMNS):
            worksheet.cell(row=1, column=start_col + offset, value=name)
        total = 0
        matched = 0
        for row_index in range(2, worksheet.max_row + 1):
            mail = worksheet.cell(row=row_index, column=mail_col).value
            order = worksheet.cell(row=row_index, column=order_col).value
            mail_text = id_text(mail)
            order_text = id_text(order)
            if not mail_text and not order_text:
                continue
            total += 1
            values = lookup.get((mail_text, order_text))
            if values is not None:
                matched += 1
                for offset, value in enumerate(values):
                    cell = worksheet.cell(
                        row=row_index, column=start_col + offset, value=value
                    )
                    if name_is_code(QUERY_OUTPUT_COLUMNS[offset]):
                        cell.number_format = "@"
            else:
                for offset in range(len(QUERY_OUTPUT_COLUMNS)):
                    worksheet.cell(
                        row=row_index, column=start_col + offset, value=""
                    )
        temp_path = output_path + ".part.xlsx"
        folder = os.path.dirname(os.path.abspath(output_path))
        if folder:
            os.makedirs(folder, exist_ok=True)
        workbook.save(temp_path)
    finally:
        workbook.close()
    replace_file(temp_path, output_path)
    return {
        "output_path": output_path,
        "total": total,
        "matched": matched,
        "unmatched": total - matched,
        "appended_headers": list(QUERY_OUTPUT_COLUMNS),
        "query_headers": query_header,
    }


def name_is_code(name: str) -> bool:
    return "编码" in (name or "")
