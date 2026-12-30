# -*- coding: utf-8 -*-
"""FZ-101 飞书开放接口：群消息、看板下载链接、共享文档导出/读取。

看板卡片消息里的「查看数据明细」是静态文件链接（``lf3-static``），
前一日发送的最新版本直接下载即可；共享文档《邮政未解决明细》优先走
Drive 导出任务，导出任务不可用时回退为 Sheets API 读取目标 sheet。

本模块只使用 ``requests``（设计器/前置机均已安装），不依赖浏览器。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
import time
from typing import Any, Iterable, Iterator, Mapping
from urllib.parse import unquote, urlparse

import requests


FEISHU_API_BASE = "https://open.feishu.cn/open-apis"
DEFAULT_TIMEOUT = 30
DOWNLOAD_TIMEOUT = 180
BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


class FeishuError(RuntimeError):
    """飞书接口/下载异常。"""


class FeishuClient:
    def __init__(
        self,
        app_id: str,
        app_secret: str,
        *,
        session: Any = None,
        base_url: str = FEISHU_API_BASE,
        timeout: int = DEFAULT_TIMEOUT,
    ) -> None:
        self.app_id = str(app_id or "").strip()
        self.app_secret = str(app_secret or "").strip()
        if not self.app_id or not self.app_secret:
            raise FeishuError("飞书 app_id/app_secret 未配置")
        self._session = session if session is not None else requests.Session()
        self._base_url = str(base_url or FEISHU_API_BASE).rstrip("/")
        self.timeout = int(timeout or DEFAULT_TIMEOUT)
        self._token = ""

    # ------------------------------------------------------------------
    # 基础请求
    # ------------------------------------------------------------------
    @property
    def session(self) -> Any:
        return self._session

    def _error_text(self, response: Any, data: Mapping[str, Any] | None = None) -> str:
        payload = data
        if payload is None:
            try:
                payload = response.json()
            except Exception:
                payload = None
        if isinstance(payload, Mapping):
            return "HTTP %s code=%s msg=%s" % (
                getattr(response, "status_code", "?"),
                payload.get("code"),
                payload.get("msg") or payload.get("message") or "",
            )
        return "HTTP %s" % getattr(response, "status_code", "?")

    def _json(self, response: Any) -> dict[str, Any]:
        try:
            data = response.json()
        except Exception as exc:
            raise FeishuError(
                "飞书接口返回非 JSON：%s" % self._error_text(response)
            ) from exc
        if not isinstance(data, dict):
            raise FeishuError("飞书接口响应结构异常：%r" % (data,))
        if getattr(response, "status_code", 200) != 200 or data.get("code") != 0:
            raise FeishuError("飞书接口失败：%s" % self._error_text(response, data))
        return data

    def get_access_token(self, *, force: bool = False) -> str:
        if self._token and not force:
            return self._token
        url = self._base_url + "/auth/v3/tenant_access_token/internal"
        try:
            response = self._session.post(
                url,
                json={"app_id": self.app_id, "app_secret": self.app_secret},
                timeout=self.timeout,
            )
        except Exception as exc:
            raise FeishuError("获取飞书 tenant_access_token 失败：%s" % exc) from exc
        try:
            data = response.json()
        except Exception as exc:
            raise FeishuError(
                "获取飞书 tenant_access_token 返回非 JSON：HTTP %s"
                % getattr(response, "status_code", "?")
            ) from exc
        if not isinstance(data, dict) or (
            getattr(response, "status_code", 200) != 200 or data.get("code") != 0
        ):
            raise FeishuError(
                "获取飞书 tenant_access_token 失败：%s"
                % self._error_text(response, data if isinstance(data, dict) else None)
            )
        token = str(data.get("tenant_access_token") or "").strip()
        if not token:
            raise FeishuError("获取飞书 tenant_access_token 为空")
        self._token = token
        return token

    def _auth_headers(self, extra: Mapping[str, str] | None = None) -> dict[str, str]:
        headers = {"Authorization": "Bearer " + self.get_access_token()}
        if extra:
            headers.update(dict(extra))
        return headers

    def _get(
        self,
        path: str,
        *,
        params: Mapping[str, Any] | None = None,
        timeout: int | None = None,
    ) -> dict[str, Any]:
        url = self._base_url + path
        try:
            response = self._session.get(
                url,
                headers=self._auth_headers(),
                params=dict(params) if params else None,
                timeout=timeout or self.timeout,
            )
        except Exception as exc:
            raise FeishuError("飞书 GET %s 失败：%s" % (path, exc)) from exc
        return self._json(response)

    def _post(
        self,
        path: str,
        *,
        body: Mapping[str, Any] | None = None,
        params: Mapping[str, Any] | None = None,
        timeout: int | None = None,
    ) -> dict[str, Any]:
        url = self._base_url + path
        headers = self._auth_headers({"Content-Type": "application/json; charset=utf-8"})
        try:
            response = self._session.post(
                url,
                headers=headers,
                params=dict(params) if params else None,
                json=dict(body) if body else {},
                timeout=timeout or self.timeout,
            )
        except Exception as exc:
            raise FeishuError("飞书 POST %s 失败：%s" % (path, exc)) from exc
        return self._json(response)

    # ------------------------------------------------------------------
    # 群消息
    # ------------------------------------------------------------------
    def list_chat_messages(
        self,
        chat_id: str,
        *,
        page_size: int = 50,
        max_pages: int = 6,
    ) -> list[dict[str, Any]]:
        chat = str(chat_id or "").strip()
        if not chat:
            raise FeishuError("缺少飞书群 chat_id")
        items: list[dict[str, Any]] = []
        seen: set[str] = set()
        page_token = ""
        pages = 0
        limit = max(1, int(max_pages or 1))
        while pages < limit:
            params: dict[str, Any] = {
                "container_id": chat,
                "container_id_type": "chat",
                "card_msg_content_type": "user_card_content",
                "page_size": str(max(1, min(50, int(page_size or 50)))),
                "sort_type": "ByCreateTimeDesc",
            }
            if page_token:
                params["page_token"] = page_token
            data = self._get("/im/v1/messages", params=params)
            payload = data.get("data") or {}
            for item in payload.get("items") or []:
                if not isinstance(item, Mapping):
                    continue
                message_id = str(item.get("message_id") or "")
                if message_id and message_id in seen:
                    continue
                if message_id:
                    seen.add(message_id)
                items.append(dict(item))
            pages += 1
            page_token = str(payload.get("page_token") or "")
            if not payload.get("has_more") or not page_token:
                break
        return items

    # ------------------------------------------------------------------
    # 看板文件链接下载
    # ------------------------------------------------------------------
    @staticmethod
    def _response_snippet(response: Any, limit: int = 200) -> str:
        try:
            raw = getattr(response, "raw", None)
            if raw is not None and hasattr(raw, "read"):
                try:
                    chunk = raw.read(limit, decode_content=True)
                except TypeError:
                    chunk = raw.read(limit)
            else:
                chunk = getattr(response, "content", b"") or b""
            if isinstance(chunk, str):
                text = chunk
            else:
                text = bytes(chunk[:limit]).decode("utf-8", "replace")
            return " ".join(text.split())[:limit]
        except Exception:
            try:
                text = str(getattr(response, "text", "") or "")
                return " ".join(text.split())[:limit]
            except Exception:
                return ""

    @classmethod
    def _failure_detail(
        cls, url: str, status: int, response: Any
    ) -> str:
        parsed = urlparse(url)
        filename = unquote(os.path.basename(parsed.path))
        parts = ["HTTP %s" % status]
        if parsed.netloc:
            parts.append("host=%s" % parsed.netloc)
        if filename:
            parts.append("file=%s" % filename)
        headers = getattr(response, "headers", None) or {}
        for key in ("Server", "Via", "Content-Type"):
            try:
                value = headers.get(key)
            except Exception:
                value = None
            if value:
                parts.append("%s=%s" % (key, value))
        snippet = cls._response_snippet(response)
        if snippet:
            parts.append("body=%s" % snippet)
        return " ".join(parts)

    def download_url(self, url: str, save_path: str, *, timeout: int = DOWNLOAD_TIMEOUT) -> str:
        folder = os.path.dirname(os.path.abspath(save_path))
        if folder:
            os.makedirs(folder, exist_ok=True)
        failures: list[str] = []
        # 看板链接是静态文件地址；先匿名下载（带浏览器 UA），避免外网代理/
        # CDN 因 Bearer 头拒绝。若匿名返回 401/403，再带飞书鉴权重试一次。
        for use_auth in (False, True):
            headers = {
                "User-Agent": BROWSER_UA,
                "Accept": "application/octet-stream,*/*;q=0.8",
                "Referer": "https://www.feishu.cn/",
            }
            mode = "带鉴权" if use_auth else "匿名"
            if use_auth:
                try:
                    headers.update(self._auth_headers())
                except Exception as exc:
                    failures.append("%s获取飞书 token 失败：%s" % (mode, exc))
                    break
            try:
                response = self._session.get(
                    url,
                    headers=headers,
                    timeout=timeout,
                    stream=True,
                )
            except Exception as exc:
                failures.append(
                    "%s请求失败 host=%s：%s"
                    % (mode, urlparse(url).netloc, exc)
                )
                continue
            status = int(getattr(response, "status_code", 0) or 0)
            content_type = ""
            try:
                content_type = str(
                    (getattr(response, "headers", None) or {}).get(
                        "Content-Type"
                    )
                    or ""
                ).lower()
            except Exception:
                content_type = ""
            if status == 200 and "text/html" not in content_type:
                try:
                    with open(save_path, "wb") as stream:
                        for chunk in response.iter_content(chunk_size=65536):
                            if chunk:
                                stream.write(chunk)
                finally:
                    close = getattr(response, "close", None)
                    if callable(close):
                        close()
                if not os.path.isfile(save_path) or os.path.getsize(save_path) <= 0:
                    raise FeishuError("下载看板文件为空：%s" % save_path)
                return save_path
            if status == 200 and "text/html" in content_type:
                failures.append(
                    "%s %s（返回 HTML 而非 xlsx，可能被代理/登录页拦截）"
                    % (mode, self._failure_detail(url, status, response))
                )
            else:
                failures.append(
                    "%s %s" % (mode, self._failure_detail(url, status, response))
                )
            close = getattr(response, "close", None)
            if callable(close):
                close()
            if status not in (401, 403):
                break
        raise FeishuError(
            "下载看板文件失败：%s（若为 HTTP 403，常见原因是外网网络/代理拦截该"
            "下载域名，或看板卡片链接过期；卡片标注有效期24小时）"
            % ("；".join(failures) if failures else "未知错误")
        )

    # ------------------------------------------------------------------
    # Wiki 共享文档
    # ------------------------------------------------------------------
    def get_wiki_node(self, wiki_token: str) -> dict[str, Any]:
        data = self._get("/wiki/v2/spaces/get_node", params={"token": wiki_token})
        node = (data.get("data") or {}).get("node") or {}
        if not isinstance(node, Mapping) or not node.get("obj_token"):
            raise FeishuError("飞书 wiki 节点未返回 obj_token：%r" % (wiki_token,))
        return dict(node)

    # ------------------------------------------------------------------
    # Drive 导出任务
    # ------------------------------------------------------------------
    def create_export_task(
        self,
        token: str,
        *,
        doc_type: str = "sheet",
        file_extension: str = "xlsx",
    ) -> str:
        data = self._post(
            "/drive/v1/export_tasks",
            body={
                "file_extension": file_extension,
                "token": token,
                "type": doc_type,
            },
        )
        ticket = str((data.get("data") or {}).get("ticket") or "").strip()
        if not ticket:
            raise FeishuError("飞书创建导出任务未返回 ticket")
        return ticket

    def get_export_task_result(self, ticket: str, token: str) -> dict[str, Any]:
        data = self._get(
            "/drive/v1/export_tasks/%s" % ticket,
            params={"token": token},
        )
        result = (data.get("data") or {}).get("result") or {}
        return dict(result) if isinstance(result, Mapping) else {}

    def download_export_file(self, file_token: str, save_path: str) -> str:
        url = self._base_url + "/drive/v1/export_tasks/file/%s/download" % file_token
        folder = os.path.dirname(os.path.abspath(save_path))
        if folder:
            os.makedirs(folder, exist_ok=True)
        try:
            response = self._session.get(
                url,
                headers={"Authorization": "Bearer " + self.get_access_token()},
                timeout=DOWNLOAD_TIMEOUT,
                stream=True,
            )
        except Exception as exc:
            raise FeishuError("下载飞书导出文件失败：%s" % exc) from exc
        status = int(getattr(response, "status_code", 0) or 0)
        if status != 200:
            raise FeishuError("下载飞书导出文件失败：HTTP %s" % status)
        try:
            with open(save_path, "wb") as stream:
                for chunk in response.iter_content(chunk_size=65536):
                    if chunk:
                        stream.write(chunk)
        finally:
            close = getattr(response, "close", None)
            if callable(close):
                close()
        if not os.path.isfile(save_path) or os.path.getsize(save_path) <= 0:
            raise FeishuError("飞书导出文件为空：%s" % save_path)
        return save_path

    def export_sheet(
        self,
        token: str,
        save_path: str,
        *,
        doc_type: str = "sheet",
        poll_interval: float = 2.0,
        max_polls: int = 30,
    ) -> str:
        ticket = self.create_export_task(token, doc_type=doc_type)
        for _ in range(max(1, int(max_polls or 1))):
            result = self.get_export_task_result(ticket, token)
            status = result.get("job_status")
            if status == 0:
                file_token = str(result.get("file_token") or "").strip()
                if not file_token:
                    raise FeishuError("飞书导出任务成功但未返回 file_token")
                return self.download_export_file(file_token, save_path)
            if status in (None, 1, "0", "1"):
                time.sleep(max(0.0, float(poll_interval or 0)))
                continue
            raise FeishuError(
                "飞书导出任务失败：job_status=%s %s"
                % (status, result.get("job_error_msg") or "")
            )
        raise FeishuError("飞书导出任务超时（%s 次轮询）" % max_polls)

    # ------------------------------------------------------------------
    # Sheets API（导出任务不可用时的回退）
    # ------------------------------------------------------------------
    def get_spreadsheet_meta(self, token: str) -> dict[str, Any]:
        data = self._get("/sheets/v2/spreadsheets/%s/metainfo" % token)
        meta = data.get("data") or {}
        return dict(meta) if isinstance(meta, Mapping) else {}

    def get_sheet_values(
        self,
        token: str,
        sheet_id: str,
        row_count: int,
        *,
        col_end: str = "I",
    ) -> list[list[Any]]:
        rows = int(row_count or 0)
        if rows <= 0:
            return []
        range_ref = "%s!A1:%s%d" % (sheet_id, col_end, rows)
        data = self._get(
            "/sheets/v2/spreadsheets/%s/values/%s" % (token, range_ref),
            timeout=120,
        )
        value_range = (data.get("data") or {}).get("valueRange") or {}
        values = value_range.get("values") or []
        return [list(row) if isinstance(row, (list, tuple)) else [] for row in values]


# -----------------------------------------------------------------------
# 消息卡片解析
# -----------------------------------------------------------------------
def _walk_strings(node: Any) -> Iterator[str]:
    if isinstance(node, str):
        yield node
    elif isinstance(node, Mapping):
        for value in node.values():
            yield from _walk_strings(value)
    elif isinstance(node, (list, tuple)):
        for value in node:
            yield from _walk_strings(value)


_URL_RE = re.compile(r"https?://[^\s\"'<>\\]+")


def _iter_urls(content: Any) -> Iterator[str]:
    parsed: Any = content
    if isinstance(content, str):
        try:
            parsed = json.loads(content)
        except (TypeError, ValueError):
            parsed = content
    seen: set[str] = set()
    for text in _walk_strings(parsed):
        for match in _URL_RE.finditer(text):
            url = match.group(0).rstrip(".,)")
            if url and url not in seen:
                seen.add(url)
                yield url


def _filename_from_url(url: str) -> str:
    path = urlparse(url).path
    return unquote(os.path.basename(path))


def extract_table1_candidates(messages: Iterable[Mapping[str, Any]]) -> list[dict[str, Any]]:
    """从群消息中提取「查看数据明细」看板文件链接候选。"""
    from sudi_rpa.scenarios.fz_101._const import TABLE1_FILENAME_RE
    from sudi_rpa.scenarios.fz_101._dates import date_from_ms, ymd_from_compact

    out: list[dict[str, Any]] = []
    for message in messages or []:
        if not isinstance(message, Mapping):
            continue
        if str(message.get("msg_type") or "").strip() != "interactive":
            continue
        body = message.get("body") or {}
        content = body.get("content") if isinstance(body, Mapping) else ""
        send_day = date_from_ms(message.get("create_time"))
        if send_day is None:
            continue
        try:
            create_time = int(str(message.get("create_time")).strip())
        except (TypeError, ValueError):
            create_time = 0
        message_id = str(message.get("message_id") or "")
        for url in _iter_urls(content):
            filename = _filename_from_url(url)
            match = TABLE1_FILENAME_RE.match(filename)
            if not match:
                continue
            out.append(
                {
                    "message_id": message_id,
                    "create_time": create_time,
                    "send_date": send_day.isoformat(),
                    "file_name": filename,
                    "file_date": ymd_from_compact(match.group("date")),
                    "url": url,
                }
            )
    return out


def select_table1_candidate(
    candidates: Iterable[Mapping[str, Any]],
    *,
    message_date: str = "",
    data_date: str = "",
) -> dict[str, Any] | None:
    """选择目标看板文件：按消息发送日（前一日）或按数据日期，取最晚版本。"""
    pool = [dict(item) for item in (candidates or []) if isinstance(item, Mapping)]
    if data_date:
        pool = [item for item in pool if item.get("file_date") == data_date]
    elif message_date:
        pool = [item for item in pool if item.get("send_date") == message_date]
    if not pool:
        return None
    return max(
        pool,
        key=lambda item: (
            int(item.get("create_time") or 0),
            str(item.get("message_id") or ""),
        ),
    )


# -----------------------------------------------------------------------
# Sheets API 回退：把包含目标日期的 sheet 保存为本地 xlsx
# -----------------------------------------------------------------------
def _api_date_text(value: Any) -> str:
    from openpyxl.utils.datetime import from_excel
    from sudi_rpa.scenarios.fz_101._dates import normalize_date_text, parse_iso_date

    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date)):
        return parse_iso_date(value).isoformat() if parse_iso_date(value) else ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value).date().isoformat()
        except Exception:
            return ""
    return normalize_date_text(value)


def _api_cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def fetch_sheet_workbook_by_date(
    client: FeishuClient,
    obj_token: str,
    target_date: str,
    save_path: str,
) -> dict[str, Any]:
    """用 Sheets API 读取包含 ``target_date`` 的派送地址错误 sheet，写成本地 xlsx。

    仅取 A:I（清洗所需列），数值日期按 Excel 序列转换成 datetime。
    sheet 从后往前（最新在前）查找，命中即返回。
    """
    from openpyxl import Workbook
    from openpyxl.utils.datetime import from_excel

    meta = client.get_spreadsheet_meta(obj_token)
    sheets = [dict(item) for item in (meta.get("sheets") or []) if isinstance(item, Mapping)]
    sheets.sort(key=lambda item: int(item.get("index") or 0), reverse=True)
    tried: list[str] = []
    for sheet in sheets:
        title = str(sheet.get("title") or "")
        if not title.startswith("派送地址错误"):
            continue
        sheet_id = str(sheet.get("sheetId") or sheet.get("sheet_id") or "")
        row_count = int(sheet.get("rowCount") or 0)
        if not sheet_id or row_count <= 1:
            continue
        values = client.get_sheet_values(obj_token, sheet_id, row_count)
        if len(values) < 2:
            tried.append("%s(空)" % title)
            continue
        header = [_api_cell_text(cell) for cell in values[0]]
        try:
            date_col = header.index("工单完结时间")
        except ValueError:
            date_col = 1
        matched = 0
        for row in values[1:]:
            if date_col < len(row) and _api_date_text(row[date_col]) == target_date:
                matched += 1
        if matched <= 0:
            tried.append("%s(无目标日期)" % title)
            continue
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = title[:31]
        for index, row in enumerate(values):
            out_row = []
            for col_index, cell in enumerate(row):
                col_name = header[col_index] if col_index < len(header) else ""
                if (
                    index > 0
                    and col_name in ("工单完结时间", "工单创建时间")
                    and isinstance(cell, (int, float))
                    and not isinstance(cell, bool)
                ):
                    try:
                        cell = from_excel(cell)
                    except Exception:
                        pass
                out_row.append(cell)
            worksheet.append(out_row)
        folder = os.path.dirname(os.path.abspath(save_path))
        if folder:
            os.makedirs(folder, exist_ok=True)
        workbook.save(save_path)
        workbook.close()
        return {
            "sheet": title,
            "matched": matched,
            "rows": len(values),
            "tried": tried,
            "source": "sheets_api",
        }
    raise FeishuError(
        "共享文档未找到包含 %s 的派送地址错误 sheet（已检查：%s）"
        % (target_date, "、".join(tried[-6:]) or "无候选 sheet")
    )
