# -*- coding: utf-8 -*-
"""GN-37 原始 CSV：离线导出 → 轮询下载列表 → getUrl → OSS。"""
from __future__ import annotations

import base64
import datetime as dt
import html
import json
import os
import re
import time
import urllib.request
from dataclasses import dataclass

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.scenarios.gn_37._const import (
    ATTACHMENT_TOKEN,
    CLOCK_SKEW_SEC,
    CSV_HEADER_COLUMNS,
    EXPORT_GET_URL,
    EXPORT_LIST,
    EXPORT_OFFLINE,
    EXPORT_PAGE_NO,
    EXPORT_PAGE_SIZE,
    EXPORT_RETRY_TIMES,
    FETCH_TIMEOUT_SEC,
    FILE_TITLE,
    INST_NAME,
    LIST_PAGE_NO,
    LIST_PAGE_SIZE,
    LOWER_FLAG,
    MENU_NAME,
    ORG_CODE,
    ORG_LOWER,
    OSS_TIMEOUT_SEC,
    OVER_CONTRACT_PERIOD,
    POLL_INTERVAL_SEC,
    POLL_TIMEOUT_SEC,
    PRODUCT_NAME,
    REPORT_PAGE,
    SORT_TYPE,
)

_ROW_RE = re.compile(r'<tr class="lookrow">(.*?)</tr>', re.S)
_TD_RE = re.compile(r"<td\b[^>]*>(.*?)</td>", re.S)
_TAG_RE = re.compile(r"<[^>]+>")
_TIME_RE = re.compile(r"(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})")
_EXPORTS_RE = re.compile(r"exports\('([^']*)'\)")
_LIST_FORM = {
    "pageNo": LIST_PAGE_NO,
    "pageSize": LIST_PAGE_SIZE,
    "customerName": "",
    "orgName": "",
    "orgCode": "",
}


@dataclass(frozen=True)
class OfflineRow:
    exported_at: dt.datetime
    org_code: str
    menu: str
    file_title: str
    status: str
    attachment: str


def export_form(month: str) -> dict[str, str]:
    """与重录 HAR 一致的离线导出表单。month 形如 2026-12。"""
    text = (month or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}", text):
        raise ValueError("GN-37 月份必须是 YYYY-MM，收到 %r" % month)
    return {
        "pageNo": EXPORT_PAGE_NO,
        "pageSize": EXPORT_PAGE_SIZE,
        "instName": INST_NAME,
        "orgLower": ORG_LOWER,
        "instCode": ORG_CODE,
        "startDate": text,
        "overContractPeriod": OVER_CONTRACT_PERIOD,
        "sortType": SORT_TYPE,
        "productName": PRODUCT_NAME,
    }


def _cell_text(fragment: str) -> str:
    text = _TAG_RE.sub(" ", fragment or "")
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def _row_status(text: str) -> str:
    if "导出成功" in text:
        return "success"
    if "失败" in text:
        return "failed"
    return "pending"


def parse_offline_rows(page_html: str) -> list[OfflineRow]:
    rows: list[OfflineRow] = []
    for match in _ROW_RE.finditer(page_html or ""):
        block = match.group(1)
        cells = [_cell_text(piece) for piece in _TD_RE.findall(block)]
        if len(cells) < 6:
            continue
        time_match = _TIME_RE.search(cells[2])
        if not time_match:
            continue
        attachment_match = _EXPORTS_RE.search(block)
        rows.append(
            OfflineRow(
                exported_at=dt.datetime.strptime(
                    time_match.group(1), "%Y-%m-%d %H:%M:%S"
                ),
                org_code=cells[1],
                menu=cells[3],
                file_title=cells[4],
                status=_row_status(cells[5]),
                attachment=html.unescape(attachment_match.group(1))
                if attachment_match
                else "",
            )
        )
    return rows


def is_our_export(row: OfflineRow) -> bool:
    if row.org_code != ORG_CODE:
        return False
    if row.menu != MENU_NAME and row.file_title != FILE_TITLE:
        return False
    if row.attachment and ATTACHMENT_TOKEN not in row.attachment:
        return False
    return True


def choose_export_row(
    rows: list[OfflineRow],
    *,
    previous_latest: dt.datetime | None,
    triggered_at: dt.datetime,
) -> OfflineRow | None:
    """挑本次触发之后的最新一条本报表任务。没有新任务时返回 None。"""
    floor = triggered_at - dt.timedelta(seconds=CLOCK_SKEW_SEC)
    matched: list[OfflineRow] = []
    for row in rows:
        if not is_our_export(row):
            continue
        if previous_latest is not None:
            if row.exported_at <= previous_latest:
                continue
        elif row.exported_at < floor:
            continue
        matched.append(row)
    if not matched:
        return None
    return max(matched, key=lambda row: row.exported_at)


def is_valid_raw_csv(path: str) -> bool:
    """只看文件头。全量约 300MB，这里不逐行扫描。"""
    if not path or not os.path.isfile(path):
        return False
    try:
        size = os.path.getsize(path)
        if size < 20:
            return False
        with open(path, "rb") as handle:
            head = handle.read(65536)
    except OSError:
        return False
    probe = head.lstrip().lower()
    if probe.startswith((b"<!", b"<html", b"<?xml")) or b"<html" in probe[:512]:
        return False
    text = ""
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            text = head.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        return False
    lines = [line for line in text.splitlines() if line.strip()]
    if not lines:
        return False
    header = lines[0]
    if any(column not in header for column in CSV_HEADER_COLUMNS):
        return False
    if len(lines) >= 2:
        return True
    return size > len(head)


def _decode_text(b64_text: str) -> str:
    raw = base64.b64decode(b64_text, validate=True)
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("gb18030", errors="replace")


def _web_open(path: str) -> None:
    from packages.webdriver import webClient

    url = path if path.startswith("http") else SERVER_BASE + path
    opener = getattr(webClient, "open", None) or getattr(webClient, "open_url", None)
    if not opener:
        raise RuntimeError("webClient 没有 open / open_url")
    opener(url)


def _page_request(method: str, path: str, **kwargs) -> str:
    from sudi_rpa.platforms.xinyidai.download import page_request

    return page_request(method, path, fetch_timeout=FETCH_TIMEOUT_SEC, **kwargs)


def _latest_our_time(rows: list[OfflineRow]) -> dt.datetime | None:
    times = [row.exported_at for row in rows if is_our_export(row)]
    return max(times) if times else None


def _fetch_offline_rows() -> list[OfflineRow]:
    _web_open(EXPORT_LIST)
    b64 = _page_request("POST", EXPORT_LIST, form=_LIST_FORM)
    return parse_offline_rows(_decode_text(b64))


def _trigger_export(month: str) -> None:
    _web_open(REPORT_PAGE)
    b64 = _page_request(
        "POST",
        EXPORT_OFFLINE,
        params={"lowerFlag": LOWER_FLAG},
        form=export_form(month),
    )
    text = _decode_text(b64)
    if "cas/login" in text.lower() or "用户登录" in text[:2000]:
        raise RuntimeError("离线导出返回登录页，会话已失效")
    if MENU_NAME not in text and "exportOffline" not in text:
        raise RuntimeError("离线导出响应不像报表页")


def _file_url(attachment: str) -> str:
    if ATTACHMENT_TOKEN not in (attachment or ""):
        raise RuntimeError("下载附件路径不是欠费账龄月报：%s" % attachment)
    b64 = _page_request(
        "POST",
        EXPORT_GET_URL,
        form={"attachmentName": attachment},
    )
    payload = json.loads(_decode_text(b64))
    if not isinstance(payload, dict):
        raise RuntimeError("getUrl 返回不是 JSON 对象")
    url = str(payload.get("url") or "").strip()
    if not url.startswith("http"):
        raise RuntimeError("getUrl 未返回文件地址：%r" % payload)
    return url


def _download_oss(url: str, dest: str) -> None:
    """OSS 直链按块落盘。全量约 300MB，不能经页面 fetch 再 base64 拉回。"""
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    req = urllib.request.Request(url, headers={"User-Agent": "sudi_rpa/GN-37"})
    try:
        with urllib.request.urlopen(req, timeout=OSS_TIMEOUT_SEC) as resp, open(
            partial, "wb"
        ) as handle:
            while True:
                chunk = resp.read(1024 * 1024)
                if not chunk:
                    break
                handle.write(chunk)
        os.replace(partial, dest)
    except Exception:
        if os.path.isfile(partial):
            try:
                os.remove(partial)
            except OSError:
                pass
        raise
    if not is_valid_raw_csv(dest):
        try:
            os.remove(dest)
        except OSError:
            pass
        raise RuntimeError("下载文件校验失败：%s" % dest)


def _wait_new_export(
    previous_latest: dt.datetime | None,
    triggered_at: dt.datetime,
) -> OfflineRow:
    deadline = time.time() + POLL_TIMEOUT_SEC
    while True:
        rows = _fetch_offline_rows()
        row = choose_export_row(
            rows,
            previous_latest=previous_latest,
            triggered_at=triggered_at,
        )
        waited = int(POLL_TIMEOUT_SEC - max(0, deadline - time.time()))
        if row is None:
            slog.info("GN-37 等待离线导出：已等待 %ss，列表尚无新任务", waited)
        elif row.status == "failed":
            raise RuntimeError(
                "离线导出失败 menu=%s at=%s" % (row.menu, row.exported_at)
            )
        elif row.status == "success" and row.attachment:
            slog.info(
                "GN-37 离线导出完成 at=%s attachment=%s",
                row.exported_at,
                row.attachment,
            )
            return row
        else:
            slog.info(
                "GN-37 等待离线导出：已等待 %ss status=%s at=%s",
                waited,
                row.status,
                row.exported_at,
            )
        if time.time() >= deadline:
            raise TimeoutError(
                "离线导出超过 %ss 仍未成功" % POLL_TIMEOUT_SEC
            )
        time.sleep(POLL_INTERVAL_SEC)


def _export_once(month: str, dest: str) -> str:
    existing = _fetch_offline_rows()
    previous_latest = _latest_our_time(existing)
    triggered_at = dt.datetime.now()
    slog.info(
        "GN-37 提交离线导出 month=%s lowerFlag=%s org=%s previous=%s",
        month,
        LOWER_FLAG,
        ORG_CODE,
        previous_latest.isoformat(sep=" ") if previous_latest else "-",
    )
    _trigger_export(month)
    row = _wait_new_export(previous_latest, triggered_at)
    url = _file_url(row.attachment)
    _download_oss(url, dest)
    return row.attachment


def export_raw_csv(month: str, dest: str) -> str:
    """下载原始 CSV 到 dest。已有有效文件则直接返回。返回附件路径（跳过时为空）。"""
    if is_valid_raw_csv(dest):
        slog.info("GN-37 原始 CSV 已存在，跳过导出 %s", dest)
        return ""
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "GN-37 下载原始表 第 %d/%d 次 month=%s → %s",
                attempt,
                EXPORT_RETRY_TIMES,
                month,
                dest,
            )
            attachment = _export_once(month, dest)
            slog.info("GN-37 原始 CSV 已落盘 %s", dest)
            return attachment
        except Exception as exc:
            last_exc = exc
            slog.warning(
                "GN-37 下载原始表失败 第 %d/%d 次：%s",
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if os.path.isfile(dest):
                try:
                    os.remove(dest)
                except OSError:
                    pass
    raise RuntimeError(
        "GN-37 下载原始表失败（已重试 %d 次）：%s" % (EXPORT_RETRY_TIMES, last_exc)
    )
