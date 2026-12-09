# -*- coding: utf-8 -*-
"""GN-34 新一代 KPI 报表：导出明细 CSV（exportOss → OSS 直链）。"""
from __future__ import annotations

import base64
import json
import os
import urllib.request

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import page_request
from sudi_rpa.scenarios.gn_34._const import (
    EXPORT_COUNT_TYPE,
    EXPORT_FETCH_TIMEOUT_DAILY,
    EXPORT_FETCH_TIMEOUT_MONTHLY,
    EXPORT_IS_ELIMINATE,
    EXPORT_PKP_SOURCE,
    EXPORT_RETRY_TIMES,
    REPORT_EXPORT_OSS,
    REPORT_LIST,
    REPORT_TOLIST,
)

_AJAX_HEADERS = {"X-Requested-With": "XMLHttpRequest"}


def _web():
    from packages.webdriver import webClient

    return webClient


def is_valid_detail_csv(path: str) -> bool:
    if not path or not os.path.isfile(path):
        return False
    try:
        if os.path.getsize(path) < 20:
            return False
        with open(path, "rb") as f:
            head = f.read(2048)
        if head.startswith(b"<!") or head.lstrip().startswith(b"<html"):
            return False
        text = head.decode("utf-8-sig", errors="ignore")
        return "邮件号" in text or "省份" in text
    except OSError:
        return False


def _decode_json_response(b64_text: str) -> dict:
    raw = base64.b64decode(b64_text, validate=True)
    payload = json.loads(raw.decode("utf-8-sig"))
    if not isinstance(payload, dict):
        raise ValueError("exportOss 返回不是 JSON 对象")
    return payload


def _download_oss_file(url: str, dest: str, *, timeout: int = 300) -> None:
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "sudi_rpa/GN-34"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = resp.read()
    if not data or len(data) < 20:
        raise ValueError("OSS 下载为空或过短")
    if data.lstrip().startswith(b"<!") or b"<html" in data[:512].lower():
        raise ValueError("OSS 响应疑似 HTML 页面")
    with open(dest, "wb") as f:
        f.write(data)


def _export_once(
    start: str,
    end: str,
    dest: str,
    *,
    fetch_timeout: int,
) -> None:
    _web().open(SERVER_BASE + REPORT_TOLIST)
    list_form = {
        "page": "1",
        "rows": "50",
        "provinceCode": "",
        "cityCode": "",
        "countType": EXPORT_COUNT_TYPE,
        "startMonth": "",
        "endMonth": "",
        "startDate": start,
        "endDate": end,
        "isEliminate": EXPORT_IS_ELIMINATE,
        "pkpSource": EXPORT_PKP_SOURCE,
    }
    page_request(
        "POST",
        REPORT_LIST,
        form=list_form,
        headers=_AJAX_HEADERS,
        fetch_timeout=fetch_timeout,
    )
    export_params = dict(list_form)
    b64 = page_request(
        "POST",
        REPORT_EXPORT_OSS,
        params=export_params,
        headers=_AJAX_HEADERS,
        fetch_timeout=fetch_timeout,
    )
    payload = _decode_json_response(b64)
    if str(payload.get("status") or "").lower() != "success":
        raise ValueError("exportOss 失败：%s" % payload)
    url = str(payload.get("message") or "").strip()
    if not url.startswith("http"):
        raise ValueError("exportOss 未返回有效 OSS 链接：%r" % payload)
    _download_oss_file(url, dest, timeout=max(fetch_timeout, 120))


def export_detail_csv(
    start: str,
    end: str,
    dest: str,
    *,
    monthly: bool,
) -> None:
    if is_valid_detail_csv(dest):
        slog.info("GN-34 导出跳过：CSV 已存在且有效 %s", dest)
        return
    fetch_timeout = (
        EXPORT_FETCH_TIMEOUT_MONTHLY if monthly else EXPORT_FETCH_TIMEOUT_DAILY
    )
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "GN-34 导出明细开始 attempt=%d/%d %s~%s → %s",
                attempt,
                EXPORT_RETRY_TIMES,
                start,
                end,
                dest,
            )
            _export_once(start, end, dest, fetch_timeout=fetch_timeout)
            if not is_valid_detail_csv(dest):
                raise ValueError("导出文件校验失败：%s" % dest)
            slog.info("GN-34 导出明细成功：%s", dest)
            return
        except Exception as exc:
            last_exc = exc
            slog.warning(
                "GN-34 导出明细失败 attempt=%d/%d：%s",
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
        "GN-34 导出明细失败（已重试 %d 次）：%s"
        % (EXPORT_RETRY_TIMES, last_exc)
    )