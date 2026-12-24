# -*- coding: utf-8 -*-
"""GN-95 新一代寄递平台报表下载。

表1「混合收寄统计表」走服务端导出：
  POST /pkm-web/a/pkm/mixpostreport/queryList        （校验查询结果）
  POST /pkm-web/a/pkm/mixpostreport/queryListExport  （查询串在 URL，返回 xlsx）

表2「应集必集情况月报考核统计」查询后返回 HTML 结果页，「导出」由页面
jquery.table2excel 在浏览器本地生成 HTML 伪 xls（无服务端文件响应）：
  POST /report-web/a/report/urspcsshouldmust/result  （返回结果 HTML）
  按 table2excel 同规则生成未加工的原样 HTML `.xls` 落盘。

两个接口都经 ``platforms.xinyidai.download.page_request`` 在已登录页面内
发起同源 fetch（自动带 Cookie/免证书）。单表异常重试三次（需求 4.1）。
"""
from __future__ import annotations

import base64
import json
import os
import time
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import page_request, save_file
from sudi_rpa.scenarios.gn_95._const import (
    EXPORT_RETRY_TIMES,
    MIX_ADJUST_TYPE,
    MIX_ADJUST_TYPE_NAME,
    MIX_BASE_PRODUCT_NAME,
    MIX_BASE_PRODUCT_NO,
    MIX_DEFAULT_CITY_NAME,
    MIX_DEFAULT_COUNTY_NAME,
    MIX_DEFAULT_PROVINCE_NAME,
    MIX_EXPORT_PATH,
    MIX_EXPORT_TIMEOUT_SEC,
    MIX_LIST_TIMEOUT_SEC,
    MIX_PAGE_NO,
    MIX_PAGE_SIZE,
    MIX_QUERY_LEVEL,
    MIX_QUERY_LEVEL_NAME,
    MIX_QUERY_PATH,
    MIX_QUERY_TYPE,
    MIX_QUERY_TYPE_NAME,
    MIX_REPORT_PAGE,
    ORG_CODE,
    RETRY_PAUSE_SEC,
    SHOULD_BASE_PRODUCT_CODES,
    SHOULD_CYCLE_STATE,
    SHOULD_DISP_TYPE,
    SHOULD_FRESH_FLAG,
    SHOULD_IS_SCOPE_ALL,
    SHOULD_REPORT_PAGE,
    SHOULD_RESULT_PATH,
    SHOULD_RESULT_TIMEOUT_SEC,
    SHOULD_SCOPE_FLAGS,
    SHOULD_STATISTICS_TYPE,
    SHOULD_VOLUME_FLAG,
    SHOULD_WEIGHT_FLAGS,
)
from sudi_rpa.scenarios.gn_95._disk import (
    mix_date_range,
    mix_raw_path,
    previous_month_slash,
    remove_raw_table,
    should_date_range,
    should_raw_path,
)
from sudi_rpa.scenarios.gn_95._html_xls import save_html_xls
from sudi_rpa.scenarios.gn_95._report import (
    is_valid_mix_raw,
    is_valid_should_raw,
    validate_mix_raw,
    validate_should_raw,
)

_AJAX_HEADERS = {"X-Requested-With": "XMLHttpRequest"}


# ---------------------------------------------------------------------------
# 查询/导出参数（对齐网络录制 HAR）
# ---------------------------------------------------------------------------

def mix_query_params(data_date: str) -> dict[str, object]:
    """表1 查询条件（queryList 表单与 queryListExport 查询串共用）。"""
    start, end = mix_date_range(data_date)
    return {
        "queryType": MIX_QUERY_TYPE,
        "queryLevel": MIX_QUERY_LEVEL,
        "baseProductNo": MIX_BASE_PRODUCT_NO,
        "bizProductNo": "",
        "senderProvinceNo": "",
        "senderCityNo": "",
        "senderCountyNo": "",
        "orgDrdsCode": "",
        "adjustType": MIX_ADJUST_TYPE,
        "senderNo": "",
        "queryTypeName": MIX_QUERY_TYPE_NAME,
        "queryLevelName": MIX_QUERY_LEVEL_NAME,
        "baseProductName": MIX_BASE_PRODUCT_NAME,
        "bizProductName": "",
        "senderProvinceName": MIX_DEFAULT_PROVINCE_NAME,
        "senderCityName": MIX_DEFAULT_CITY_NAME,
        "senderCountyName": MIX_DEFAULT_COUNTY_NAME,
        "adjustTypeName": MIX_ADJUST_TYPE_NAME,
        "postDateStartStr": start,
        "postDateEndStr": end,
    }


def mix_list_form(data_date: str) -> dict[str, object]:
    """表1 queryList 分页表单（HAR: pageNo=1&pageSize=50）。"""
    form: dict[str, object] = {
        "pageNo": MIX_PAGE_NO,
        "pageSize": MIX_PAGE_SIZE,
    }
    form.update(mix_query_params(data_date))
    return form


def should_result_form(
    data_date: str, *, org_code: str = ORG_CODE
) -> dict[str, object]:
    """表2 result 查询表单（HAR 实测：省际+省内，0-1/1-2/2-3kg，符合尺寸）。"""
    start, end = should_date_range(data_date)
    return {
        "userProvinceCode": "",
        "userCityCode": "",
        "userOrgCode": (org_code or ORG_CODE).strip() or ORG_CODE,
        "isScopeAll": SHOULD_IS_SCOPE_ALL,
        "scopeFlag": list(SHOULD_SCOPE_FLAGS),
        "statisticsType": SHOULD_STATISTICS_TYPE,
        "baseProductCode": list(SHOULD_BASE_PRODUCT_CODES),
        "beginDateDay": start.replace("-", "/"),
        "endDateDay": end.replace("-", "/"),
        "dateMonth": previous_month_slash(data_date),
        "weightFlag": list(SHOULD_WEIGHT_FLAGS),
        "volumeFlag": SHOULD_VOLUME_FLAG,
        "freshFlag": SHOULD_FRESH_FLAG,
        "dispType": SHOULD_DISP_TYPE,
        "cycleState": SHOULD_CYCLE_STATE,
    }


# ---------------------------------------------------------------------------
# 页面操作 / 解码
# ---------------------------------------------------------------------------

def _web():
    from packages.webdriver import webClient

    return webClient


def _open_report_page(path: str) -> None:
    """切到目标报表页，保证同源 fetch 在当前页面上下文（失败不致命）。"""
    try:
        wc = _web()
        opener = getattr(wc, "open", None) or getattr(wc, "open_url", None)
        if not opener:
            raise RuntimeError("webClient 没有 open / open_url")
        opener(SERVER_BASE + path)
    except Exception as exc:  # noqa: BLE001
        slog.warning("GN-95 打开报表页失败（若壳已打开可忽略）：%s", exc)


def _decode_base64_text(content: str) -> str:
    if not content:
        raise ValueError("GN-95 平台响应为空")
    try:
        raw = base64.b64decode(content, validate=True)
    except Exception as exc:  # noqa: BLE001
        raise ValueError("GN-95 平台响应不是有效的 Base64：%s" % exc) from exc
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    for encoding in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


# ---------------------------------------------------------------------------
# 表1 混合收寄统计表
# ---------------------------------------------------------------------------

def parse_mix_list(payload_text: str) -> dict[str, Any]:
    """校验 queryList JSON：成功、合计行 + 31 个省份。"""
    try:
        payload = json.loads(payload_text)
    except ValueError as exc:
        raise ValueError(
            "GN-95 表1 queryList 返回非 JSON（疑似登录失效）：%s"
            % payload_text[:200]
        ) from exc
    if not isinstance(payload, dict):
        raise ValueError("GN-95 表1 queryList 返回格式异常")
    if str(payload.get("resCode") or "") != "A00001":
        raise ValueError(
            "GN-95 表1 queryList 查询失败：%s %s"
            % (payload.get("resCode"), payload.get("resMess"))
        )
    rows = payload.get("rows")
    if not isinstance(rows, list) or len(rows) < 32:
        raise ValueError(
            "GN-95 表1 queryList 返回行数不足：%s"
            % (len(rows) if isinstance(rows, list) else type(rows).__name__)
        )
    total_rows = [
        row
        for row in rows
        if isinstance(row, dict)
        and str(row.get("senderProvinceName") or "").strip() == "合计"
    ]
    if not total_rows:
        raise ValueError("GN-95 表1 queryList 返回缺少合计行")
    return payload


def _download_mix_once(data_date: str, dest: str) -> None:
    list_b64 = page_request(
        "POST",
        MIX_QUERY_PATH,
        form=mix_list_form(data_date),
        headers=_AJAX_HEADERS,
        fetch_timeout=MIX_LIST_TIMEOUT_SEC,
    )
    parse_mix_list(_decode_base64_text(list_b64))

    export_b64 = page_request(
        "POST",
        MIX_EXPORT_PATH,
        params=mix_query_params(data_date),
        form={},
        fetch_timeout=MIX_EXPORT_TIMEOUT_SEC,
    )
    save_file(dest, export_b64)
    reasons = validate_mix_raw(dest)
    if reasons:
        raise ValueError(
            "GN-95 表1 导出校验失败：%s" % "；".join(reasons)
        )


# ---------------------------------------------------------------------------
# 表2 应集必集情况月报考核统计
# ---------------------------------------------------------------------------

def validate_should_result_html(html_text: str, data_date: str = "") -> None:
    if "应集必集情况月报考核统计" not in (html_text or ""):
        raise ValueError("GN-95 表2 查询结果页标题不符（疑似登录失效）")
    if "应集邮件量" not in html_text or "集包百分比" not in html_text:
        raise ValueError("GN-95 表2 查询结果页缺少必需列")
    if "table2excel" not in html_text:
        raise ValueError("GN-95 表2 查询结果页缺少导出结果表")


def _download_should_once(
    data_date: str, dest: str, *, org_code: str
) -> None:
    result_b64 = page_request(
        "POST",
        SHOULD_RESULT_PATH,
        form=should_result_form(data_date, org_code=org_code),
        fetch_timeout=SHOULD_RESULT_TIMEOUT_SEC,
    )
    html_text = _decode_base64_text(result_b64)
    validate_should_result_html(html_text, data_date)
    save_html_xls(html_text, dest)
    reasons = validate_should_raw(dest, data_date)
    if reasons:
        raise ValueError(
            "GN-95 表2 导出校验失败：%s" % "；".join(reasons)
        )


# ---------------------------------------------------------------------------
# 对外的导出入口
# ---------------------------------------------------------------------------

def _download_with_retry(kind: str, data_date: str, folder: str, *, org_code: str) -> str:
    if kind == "mix":
        dest = mix_raw_path(folder, data_date)
        label = "表1 混合收寄统计表"
    elif kind == "should":
        dest = should_raw_path(folder, data_date)
        label = "表2 应集必集情况月报考核统计"
    else:
        raise ValueError("GN-95 未知原始表：%r" % kind)

    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "GN-95 下载 %s data_date=%s 第 %d/%d 次",
                label,
                data_date,
                attempt,
                EXPORT_RETRY_TIMES,
            )
            if kind == "mix":
                _download_mix_once(data_date, dest)
            else:
                _download_should_once(
                    data_date, dest, org_code=org_code
                )
            slog.info("GN-95 已落盘 %s：%s", label, dest)
            return dest
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            remove_raw_table(folder, kind, data_date)
            slog.warning(
                "GN-95 下载 %s 第 %d/%d 次失败：%s",
                label,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "GN-95 %s 连续 %d 次下载失败：%s"
        % (label, EXPORT_RETRY_TIMES, last_exc)
    ) from last_exc


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str = ORG_CODE,
) -> list[str]:
    """导出两张原始表；已有有效表跳过，缺失表单表重试三次。"""
    os.makedirs(folder, exist_ok=True)
    results: list[str] = []

    mix_path = mix_raw_path(folder, data_date)
    if is_valid_mix_raw(mix_path):
        slog.info("GN-95 表1 原始数据已存在且有效，跳过下载：%s", mix_path)
    else:
        _open_report_page(MIX_REPORT_PAGE)
        _download_with_retry(
            "mix", data_date, folder, org_code=org_code
        )
    results.append(mix_path)

    should_path = should_raw_path(folder, data_date)
    if is_valid_should_raw(should_path, data_date):
        slog.info("GN-95 表2 原始数据已存在且有效，跳过下载：%s", should_path)
    else:
        _open_report_page(SHOULD_REPORT_PAGE)
        _download_with_retry(
            "should", data_date, folder, org_code=org_code
        )
    results.append(should_path)
    return results
