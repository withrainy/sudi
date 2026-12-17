# -*- coding: utf-8 -*-
"""GN-36 新一代寄递平台：导出「客户量收分析报表(归属国内部)」三张原始表。

链路对齐网络录制（10.4.188.1.har）：
  POST /report-web2/a/report/ltgl/customerReceiveeProduct/result    ← 查询（返回 HTML 结果页）
  count > 60000:
    POST .../exportOss → JSON {"message": OSS 链接, "status": "success"} → 下载 CSV
  count <= 60000:
    POST .../export    → 直接返回 .xls 二进制

单表异常重试三次（需求 4.1 异常处理 1）。
"""
from __future__ import annotations

import base64
import json
import os
import re
import urllib.request

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.scenarios.gn_36._const import (
    BASE_PRODUCT_NAMES,
    EXPORT_FETCH_TIMEOUT,
    EXPORT_OSS_THRESHOLD,
    EXPORT_RETRY_TIMES,
    FXZB,
    IS_JCCP,
    IS_SHOW_DELIVERY,
    IS_SHOW_PROJECT,
    OSS_TIMEOUT_SEC,
    RAW_REQUIRED_HEADERS,
    REPORT_EXPORT,
    REPORT_EXPORT_OSS,
    REPORT_PAGE,
    REPORT_RESULT,
    REPORT_TYPE,
    SHOW_USER,
    STATISTICS_LEVEL,
    STATISTICS_TYPE,
    TABLE_BASE_PRODUCT_CODES,
    TABLE_KEYS,
)
from sudi_rpa.scenarios.gn_36._disk import (
    find_table_path,
    remove_table_files,
    report_month_bounds,
    report_month_compact,
    report_month_param,
    table_path,
)

_TOTAL_COUNT_RE = re.compile(r"总数\s*[:：]\s*([0-9,]+)\s*条")
_AJAX_HEADERS = {"X-Requested-With": "XMLHttpRequest"}


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        _web().open(SERVER_BASE + REPORT_PAGE)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("GN-36 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _decode_base64_text(b64_text: str) -> str:
    raw = base64.b64decode(b64_text, validate=True)
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    for encoding in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _base_product_name(codes: tuple[str, ...]) -> str:
    """基础产品名称串联（HAR：国内标准快递(11610)国内特快专递(11210)...）。"""
    return "".join(
        "%s(%s)" % (BASE_PRODUCT_NAMES.get(code, code), code)
        for code in codes
    )


def result_form(table_key: str, data_date: str) -> dict[str, object]:
    """POST result 查询表单（字段对齐 HAR）。"""
    codes = TABLE_BASE_PRODUCT_CODES[table_key]
    month = report_month_param(data_date)
    compact = report_month_compact(data_date)
    start, end = report_month_bounds(data_date)
    year = int(month[:4])
    return {
        "provinceOrgCode": "",
        "statisticsDateStart": compact,
        "statisticsDateEnd": compact,
        "tjrqStart": month,
        "tjrqEnd": month,
        "dateStart": start,
        "dateEnd": end,
        "monthdateStart": month,
        "monthdateEnd": month,
        "yeardateStart": str(year - 1),
        "yeardateEnd": str(year - 1),
        # 多选：doseq 编码为重复字段，与页面提交一致
        "baseProductNo": list(codes),
        "baseProductName": _base_product_name(codes),
        "customerCode": "",
        "customerPlan": "",
        "valueAddedServicesCode": "",
        "isUploaded": "",
        "isShowDelivery": IS_SHOW_DELIVERY,
        "projectType": "",
        "statisticsLevel": STATISTICS_LEVEL,
        "businessUnit": "",
        "statisticsType": STATISTICS_TYPE,
        # 页面单选框「是」的 value 为一个空格（HAR 表单编码后为 +）
        "isWlsx": " ",
        "isShowProject": IS_SHOW_PROJECT,
        "reportType": REPORT_TYPE,
        "fxzb": FXZB,
        "isjccp": IS_JCCP,
        "showUser": SHOW_USER,
    }


def export_form(table_key: str, data_date: str, count: int) -> dict[str, str]:
    """POST export / exportOss 导出表单（字段对齐 result 页 exportForm）。"""
    codes = TABLE_BASE_PRODUCT_CODES[table_key]
    month = report_month_param(data_date)
    compact = report_month_compact(data_date)
    return {
        "businessUnit": "",
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        "statisticsDateStart": compact,
        "statisticsDateEnd": compact,
        "tjrqStart": month,
        "tjrqEnd": month,
        "statisticsLevel": STATISTICS_LEVEL,
        "statisticsType": STATISTICS_TYPE,
        "reportType": REPORT_TYPE,
        "customerPlan": "",
        "isShowDelivery": IS_SHOW_DELIVERY,
        "deliveryCode1": "",
        "deliveryCode2": "",
        "deliveryCode3": "",
        "isjccp": IS_JCCP,
        # 导出接口用单个逗号串，不是重复字段
        "baseProductNo": ",".join(codes),
        "bizProductNo": "",
        "fxzb": FXZB,
        "showUser": SHOW_USER,
        "customerCode": "",
        "ccity": "",
        "ccountry": "",
        "drillDownCustomerNo": "",
        "isWlsx": "",
        "isShowProject": IS_SHOW_PROJECT,
        "senderNo": "",
        "valueAddedServicesCode": "",
        "projectType": "",
        "projectLevel": "",
        "oneProjectTypeCode": "",
        "twoProjectTypeCode": "",
        "keynoteProjectCode": "",
        "parentOrgCode": "",
        "isListDrillDown": "",
        "firstDrillDownLevel": "",
        "revertBusinessUnit": "",
        "revertProvinceOrgCode": "",
        "revertCityOrgCode": "",
        "revertDistrictOrgCode": "",
        "drillDownBusinessUnit": "",
        "drillDownProvinceOrgCode": "",
        "drillDownCityOrgCode": "",
        "drillDownDistrictOrgCode": "",
        "drillDownCode": "",
        "drillDownBaseProductNo": "",
        "drillDownBizProductNo": "",
        "drillDownProjectCustomerCode": "",
        "drillDownKeynoteProjectCode": "",
        "drillDownTwoProjectTypeCode": "",
        "drillDownOneProjectTypeCode": "",
        "count": str(max(0, int(count))),
    }


def parse_result_count(html: str) -> int:
    """从查询结果页解析「总数:N条」。"""
    match = _TOTAL_COUNT_RE.search(html or "")
    if not match:
        preview = re.sub(r"\s+", " ", (html or "")[:300])
        raise ValueError(
            "GN-36 查询结果页未找到「总数:N条」（疑似登录失效或页面异常）：%s"
            % preview
        )
    return int(match.group(1).replace(",", ""))


def _normalize_header(value: object) -> str:
    text = str(value or "")
    return re.sub(r"\s+", "", text).replace("（", "(").replace("）", ")")


def _headers_valid(headers: list[object]) -> bool:
    normalized = [_normalize_header(item) for item in headers]
    required = [_normalize_header(name) for name in RAW_REQUIRED_HEADERS]
    return all(name in normalized for name in required)


def _validate_csv(path: str) -> bool:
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
    for encoding in ("utf-8-sig", "gb18030"):
        # 只读文件头，末尾可能截断在 UTF-8 多字节字符中间；忽略截断残字节。
        text = head.decode(encoding, errors="ignore")
        if not text:
            continue
        lines = [line for line in text.splitlines() if line.strip()]
        if not lines:
            continue
        header = lines[0].split(",")
        if not _headers_valid(header):
            continue
        if len(lines) >= 2 or size > len(head):
            return True
    return False


def _validate_xls(path: str) -> bool:
    if not is_valid_download_file(path):
        return False
    try:
        sheet = XlsReader.open_sheet(path, 0)
        for row in range(min(sheet.nrows, 20)):
            headers = [
                sheet.cell_value(row, col) for col in range(sheet.ncols)
            ]
            if _headers_valid(headers):
                return True
    except Exception:
        return False
    return False


def validate_raw_table(path: str) -> bool:
    """校验原始表：文件存在、非登录 HTML，且表头包含需求要求的列。"""
    if not path or not os.path.isfile(path):
        return False
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return _validate_csv(path)
    if ext == ".xls":
        return _validate_xls(path)
    return is_valid_download_file(path)


# 兼容别名（对齐其它场景命名）。
is_valid_raw_table = validate_raw_table


def _download_oss_file(url: str, dest: str) -> None:
    """OSS 直链按块落盘（CSV 可达 30MB，不能经页面 fetch 再 base64 拉回）。"""
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    req = urllib.request.Request(url, headers={"User-Agent": "sudi_rpa/GN-36"})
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


def _export_oss(
    table_key: str,
    data_date: str,
    folder: str,
    count: int,
    *,
    timeout: int,
) -> str:
    b64 = page_request(
        "POST",
        REPORT_EXPORT_OSS,
        form=export_form(table_key, data_date, count),
        headers=_AJAX_HEADERS,
        fetch_timeout=timeout,
    )
    payload = json.loads(_decode_base64_text(b64))
    if not isinstance(payload, dict):
        raise ValueError("GN-36 exportOss 返回不是 JSON 对象")
    if str(payload.get("status") or "").lower() != "success":
        raise ValueError("GN-36 exportOss 失败：%s" % payload)
    url = str(payload.get("message") or "").strip()
    if not url.startswith("http"):
        raise ValueError("GN-36 exportOss 未返回有效 OSS 链接：%r" % payload)
    dest = table_path(folder, data_date, table_key, ext=".csv")
    _download_oss_file(url, dest)
    return dest


def _export_xls(
    table_key: str,
    data_date: str,
    folder: str,
    count: int,
    *,
    timeout: int,
) -> str:
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
        form=export_form(table_key, data_date, count),
        fetch_timeout=timeout,
    )
    dest = table_path(folder, data_date, table_key, ext=".xls")
    save_file(dest, b64)
    return dest


def _export_once(
    table_key: str,
    data_date: str,
    folder: str,
    *,
    timeout: int,
) -> str:
    # 1) 查询：取结果页总数，决定走 exportOss(CSV) 还是 export(xls)
    result_b64 = page_request(
        "POST",
        REPORT_RESULT,
        form=result_form(table_key, data_date),
        fetch_timeout=timeout,
    )
    count = parse_result_count(_decode_base64_text(result_b64))
    if count > EXPORT_OSS_THRESHOLD:
        return _export_oss(
            table_key, data_date, folder, count, timeout=timeout
        )
    return _export_xls(
        table_key, data_date, folder, count, timeout=timeout
    )


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str = "",
    keys: tuple[str, ...] | None = None,
) -> list[str]:
    """导出报告月所需三张原始表；单表异常重试三次，已有有效表跳过。"""
    os.makedirs(folder, exist_ok=True)
    wanted = tuple(keys or TABLE_KEYS)
    ordered = [key for key in wanted if key in TABLE_KEYS]
    opened = False
    saved: list[str] = []
    for table_key in ordered:
        existing = find_table_path(folder, data_date, table_key)
        if existing:
            slog.info("GN-36 表已存在且有效，跳过下载：%s", existing)
            saved.append(existing)
            continue
        if not opened:
            _open_list_page()
            opened = True
        timeout = int(EXPORT_FETCH_TIMEOUT.get(table_key) or 600)
        last_exc: Exception | None = None
        for attempt in range(1, EXPORT_RETRY_TIMES + 1):
            try:
                slog.info(
                    "GN-36 下载开始 表=%s 报告月=%s attempt=%d/%d folder=%s",
                    table_key,
                    report_month_param(data_date),
                    attempt,
                    EXPORT_RETRY_TIMES,
                    folder,
                )
                dest = _export_once(
                    table_key,
                    data_date,
                    folder,
                    timeout=timeout,
                )
                if not validate_raw_table(dest):
                    raise ValueError("导出文件校验失败：%s" % dest)
                slog.info("GN-36 下载成功 表=%s dest=%s", table_key, dest)
                saved.append(dest)
                last_exc = None
                break
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                slog.warning(
                    "GN-36 下载失败 表=%s attempt=%d/%d：%s",
                    table_key,
                    attempt,
                    EXPORT_RETRY_TIMES,
                    exc,
                )
                remove_table_files(folder, data_date, table_key)
        if last_exc is not None:
            raise RuntimeError(
                "GN-36 表「%s」下载失败（已重试 %d 次）：%s"
                % (table_key, EXPORT_RETRY_TIMES, last_exc)
            ) from last_exc
    return saved
