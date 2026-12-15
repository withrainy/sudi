# -*- coding: utf-8 -*-
"""YG-91 取数接口：重点业务邮件监控（汇总/明细）+ 违规投交包裹柜自提点详情。

链路对齐网络录制（10.4.188.1）：
  汇总：POST keyMailDlvMonitor/result → POST keyMailDlvMonitor/export
  明细：POST keyMailDlvMonitor/result（statisticsLevel=01，取未妥投总数）
        → GET keyMailDlvMonitor/detailedMail → POST keyMailDlvMonitor/detailMailExport
  违规：POST violationpackagemail/result
        → GET violationpackagemail/detailedMail → POST 详情导出（页面 JS/表单发现）

明细数据不逐省点击下载：一次导出全部省份（按投递省区分），本地再按投递省汇总。
"""
from __future__ import annotations

import base64
import datetime as dt
import os
import re
from html.parser import HTMLParser
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.scenarios.yg_91._const import (
    DETAIL_PRODUCTS,
    DETAIL_STATISTICS_LEVEL,
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    LETTER_PRODUCTS,
    QUERY_BUSINESS_UNIT,
    QUERY_ORG_LEVEL,
    REPORT_DETAIL_EXPORT,
    REPORT_DETAIL_PAGE,
    REPORT_EXPORT,
    REPORT_LIST,
    REPORT_RESULT,
    STUDENT_PRODUCTS,
    SUMMARY_STATISTICS_LEVEL,
    SUMMARY_STATISTICS_TYPE,
    TABLE_DETAIL,
    TABLE_KINDS,
    TABLE_LETTER,
    TABLE_STUDENT,
    TABLE_VIOLATION,
    VIOLATION_DETAIL_EXPORT_FALLBACKS,
    VIOLATION_DETAIL_PAGE,
    VIOLATION_IS_DETAIL,
    VIOLATION_LIST,
    VIOLATION_RESULT,
    VIOLATION_SELF_TYPE,
    VIOLATION_STATISTICS_LEVEL,
    VIOLATION_STATISTICS_TYPE,
)
from sudi_rpa.scenarios.yg_91._disk import (
    summary_window,
    table_path,
    violation_window,
)

# 违规接口产品顺序对齐 HAR：国内录取通知书文件、学生档案物品、学生档案文件
_VIOLATION_PRODUCTS = (
    LETTER_PRODUCTS[0],
    STUDENT_PRODUCTS[0],
    STUDENT_PRODUCTS[1],
)


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page(path: str, label: str) -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        _web().open(SERVER_BASE + path)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("YG-91 打开%s报表页失败（若壳已打开可忽略）: %s", label, exc)


def _decode_page(base64_content: str) -> str:
    """解码 page_request 返回的 Base64 HTML。"""
    if not base64_content:
        return ""
    raw = base64.b64decode(base64_content)
    for encoding in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _aux_date_fields(end_dash: str) -> dict[str, str]:
    """页面同时提交月/年占位字段：取结束日期的上个月/上一年，对齐 HAR。"""
    end = dt.date.fromisoformat(end_dash[:10])
    prev_month_last = end.replace(day=1) - dt.timedelta(days=1)
    return {
        "monthdateStart": prev_month_last.strftime("%Y-%m"),
        "monthdateEnd": prev_month_last.strftime("%Y-%m"),
        "yeardateStart": str(end.year - 1),
        "yeardateEnd": str(end.year - 1),
    }


def _product_names(products) -> str:
    return ",".join(name for _code, name in products)


def _product_codes(products) -> list[str]:
    return [code for code, _name in products]


def _product_codes_csv(products) -> str:
    return ",".join(_product_codes(products))


# ---------------- 重点业务邮件监控：汇总表 ----------------

def _summary_result_form(
    org_code: str,
    products,
    start: str,
    end: str,
    *,
    statistics_level: str = SUMMARY_STATISTICS_LEVEL,
) -> dict[str, Any]:
    form: dict[str, Any] = {
        "aggreementCustomerNo": "",
        "buOrgCode": org_code,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "dateStart": start,
        "dateEnd": end,
        "bizProductName": _product_names(products),
        # 多选：doseq 编码为重复字段，与 HAR 一致
        "bizProductNo": _product_codes(products),
        "productReachArea": "",
        "statisticsLevel": statistics_level,
        "businessUnit": QUERY_BUSINESS_UNIT,
        "statisticsType": SUMMARY_STATISTICS_TYPE,
        "yjzl": "",
        "isMailsProduct": "1",
        "valueAddedServicesCode": "",
        "planName": "",
        "planCode": "",
        "indexType": "1",
        "projectType": "",
        "reportType": "1",
    }
    form.update(_aux_date_fields(end))
    return form


def _summary_export_form(
    org_code: str,
    products,
    start: str,
    end: str,
    count: int,
) -> dict[str, Any]:
    return {
        "businessUnit": QUERY_BUSINESS_UNIT,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        # 导出接口用单个逗号串，不是重复字段
        "bizProductNo": _product_codes_csv(products),
        "productReachArea": "",
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "statisticsType": SUMMARY_STATISTICS_TYPE,
        "statisticsLevel": SUMMARY_STATISTICS_LEVEL,
        "reportType": "1",
        "yjzl": "",
        "isMailsProduct": "1",
        "projectCode": "",
        "projectName": "",
        "industryTypeNo": "",
        "aggreementCustomerNo": "",
        "valueAddedServicesCode": "",
        "projectType": "",
        "projectLevel": "",
        "oneProjectTypeCode": "",
        "twoProjectTypeCode": "",
        "keynoteProjectCode": "",
        "senderNo": "",
        "indexType": "1",
        "planCode": "",
        "planName": "",
        "drillDownBusinessUnit": "",
        "drillDownProvinceOrgCode": "",
        "drillDownCityOrgCode": "",
        "drillDownDistrictOrgCode": "",
        "drillDownCode": "",
        "parentOrgCode": "",
        "firstDrillDownLevel": "",
        "isListDrillDown": "",
        "revertBusinessUnit": "",
        "revertProvinceOrgCode": "",
        "revertCityOrgCode": "",
        "revertDistrictOrgCode": "",
        "count": str(count),
    }


def _parse_count_from_html(text: str) -> int | None:
    """从结果页解析隐藏 ``count`` 或「总数:N条」。"""
    if not text:
        return None
    for tag in re.findall(r"<input\b[^>]*>", text, re.I):
        if not re.search(r"""\b(?:name|id)=["']count["']""", tag, re.I):
            continue
        value = re.search(r"""\bvalue=["']([^"']*)["']""", tag, re.I)
        if value:
            digits = value.group(1).replace(",", "").strip()
            if digits.isdigit():
                return int(digits)
    m = re.search(r"总数\s*[：:]\s*([0-9,]+)\s*条", text)
    if m:
        digits = m.group(1).replace(",", "")
        if digits.isdigit():
            return int(digits)
    return None


def _parse_detail_count_from_result_html(text: str) -> int | None:
    """从汇总结果页「未妥投总量」列的 detailedMail(...) 调用取明细总数。"""
    if not text:
        return None
    for m in re.finditer(r"detailedMail\(([^)]*)\)", text):
        args = [item.strip().strip("'\"") for item in m.group(1).split(",")]
        if len(args) >= 7 and args[6] == "all":
            last = args[-1].strip()
            if last.isdigit():
                return int(last)
    return None


def _fetch_summary_table(
    kind: str,
    products,
    data_date: str,
    dest: str,
    *,
    org_code: str,
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(kind) or 300)
    start, end = summary_window(data_date)
    result = page_request(
        "POST",
        REPORT_RESULT,
        form=_summary_result_form(org_code, products, start, end),
        fetch_timeout=timeout,
    )
    html = _decode_page(result)
    count = _parse_count_from_html(html)
    if count is None:
        slog.warning("YG-91 汇总结果页未解析到 count，使用上界导出：kind=%s", kind)
        count = 100000
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
        form=_summary_export_form(org_code, products, start, end, count),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


# ---------------- 重点业务邮件监控：全部省份明细 ----------------

def _detail_get_params(
    org_code: str, start: str, end: str, count: int
) -> dict[str, Any]:
    return {
        "drillDownBusinessUnit": "",
        "drillDownProvinceOrgCode": "",
        "drillDownCityOrgCode": "",
        "drillDownDistrictOrgCode": "",
        "drillDownCode": "",
        "drillDownEmployeeCode": "",
        "nondlvReason": "all",
        "projectCode": "",
        "projectName": "",
        "industryTypeNo": "",
        "aggreementCustomerNo": "",
        "valueAddedServicesCode": "",
        "projectType": "",
        "projectLevel": "",
        "oneProjectTypeCode": "",
        "twoProjectTypeCode": "",
        "keynoteProjectCode": "",
        "senderNo": "",
        "count": str(count),
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "reportType": "1",
        "isMailsProduct": "1",
        "bizProductNo": _product_codes_csv(DETAIL_PRODUCTS),
        "productReachArea": "",
        "yjzl": "",
        "statisticsType": SUMMARY_STATISTICS_TYPE,
        "statisticsLevel": DETAIL_STATISTICS_LEVEL,
        "businessUnit": QUERY_BUSINESS_UNIT,
        "indexType": "1",
        "planCode": "",
        "planName": "",
    }


def _detail_export_form(
    org_code: str,
    start: str,
    end: str,
    count: int,
    *,
    user_id: str,
    data_date: str,
) -> dict[str, Any]:
    watermark = "%s_%s" % ((user_id or "").strip(), data_date)
    return {
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "productReachArea": "",
        "nondlvReason": "all",
        "businessUnit": QUERY_BUSINESS_UNIT,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        "bizProductNo": _product_codes_csv(DETAIL_PRODUCTS),
        "statisticsType": SUMMARY_STATISTICS_TYPE,
        "statisticsLevel": DETAIL_STATISTICS_LEVEL,
        "reportType": "1",
        "yjzl": "",
        "projectCode": "",
        "projectName": "",
        "industryTypeNo": "",
        "aggreementCustomerNo": "",
        "valueAddedServicesCode": "",
        "projectType": "",
        "projectLevel": "",
        "oneProjectTypeCode": "",
        "twoProjectTypeCode": "",
        "keynoteProjectCode": "",
        "senderNo": "",
        "indexType": "1",
        "text": watermark,
        "count": str(count),
        "planCode": "",
        "planName": "",
        "drillDownBusinessUnit": "",
        "drillDownProvinceOrgCode": "",
        "drillDownCityOrgCode": "",
        "drillDownDistrictOrgCode": "",
        "drillDownCode": "",
        "parentOrgCode": "",
        "drillDownEmployeeCode": "",
    }


def _fetch_detail_table(
    data_date: str,
    dest: str,
    *,
    org_code: str,
    user_id: str = "",
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(TABLE_DETAIL) or 300)
    start, end = summary_window(data_date)
    # 1) 按总部汇总结果页：拿「未妥投总量」对应的明细总数
    result = page_request(
        "POST",
        REPORT_RESULT,
        form=_summary_result_form(
            org_code,
            DETAIL_PRODUCTS,
            start,
            end,
            statistics_level=DETAIL_STATISTICS_LEVEL,
        ),
        fetch_timeout=timeout,
    )
    html = _decode_page(result)
    count = _parse_detail_count_from_result_html(html)
    if count is None:
        if "detailedMail" not in html:
            count = 0
        else:
            slog.warning("YG-91 明细总数解析失败，按 0 处理（result 页含 detailedMail）")
            count = 0
    # 2) GET 明细页（写入导出所需会话状态）
    detail_html = _decode_page(
        page_request(
            "GET",
            REPORT_DETAIL_PAGE,
            params=_detail_get_params(org_code, start, end, count),
            fetch_timeout=timeout,
        )
    )
    if not detail_html.strip():
        raise RuntimeError("YG-91 明细页返回空 HTML")
    # 3) POST 导出明细
    b64 = page_request(
        "POST",
        REPORT_DETAIL_EXPORT,
        form=_detail_export_form(
            org_code,
            start,
            end,
            count,
            user_id=user_id,
            data_date=data_date,
        ),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


# ---------------- 违规投交包裹柜自提点详情 ----------------

def _violation_result_form(
    org_code: str, start: str, end: str
) -> dict[str, Any]:
    form: dict[str, Any] = {
        "buOrgCode": org_code,
        "orgLevel": QUERY_ORG_LEVEL,
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "dateStart": start,
        "dateEnd": end,
        "bizProductNo": _product_codes(_VIOLATION_PRODUCTS),
        "selfType": VIOLATION_SELF_TYPE,
        "statisticsLevel": VIOLATION_STATISTICS_LEVEL,
        "businessUnit": QUERY_BUSINESS_UNIT,
        "statisticsType": VIOLATION_STATISTICS_TYPE,
        "isDetail": VIOLATION_IS_DETAIL,
        "core": "",
        "planName": "",
        "planCode": "",
        "isVillageUle": "",
        "isDate": "0",
        "isBrand": "0",
        "reportType": "1",
    }
    form.update(_aux_date_fields(end))
    return form


def _violation_detail_params(
    org_code: str, start: str, end: str, *, default_count: str = ""
) -> dict[str, Any]:
    """构建 violationpackagemail/detailedMail 页面查询参数（对齐页面 JS）。"""
    return {
        "currentCode": "",
        "currentEmployeeCode": "",
        "orgLevel": QUERY_ORG_LEVEL,
        "businessUnit": QUERY_BUSINESS_UNIT,
        "buOrgCode": org_code,
        "buOrgName": "",
        "provinceOrgCode": "",
        "provinceOrgName": "",
        "cityOrgCode": "",
        "cityOrgName": "",
        "districtOrgCode": "",
        "districtOrgName": "",
        "code": "",
        "nameCn": "",
        "employeeCode": "",
        "employeeName": "",
        "dlvRoadseg": "",
        "countryCode": "",
        "countryName": "",
        "isCountry": "",
        "ecommerceNo": "",
        "ecommerceName": "",
        "isEcommerce": "",
        "customerNo": "",
        "customerName": "",
        "isCustomer": "",
        "baseProductNo": "",
        "baseProductName": "",
        "isBaseProduct": "",
        "bizProductNo": _product_codes_csv(_VIOLATION_PRODUCTS),
        "bizProductName": "",
        "isBizProduct": "",
        "mailsProductCode": "",
        "mailsProductName": "",
        "isMailsProduct": "",
        "tjrqStart": start,
        "tjrqEnd": end,
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "statisticsLevel": VIOLATION_STATISTICS_LEVEL,
        "statisticsType": VIOLATION_STATISTICS_TYPE,
        "reportType": "1",
        "drillDownBusinessUnit": "",
        "drillDownProvinceOrgCode": "",
        "drillDownCityOrgCode": "",
        "drillDownDistrictOrgCode": "",
        "drillDownCode": "",
        "drillDownEmployeeCode": "",
        "selfTakeOrgNo": "",
        "isOssExport": "0",
        "isDate": "0",
        "isBrand": "0",
        "isVillageUle": "",
        "yjzl": "",
        "core": "",
        "violationType": "",
        "selfPickupNetworkBrandCode": "",
        "selfPickupNetworkTypeCode": "",
        "ptDate": "",
        "drillDownStatisticsDate": "",
        "isDetail": VIOLATION_IS_DETAIL,
        "drillDownCustomerNo": "",
        "brand": "",
        "bs": "",
        "selfType": VIOLATION_SELF_TYPE,
        "planCode": "",
        "planName": "",
    }


class _InputParser(HTMLParser):
    """提取页面 input 字段（导出表单的 hidden 字段）。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.fields: dict[str, str] = {}

    def handle_starttag(self, tag: str, attrs) -> None:
        if tag.lower() != "input":
            return
        data = {str(k).lower(): ("" if v is None else str(v)) for k, v in attrs}
        name = data.get("name") or data.get("id") or ""
        if not name:
            return
        kind = (data.get("type") or "text").strip().lower()
        if kind in ("button", "submit", "reset", "image", "file"):
            return
        if kind in ("checkbox", "radio") and "checked" not in data:
            return
        value = data.get("value", "")
        self.fields[name] = value

    def handle_startendtag(self, tag: str, attrs) -> None:
        self.handle_starttag(tag, attrs)


def _parse_hidden_fields(html: str) -> dict[str, str]:
    parser = _InputParser()
    parser.feed(html or "")
    return dict(parser.fields)


def _discover_export_endpoints(html: str) -> list[str]:
    """从详情页 HTML/JS 中找出该模块的导出接口路径。"""
    found: list[str] = []
    for m in re.finditer(
        r"""["']([^"']*?violationpackagemail/[A-Za-z0-9_]+)["']""", html or ""
    ):
        path = m.group(1)
        name = path.rsplit("/", 1)[-1].lower()
        if "export" not in name or "oss" in name:
            continue
        if not path.startswith("/"):
            if path.startswith("a/"):
                path = "/" + path
            elif path.startswith("report-web2/"):
                path = "/" + path
            else:
                path = "/report-web2/a/report/tdgl/" + path[
                    path.find("violationpackagemail"):
                ]
        if path not in found:
            found.append(path)
    found.sort(
        key=lambda p: (
            0 if "detail" in p.rsplit("/", 1)[-1].lower() else 1,
            p,
        )
    )
    for fallback in VIOLATION_DETAIL_EXPORT_FALLBACKS:
        if fallback not in found:
            found.append(fallback)
    return found


def _fetch_violation_table(
    data_date: str,
    dest: str,
    *,
    org_code: str,
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(TABLE_VIOLATION) or 300)
    start, end = violation_window(data_date)
    # 1) 汇总查询（按需求条件：t-1 当天、三类产品、自提全部、机构关系）
    page_request(
        "POST",
        VIOLATION_RESULT,
        form=_violation_result_form(org_code, start, end),
        fetch_timeout=timeout,
    )
    # 2) 打开详情页（不逐条点击，取全部违规明细）
    params = _violation_detail_params(org_code, start, end)
    detail_html = _decode_page(
        page_request(
            "GET",
            VIOLATION_DETAIL_PAGE,
            params=params,
            fetch_timeout=timeout,
        )
    )
    if not detail_html.strip():
        raise RuntimeError("YG-91 违规详情页返回空 HTML")
    fields = _parse_hidden_fields(detail_html)
    for key, value in params.items():
        if key not in fields:
            fields[key] = value
    # 详情页总数：优先页面隐藏 count，缺失时从「总数:N条」补
    count_text = str(fields.get("count") or "").strip()
    if not count_text or count_text == "0":
        m = re.search(r"总数\s*[：:]\s*([0-9,]+)\s*条", detail_html)
        if m:
            digits = m.group(1).replace(",", "")
            if digits.isdigit() and int(digits) > 0:
                fields["count"] = digits

    endpoints = _discover_export_endpoints(detail_html)
    last_exc: Exception | None = None
    for index, endpoint in enumerate(endpoints):
        try:
            b64 = page_request(
                "POST",
                endpoint,
                form=fields,
                fetch_timeout=timeout,
            )
            save_file(dest, b64)
            slog.info("YG-91 违规详情导出成功 endpoint=%s", endpoint)
            return
        except Exception as exc:
            last_exc = exc
            not_found = ("HTTP 404" in str(exc)) or ("HTTP 405" in str(exc))
            if not_found and index + 1 < len(endpoints):
                slog.warning(
                    "YG-91 违规详情导出接口不存在，尝试下一个 endpoint=%s：%s",
                    endpoint,
                    exc,
                )
                continue
            raise
    raise RuntimeError("YG-91 违规详情导出失败：%s" % (last_exc or "无可用接口"))


# ---------------- 统一导出入口 ----------------

def _download_with_retry(label: str, dest: str, fetcher) -> str:
    if is_valid_download_file(dest):
        slog.info("YG-91 %s表已存在且有效，跳过下载：%s", label, dest)
        return dest
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "YG-91 下载开始 表=%s attempt=%d/%d dest=%s",
                label,
                attempt,
                EXPORT_RETRY_TIMES,
                dest,
            )
            fetcher()
            if not is_valid_download_file(dest):
                raise ValueError("导出文件校验失败：%s" % dest)
            slog.info("YG-91 下载成功 表=%s dest=%s", label, dest)
            return dest
        except Exception as exc:
            last_exc = exc
            slog.warning(
                "YG-91 下载失败 表=%s attempt=%d/%d：%s",
                label,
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
        "YG-91 表「%s」下载失败（已重试 %d 次）：%s"
        % (label, EXPORT_RETRY_TIMES, last_exc)
    ) from last_exc


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str,
    user_id: str = "",
    kinds: tuple[str, ...] = TABLE_KINDS,
) -> list[str]:
    """导出所需原始表到 ``folder``；单表异常重试三次，已存在有效表跳过。"""
    os.makedirs(folder, exist_ok=True)
    saved: list[str] = []
    opened_summary = False
    opened_violation = False
    for kind in kinds:
        dest = table_path(folder, data_date, kind)
        if is_valid_download_file(dest):
            slog.info("YG-91 表已存在且有效，跳过下载：%s", dest)
            saved.append(dest)
            continue
        if kind in (TABLE_STUDENT, TABLE_LETTER, TABLE_DETAIL):
            if not opened_summary:
                _open_list_page(REPORT_LIST, "重点业务邮件监控")
                opened_summary = True
        elif kind == TABLE_VIOLATION:
            if not opened_violation:
                _open_list_page(VIOLATION_LIST, "违规投交包裹柜自提点")
                opened_violation = True
        else:
            raise ValueError("YG-91 未知数据表类别：%r" % (kind,))

        if kind == TABLE_STUDENT:
            fetcher = lambda k=kind: _fetch_summary_table(
                k, STUDENT_PRODUCTS, data_date, dest, org_code=org_code
            )
        elif kind == TABLE_LETTER:
            fetcher = lambda k=kind: _fetch_summary_table(
                k, LETTER_PRODUCTS, data_date, dest, org_code=org_code
            )
        elif kind == TABLE_DETAIL:
            fetcher = lambda: _fetch_detail_table(
                data_date, dest, org_code=org_code, user_id=user_id
            )
        else:
            fetcher = lambda: _fetch_violation_table(
                data_date, dest, org_code=org_code
            )
        saved.append(_download_with_retry(kind, dest, fetcher))
    return saved
