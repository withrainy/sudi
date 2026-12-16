# -*- coding: utf-8 -*-
"""GN-35 新一代寄递平台：导出「机构量收分析表(个计)」六张原始表。

链路对齐网络录制（10.4.188.1（261216）.har）：
  POST /report-web2/a/report/ltgl/orgCountReceiveProduct/result  ← 查询（返回 HTML 结果页）
  POST /report-web2/a/report/ltgl/orgCountReceiveProduct/export  ← 导出 .xls
两个接口都经 ``platforms.xinyidai.download.page_request`` 在已登录页面内发起同源
fetch，再由 ``save_file`` 校验后落盘，不依赖 requests/py 侧 Cookie 或证书配置。

查询条件（需求 3.1.2 数据表 1~6）：
  表1 昨日；表2 去年昨日；表3 本月1号~昨日；表4 去年本月1号~去年昨日；
  表5 当年1月~上月；表6 去年1月~去年上月。
导出接口的 ``count`` 取查询结果页「总数:N条」的 N。
"""
from __future__ import annotations

import base64
import datetime as dt
import os
import re

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.scenarios.gn_35._const import (
    BASE_PRODUCT_CODES,
    BASE_PRODUCT_CSV,
    BASE_PRODUCT_NAME,
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    QUERY_DELIVERY,
    QUERY_DISCOUNT_RATE1,
    QUERY_IS_BASE_PRODUCT,
    QUERY_MAIL_TYPE,
    QUERY_PRODUCT_REACH_AREA,
    QUERY_REPORT_TYPE,
    QUERY_SENDER_TYPE,
    QUERY_STATISTICS_LEVEL,
    QUERY_STATISTICS_TYPE,
    QUERY_YWL_DW,
    REPORT_EXPORT,
    REPORT_PAGE,
    REPORT_RESULT,
)
from sudi_rpa.scenarios.gn_35._disk import (
    ReportQuery,
    query_map,
    query_path,
    report_queries,
    run_date_for_data_date,
)
from sudi_rpa.scenarios.gn_35._report import validate_raw_table

_TOTAL_COUNT_RE = re.compile(r"总数\s*[:：]\s*([0-9,]+)\s*条")


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        _web().open(SERVER_BASE + REPORT_PAGE)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("GN-35 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _decode_html(base64_content: str) -> str:
    if not base64_content:
        return ""
    try:
        raw = base64.b64decode(base64_content)
    except Exception as exc:  # noqa: BLE001
        raise ValueError("GN-35 查询结果解码失败：%s" % exc) from exc
    for encoding in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _aux_date_fields(data_date: str) -> dict[str, str]:
    """结果页随查询同时提交的月/年占位字段，对齐 HAR（取运行日的上月、去年）。"""
    run_day = dt.date.fromisoformat(run_date_for_data_date(data_date))
    prev_month_last = run_day.replace(day=1) - dt.timedelta(days=1)
    month = prev_month_last.strftime("%Y-%m")
    year = str(run_day.year - 1)
    return {
        "monthdateStart": month,
        "monthdateEnd": month,
        "yeardateStart": year,
        "yeardateEnd": year,
    }


def _result_form(
    query: ReportQuery, *, org_code: str, data_date: str
) -> dict[str, object]:
    start = query.start_date
    end = query.end_date
    form: dict[str, object] = {
        "buOrgCode": org_code,
        "provinceOrgCode": "",
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "dateStart": start,
        "dateEnd": end,
        # 多选：doseq 编码为重复字段，与页面提交一致
        "baseProductNo": list(BASE_PRODUCT_CODES),
        "baseProductName": BASE_PRODUCT_NAME,
        "senderType": QUERY_SENDER_TYPE,
        "mailType": QUERY_MAIL_TYPE,
        "discountRate1": QUERY_DISCOUNT_RATE1,
        "discountRate2": "",
        "statisticsLevel": QUERY_STATISTICS_LEVEL,
        "businessUnit": "",
        "statisticsType": QUERY_STATISTICS_TYPE,
        "productReachArea": QUERY_PRODUCT_REACH_AREA,
        "jsfs": "",
        "delivery": QUERY_DELIVERY,
        # 页面单选框「是」的 value 为一个空格（HAR 表单编码后为 +）
        "isWlsx": " ",
        "valueAddedServicesCode": "",
        "isqqj": " ",
        "whiteList": "",
        "projectType": "",
        "reportType": QUERY_REPORT_TYPE,
        "isBaseProduct": QUERY_IS_BASE_PRODUCT,
        "ywldw": QUERY_YWL_DW,
    }
    form.update(_aux_date_fields(data_date))
    return form


def _export_form(query: ReportQuery, count: int) -> dict[str, str]:
    start = query.start_date
    end = query.end_date
    return {
        "businessUnit": "",
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "statisticsLevel": QUERY_STATISTICS_LEVEL,
        "statisticsType": QUERY_STATISTICS_TYPE,
        "reportType": QUERY_REPORT_TYPE,
        "productReachArea": QUERY_PRODUCT_REACH_AREA,
        "delivery": QUERY_DELIVERY,
        "deliveryCode1": "",
        "deliveryCode2": "",
        "deliveryCode3": "",
        "isBaseProduct": QUERY_IS_BASE_PRODUCT,
        # 导出接口用单个逗号串，不是重复字段
        "baseProductNo": BASE_PRODUCT_CSV,
        "baseProductName": BASE_PRODUCT_NAME,
        "bizProductNo": "",
        "ywldw": QUERY_YWL_DW,
        "senderType": QUERY_SENDER_TYPE,
        "mailType": QUERY_MAIL_TYPE,
        "discountRate1": QUERY_DISCOUNT_RATE1,
        "discountRate2": "",
        "postagePaid1": "",
        "postagePaid2": "",
        "jsfs": "",
        "isCustomerNo": "",
        "isWlsx": "",
        "isqqj": "",
        "whiteList": "",
        "projectType": "",
        "projectLevel": "",
        "oneProjectTypeCode": "",
        "twoProjectTypeCode": "",
        "keynoteProjectCode": "",
        "senderNo": "",
        "valueAddedServicesCode": "",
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
        "drillDownEmployeeCode": "",
        "count": str(max(0, int(count))),
    }


def _parse_result_count(html: str) -> int:
    match = _TOTAL_COUNT_RE.search(html or "")
    if not match:
        preview = re.sub(r"\s+", " ", (html or "")[:300])
        raise ValueError(
            "GN-35 查询结果页未找到「总数:N条」（疑似登录失效或页面异常）：%s"
            % preview
        )
    return int(match.group(1).replace(",", ""))


def _fetch_one(
    query: ReportQuery,
    dest: str,
    *,
    org_code: str,
    data_date: str,
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(query.key) or 300)
    # 1) 查询：取结果页总数 count，导出接口按 count 决定导出行数
    result_b64 = page_request(
        "POST",
        REPORT_RESULT,
        form=_result_form(query, org_code=org_code, data_date=data_date),
        fetch_timeout=timeout,
    )
    count = _parse_result_count(_decode_html(result_b64))
    # 2) 导出：返回 .xls 二进制，转 base64 经槽位取回
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
        form=_export_form(query, count),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str,
    keys: tuple[str, ...] | None = None,
) -> list[str]:
    """导出数据日所需原始表；单表异常重试三次，已存在有效表跳过。"""
    os.makedirs(folder, exist_ok=True)
    queries = query_map(data_date)
    wanted = tuple(keys or tuple(q.key for q in report_queries(data_date)))
    ordered = [queries[key] for key in wanted if key in queries]
    opened = False
    saved: list[str] = []
    for query in ordered:
        dest = query_path(folder, query)
        if is_valid_download_file(dest) and validate_raw_table(dest):
            slog.info("GN-35 表已存在且有效，跳过下载：%s", dest)
            saved.append(dest)
            continue
        if not opened:
            _open_list_page()
            opened = True
        last_exc: Exception | None = None
        for attempt in range(1, EXPORT_RETRY_TIMES + 1):
            try:
                slog.info(
                    "GN-35 下载开始 表=%s 查询=%s~%s attempt=%d/%d dest=%s",
                    query.key,
                    query.start_date,
                    query.end_date,
                    attempt,
                    EXPORT_RETRY_TIMES,
                    dest,
                )
                _fetch_one(
                    query,
                    dest,
                    org_code=org_code,
                    data_date=data_date,
                )
                if not is_valid_download_file(dest) or not validate_raw_table(dest):
                    raise ValueError("导出文件校验失败：%s" % dest)
                slog.info("GN-35 下载成功 表=%s dest=%s", query.key, dest)
                saved.append(dest)
                last_exc = None
                break
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                slog.warning(
                    "GN-35 下载失败 表=%s attempt=%d/%d：%s",
                    query.key,
                    attempt,
                    EXPORT_RETRY_TIMES,
                    exc,
                )
                if os.path.isfile(dest):
                    try:
                        os.remove(dest)
                    except OSError:
                        pass
        if last_exc is not None:
            raise RuntimeError(
                "GN-35 表「%s」下载失败（已重试 %d 次）：%s"
                % (query.key, EXPORT_RETRY_TIMES, last_exc)
            ) from last_exc
    return saved
