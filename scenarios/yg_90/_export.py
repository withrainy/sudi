# -*- coding: utf-8 -*-
"""YG-90 新一代寄递平台：导出「分环节逾限率投递」按省 / 地市 / 机构三张表。

链路对齐网络录制（10.4.188.1.har）：
  POST /timelimit-web/a/timelimit/tlmpartoverlimitratetd/findList      ← 查询
  POST /timelimit-web/a/timelimit/tlmpartoverlimitratetd/exportList   ← 导出 .xls
两个接口都经 ``platforms.xinyidai.download.page_request`` 在已登录页面内发起同源
fetch，再由 ``save_file`` 校验后落盘。

orgLevel：1 = 按省、2 = 按地市、4 = 按机构，对应需求数据表 1/2/3。
"""
from __future__ import annotations

import datetime as dt
import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.scenarios.yg_90._const import (
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    QUERY_BASE_PRODUCT_CODE,
    QUERY_DLV_SERVICE_SCOPE,
    QUERY_DLV_TYPE,
    QUERY_FREQ_CODE,
    QUERY_HOUR_QTY,
    QUERY_IS_PROJECT,
    QUERY_IS_PDD,
    QUERY_ISSUE_FLAG,
    QUERY_MAIL_CLASS,
    QUERY_OVER_TIME_TYPE,
    QUERY_PROJECT_ID,
    QUERY_SPECIAL_PRODUCT_CODE,
    QUERY_STATS_CYCLE,
    REPORT_EXPORT,
    REPORT_LIST,
    REPORT_PAGE,
    STATISTICS_LEVELS,
    TABLE_SUFFIXES,
)
from sudi_rpa.scenarios.yg_90._disk import query_window, table_path


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        _web().open(SERVER_BASE + REPORT_PAGE)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("YG-90 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _date_fields(data_date: str) -> dict[str, str]:
    """按数据日构造 HAR 里的日期字段（statsCycle=d 时以 benDate/endDate 为准）。"""
    day = dt.date.fromisoformat((data_date or "").strip()[:10])
    monday = day - dt.timedelta(days=day.weekday())
    sunday = monday + dt.timedelta(days=6)
    first_this_month = day.replace(day=1)
    prev_month_day = first_this_month - dt.timedelta(days=1)
    return {
        "statsCycle": QUERY_STATS_CYCLE,
        "year": str(day.year),
        "month": prev_month_day.strftime("%Y-%m"),
        "week": monday.strftime("%Y-%m-%d"),
        "week2": sunday.strftime("%Y-%m-%d"),
        "benDate": day.strftime("%Y-%m-%d"),
        "endDate": day.strftime("%Y-%m-%d"),
    }


def _common_form(data_date: str, level_code: str) -> dict[str, object]:
    form: dict[str, object] = {
        "isProject": QUERY_IS_PROJECT,
        "projectId": QUERY_PROJECT_ID,
        "baseProductCode": QUERY_BASE_PRODUCT_CODE,
        "specialProductCode": QUERY_SPECIAL_PRODUCT_CODE,
        "dutyProvCode": "",
        "dutyCityCode": "",
        "dutyCountyCode": "",
        "dutyOrgCode": "",
        "mailClass": QUERY_MAIL_CLASS,
        "freqCode": QUERY_FREQ_CODE,
        "dlvServiceScope": QUERY_DLV_SERVICE_SCOPE,
    }
    form.update(_date_fields(data_date))
    form.update(
        {
            "orgLevel": level_code,
            "isPdd": QUERY_IS_PDD,
            "overTimeType": QUERY_OVER_TIME_TYPE,
            "issueFlag": QUERY_ISSUE_FLAG,
            "dlvType": QUERY_DLV_TYPE,
            "hourQty": QUERY_HOUR_QTY,
        }
    )
    return form


def _query_form(data_date: str, level_code: str) -> dict[str, object]:
    form: dict[str, object] = {
        "page": "1",
        "row": "50",
        "order": "asc",
    }
    form.update(_common_form(data_date, level_code))
    return form


def _export_form(data_date: str, level_code: str) -> dict[str, object]:
    return _common_form(data_date, level_code)


def _export_once(
    suffix: str,
    level_code: str,
    data_date: str,
    dest: str,
    *,
    org_code: str,
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(suffix) or 180)
    # 1) 查询：与页面点「查询」一致；结果 JSON 不参与取数
    page_request(
        "POST",
        REPORT_LIST,
        form=_query_form(data_date, level_code),
        fetch_timeout=timeout,
    )
    # 2) 导出：返回 .xls 二进制，转 base64 经槽位取回
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
        form=_export_form(data_date, level_code),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


def export_tables(
    entry: str,
    data_date: str,
    folder: str,
    *,
    org_code: str = "",
    suffixes: tuple[str, ...] = TABLE_SUFFIXES,
) -> list[str]:
    """导出三张原始表到 ``folder``，返回落盘路径列表；单表异常重试三次。

    已存在且有效的表直接跳过，便于断点续跑。
    """
    level_by_suffix = {name: code for name, code in STATISTICS_LEVELS}
    start, end = query_window(data_date)
    _open_list_page()
    saved: list[str] = []
    os.makedirs(folder, exist_ok=True)
    for suffix in suffixes:
        level_code = level_by_suffix.get(suffix)
        if not level_code:
            raise ValueError("未知统计层级：%r" % (suffix,))
        dest = table_path(folder, entry, data_date, suffix)
        if is_valid_download_file(dest):
            slog.info("YG-90 表已存在且有效，跳过下载：%s", dest)
            saved.append(dest)
            continue
        os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
        last_exc: Exception | None = None
        for attempt in range(1, EXPORT_RETRY_TIMES + 1):
            try:
                slog.info(
                    "YG-90 导出开始 层级=%s(orgLevel=%s) 查询日期=%s~%s attempt=%d/%d",
                    suffix,
                    level_code,
                    start,
                    end,
                    attempt,
                    EXPORT_RETRY_TIMES,
                )
                _export_once(
                    suffix,
                    level_code,
                    data_date,
                    dest,
                    org_code=org_code,
                )
                if not is_valid_download_file(dest):
                    raise ValueError("导出文件校验失败：%s" % dest)
                slog.info("YG-90 导出成功：%s", dest)
                saved.append(dest)
                last_exc = None
                break
            except Exception as exc:
                last_exc = exc
                slog.warning(
                    "YG-90 导出失败 层级=%s attempt=%d/%d：%s",
                    suffix,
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
                "YG-90 导出「按%s」失败（已重试 %d 次）：%s"
                % (suffix, EXPORT_RETRY_TIMES, last_exc)
            ) from last_exc
    return saved
