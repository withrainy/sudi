# -*- coding: utf-8 -*-
"""YG-99 新一代寄递平台报表下载（HAR：10.4.188.1.har）。

四张表共用同一个报表模块，链路均为：

  POST /report-web2/a/report/tdgl/violationpackagemail/result   ← 查询（HTML 结果页）
  POST /report-web2/a/report/tdgl/violationpackagemail/export   ← 导出（xlsx 伪 .xls）

统计层级 ``statisticsLevel``：03=按省、04=按市、06=按支局/所/网点。
表1、表2 都是按省（03），只是查询日期分别为 t-1 / t-2；表3 为按市（04），
表4 为按机构（06）。请求经 ``platforms.xinyidai.download.page_request``
在已登录页面内同源发起，``save_file`` 校验后落盘。

单表异常按需求 4.1 重试三次；不发送异常预警邮件。
"""
from __future__ import annotations

import datetime as dt
import os
import time
from typing import Any

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.scenarios.yg_99._const import (
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    ORG_CODE,
    QUERY_BUSINESS_UNIT,
    QUERY_IS_BRAND,
    QUERY_IS_DATE,
    QUERY_IS_DETAIL,
    QUERY_IS_SHOW_COMPANY,
    QUERY_ORG_LEVEL,
    QUERY_REPORT_TYPE,
    QUERY_SELF_TYPE,
    QUERY_STATISTICS_TYPE,
    QUERY_YJZL_EXPORT,
    QUERY_YJZL_VALUES,
    RETRY_PAUSE_SEC,
    TABLE_CITY,
    TABLE_KINDS,
    TABLE_LABELS,
    TABLE_ORG,
    TABLE_STATISTICS_LEVELS,
    VIOLATION_EXPORT,
    VIOLATION_LIST,
    VIOLATION_RESULT,
)
from sudi_rpa.scenarios.yg_99._disk import (
    remove_raw_table,
    table_path,
    table_query_date,
)
from sudi_rpa.scenarios.yg_99._report import validate_raw_table


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        opener = getattr(_web(), "open", None) or getattr(_web(), "open_url", None)
        if opener:
            opener(SERVER_BASE + VIOLATION_LIST)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("YG-99 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _aux_date_fields(query_date: str) -> dict[str, str]:
    """页面同时提交月/年占位字段：取查询日期上个月/上一年，对齐 HAR。"""
    day = dt.date.fromisoformat(query_date[:10])
    previous_month_last = day.replace(day=1) - dt.timedelta(days=1)
    return {
        "monthdateStart": previous_month_last.strftime("%Y-%m"),
        "monthdateEnd": previous_month_last.strftime("%Y-%m"),
        "yeardateStart": str(day.year - 1),
        "yeardateEnd": str(day.year - 1),
    }


def _date_fields(query_date: str) -> dict[str, str]:
    """与 HAR 一致：统计日期/日期/月/年四种形态都提交。"""
    fields = {
        "statisticsDateStart": query_date.replace("-", ""),
        "statisticsDateEnd": query_date.replace("-", ""),
        "tjrqStart": query_date,
        "tjrqEnd": query_date,
        "dateStart": query_date,
        "dateEnd": query_date,
    }
    fields.update(_aux_date_fields(query_date))
    return fields


def result_form(
    data_date: str, kind: str, *, org_code: str = ORG_CODE
) -> dict[str, Any]:
    """查询（result）表单，字段与 HAR 录制逐项对齐。"""
    level = TABLE_STATISTICS_LEVELS.get(kind)
    if level is None:
        raise ValueError("YG-99 未知原始表：%r" % (kind,))
    query_date = table_query_date(data_date, kind)
    form: dict[str, Any] = {
        "buOrgCode": (org_code or ORG_CODE).strip() or ORG_CODE,
        "orgLevel": QUERY_ORG_LEVEL,
        "provinceOrgCode": "",
    }
    # 按市/机构页面会带上下级区划空字段；按省不带。
    if kind in (TABLE_CITY, TABLE_ORG):
        form["cityOrgCode"] = ""
    if kind == TABLE_ORG:
        form["districtOrgCode"] = ""
        form["code"] = ""
    form.update(_date_fields(query_date))
    form.update(
        {
            # 多选：doseq 编码为重复字段，与页面提交一致
            "yjzl": list(QUERY_YJZL_VALUES),
            "selfType": QUERY_SELF_TYPE,
            "statisticsLevel": level,
            "businessUnit": QUERY_BUSINESS_UNIT,
            "statisticsType": QUERY_STATISTICS_TYPE,
            "isDetail": QUERY_IS_DETAIL,
            "core": "",
            "planName": "",
            "planCode": "",
            "isVillageUle": "",
            "personAttribute": "",
            "isShowCompany": QUERY_IS_SHOW_COMPANY,
            "isDate": QUERY_IS_DATE,
            "isBrand": QUERY_IS_BRAND,
            "reportType": QUERY_REPORT_TYPE,
        }
    )
    return form


def export_form(data_date: str, kind: str) -> dict[str, Any]:
    """导出（export）表单，字段与 HAR 录制逐项对齐。"""
    level = TABLE_STATISTICS_LEVELS.get(kind)
    if level is None:
        raise ValueError("YG-99 未知原始表：%r" % (kind,))
    query_date = table_query_date(data_date, kind)
    form: dict[str, Any] = {
        "businessUnit": QUERY_BUSINESS_UNIT,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
    }
    form.update(_date_fields(query_date))
    form.update(
        {
            "statisticsLevel": level,
            "statisticsType": QUERY_STATISTICS_TYPE,
            "reportType": QUERY_REPORT_TYPE,
            "baseProductNo": "",
            "bizProductNo": "",
            "bizProductName": "",
            "baseProductName": "",
            "customerNo": "",
            "planCode": "",
            "planName": "",
            "personAttribute": "",
            "outsourcingCompany": "",
            "isShowCompany": QUERY_IS_SHOW_COMPANY,
            "isDetail": QUERY_IS_DETAIL,
            "isBrand": QUERY_IS_BRAND,
            "isVillageUle": "",
            # 导出接口用单个逗号串，不是重复字段
            "yjzl": QUERY_YJZL_EXPORT,
            "selfPickupNetworkBrandCode": "",
            "selfPickupNetworkTypeCode": "",
            "isCustomer": "",
            "isDate": QUERY_IS_DATE,
            "core": "",
            "bs": "",
            "violationType": "",
            "selfType": QUERY_SELF_TYPE,
            "isOssExport": "",
            "drillDownStatisticsDate": "",
            "drillDownOutSourcingCompany": "",
        }
    )
    return form


def _export_once(
    data_date: str, kind: str, dest: str, *, org_code: str = ORG_CODE
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(kind) or 300)
    # 1) 查询：与页面点「查询」一致，结果页 HTML 本身不参与取数
    page_request(
        "POST",
        VIOLATION_RESULT,
        form=result_form(data_date, kind, org_code=org_code),
        fetch_timeout=timeout,
    )
    # 2) 导出：返回 xlsx 伪 .xls 二进制，转 base64 经槽位取回
    b64 = page_request(
        "POST",
        VIOLATION_EXPORT,
        form=export_form(data_date, kind),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


def _download_with_retry(
    data_date: str, kind: str, folder: str, *, org_code: str = ORG_CODE
) -> str:
    dest = table_path(folder, data_date, kind)
    label = TABLE_LABELS.get(kind, kind)
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    last_exc: Exception | None = None
    for attempt in range(1, EXPORT_RETRY_TIMES + 1):
        try:
            slog.info(
                "YG-99 下载 %s data_date=%s 查询日=%s 第 %d/%d 次",
                label,
                data_date,
                table_query_date(data_date, kind),
                attempt,
                EXPORT_RETRY_TIMES,
            )
            _export_once(data_date, kind, dest, org_code=org_code)
            if not is_valid_download_file(dest):
                raise ValueError("导出文件校验失败：%s" % dest)
            reasons = validate_raw_table(dest, kind, data_date)
            if reasons:
                raise ValueError(
                    "YG-99 %s 导出内容校验失败：%s"
                    % (label, "；".join(reasons))
                )
            slog.info("YG-99 %s 导出成功：%s", label, dest)
            return dest
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            remove_raw_table(folder, kind, data_date)
            slog.warning(
                "YG-99 下载 %s 第 %d/%d 次失败：%s",
                label,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES and RETRY_PAUSE_SEC > 0:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "YG-99 %s 连续 %d 次下载失败：%s"
        % (label, EXPORT_RETRY_TIMES, last_exc)
    ) from last_exc


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str = ORG_CODE,
    kinds: tuple[str, ...] = TABLE_KINDS,
) -> list[str]:
    """导出四张原始表；已有有效表跳过，缺失表单表重试三次。"""
    os.makedirs(folder, exist_ok=True)
    pending: list[str] = []
    for kind in kinds:
        if kind not in TABLE_KINDS:
            raise ValueError("YG-99 未知原始表：%r" % (kind,))
        dest = table_path(folder, data_date, kind)
        if not validate_raw_table(dest, kind, data_date):
            slog.info(
                "YG-99 %s 原始数据已存在且有效，跳过下载：%s",
                TABLE_LABELS.get(kind, kind),
                dest,
            )
        else:
            pending.append(kind)
    if pending:
        _open_list_page()
    # 保持需求表顺序：跳过已有的，其余按 kinds 顺序下载。
    downloaded: dict[str, str] = {}
    for kind in pending:
        downloaded[kind] = _download_with_retry(
            data_date, kind, folder, org_code=org_code
        )
    # 返回路径保持传入 kinds 的顺序（先构造一遍避免因 pending 分组改变顺序）
    by_kind = {kind: table_path(folder, data_date, kind) for kind in kinds}
    return [by_kind[kind] for kind in kinds]
