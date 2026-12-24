# -*- coding: utf-8 -*-
"""YG-98 新一代寄递平台报表下载（HAR：最新去掉“其它”核心范围录制）。

页面：投递勾挑平衡合拢操作率统计(归属运管部)，走 monitor-web 报表模块
``deliverybalanceoperationrate``：

  POST /monitor-web/a/monitor/deliverybalanceoperationrate/result  ← 查询（HTML）
  POST /monitor-web/a/monitor/deliverybalanceoperationrate/export  ← 导出（.xls）

请求经 ``platforms.xinyidai.download.page_request`` 在已登录页面内同源发起，
``save_file`` 校验后落盘。两张表只有查询日期不同：
数据表1 查询 t-1 单日，数据表2 查询 t-2 单日。
核心范围去掉「其他」：查询（result）提交重复字段 core=A/B/C/D，
导出（export）提交结果页 exportForm 的逗号串 core=A,B,C,D。

单表异常按需求 4.1 重试三次；按业务要求不发送异常预警邮件。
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
from sudi_rpa.scenarios.yg_98._const import (
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    ORG_CODE,
    QUERY_BUSINESS_UNIT,
    QUERY_CITY_CODE,
    QUERY_CORE_EXPORT,
    QUERY_CORE_VALUES,
    QUERY_IS_ALL,
    QUERY_IS_LIST_DRILL_DOWN,
    QUERY_ORG_LEVEL,
    QUERY_PAGE_NO,
    QUERY_PAGE_SIZE,
    QUERY_PLAN_NAME,
    QUERY_PROVINCE_CODE,
    QUERY_REPORT_TYPE,
    QUERY_STATISTICS_LEVEL,
    QUERY_STATISTICS_TYPE,
    REPORT_EXPORT,
    REPORT_LIST,
    REPORT_RESULT,
    RETRY_PAUSE_SEC,
    TABLE_KINDS,
    TABLE_LABELS,
    TABLE_T1,
)
from sudi_rpa.scenarios.yg_98._disk import (
    remove_raw_table,
    table_path,
    table_query_date,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_98._report import validate_raw_table


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        opener = getattr(_web(), "open", None) or getattr(
            _web(), "open_url", None
        )
        if opener:
            opener(SERVER_BASE + REPORT_LIST)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("YG-98 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _aux_month_fields(query_date: str) -> dict[str, str]:
    """页面同时提交月占位字段：取查询日期上个月，对齐 HAR 默认值。"""
    day = dt.date.fromisoformat(query_date[:10])
    previous_month_last = day.replace(day=1) - dt.timedelta(days=1)
    month = previous_month_last.strftime("%Y-%m")
    return {"monthdateStart": month, "monthdateEnd": month}


def _result_date_fields(query_date: str) -> dict[str, str]:
    fields: dict[str, str] = {
        # 页面把日期去掉分隔符后的值提交给 statisticsDate*，tjrq/date 为横线格式。
        "statisticsDateStart": yyyymmdd(query_date),
        "statisticsDateEnd": yyyymmdd(query_date),
        "tjrqStart": query_date,
        "tjrqEnd": query_date,
        "dateStart": query_date,
        "dateEnd": query_date,
    }
    fields.update(_aux_month_fields(query_date))
    return fields


def result_form(
    data_date: str, kind: str = TABLE_T1, *, org_code: str = ORG_CODE
) -> dict[str, Any]:
    """查询（result）表单，字段与 HAR 录制逐项对齐。"""
    if kind not in TABLE_KINDS:
        raise ValueError("YG-98 未知原始表：%r" % (kind,))
    query_date = table_query_date(data_date, kind)
    form: dict[str, Any] = {
        "orgLevel": QUERY_ORG_LEVEL,
        "provinceCode": QUERY_PROVINCE_CODE,
        "cityCode": QUERY_CITY_CODE,
        "planName": "",
        "isListDrillDown": QUERY_IS_LIST_DRILL_DOWN,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
    }
    form.update(_result_date_fields(query_date))
    form.update(
        {
            "planCode": "",
            "statisticsLevel": QUERY_STATISTICS_LEVEL,
            "businessUnit": QUERY_BUSINESS_UNIT,
            "statisticsType": QUERY_STATISTICS_TYPE,
            # 去掉核心范围「其他」(E)：result 接口提交重复字段 core=A/B/C/D
            "core": list(QUERY_CORE_VALUES),
            "reportType": QUERY_REPORT_TYPE,
        }
    )
    return form


def export_form(
    data_date: str, kind: str = TABLE_T1
) -> dict[str, Any]:
    """导出（export）表单，字段与结果页 ``exportForm`` 逐项对齐。"""
    if kind not in TABLE_KINDS:
        raise ValueError("YG-98 未知原始表：%r" % (kind,))
    query_date = table_query_date(data_date, kind)
    stamp = yyyymmdd(query_date)
    return {
        "businessUnit": QUERY_BUSINESS_UNIT,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
        "statisticsDateStart": stamp,
        "statisticsDateEnd": stamp,
        "tjrqStart": query_date,
        "tjrqEnd": query_date,
        "statisticsLevel": QUERY_STATISTICS_LEVEL,
        "statisticsType": QUERY_STATISTICS_TYPE,
        "reportType": QUERY_REPORT_TYPE,
        "planCode": "",
        "planName": QUERY_PLAN_NAME,
        "pageNo": QUERY_PAGE_NO,
        "pageSize": QUERY_PAGE_SIZE,
        # 导出表单 core 是逗号串（结果页 exportForm value="A,B,C,D"）
        "core": QUERY_CORE_EXPORT,
        "baseProductNo": "",
        "isListDrillDown": QUERY_IS_LIST_DRILL_DOWN,
        "isAll": QUERY_IS_ALL,
    }


def _export_once(
    data_date: str, kind: str, dest: str, *, org_code: str = ORG_CODE
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(kind) or 600)
    # 1) 查询：与页面点「查询」一致，结果页 HTML 本身不参与取数
    page_request(
        "POST",
        REPORT_RESULT,
        form=result_form(data_date, kind, org_code=org_code),
        fetch_timeout=timeout,
    )
    # 2) 导出：返回 .xls（真 OLE2 / OOXML 伪 .xls 均兼容），转 base64 取回
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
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
                "YG-98 下载 %s data_date=%s 查询日=%s 第 %d/%d 次",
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
                    "YG-98 %s 导出内容校验失败：%s"
                    % (label, "；".join(reasons))
                )
            slog.info("YG-98 %s 导出成功：%s", label, dest)
            return dest
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            remove_raw_table(folder, kind, data_date)
            slog.warning(
                "YG-98 下载 %s 第 %d/%d 次失败：%s",
                label,
                attempt,
                EXPORT_RETRY_TIMES,
                exc,
            )
            if attempt < EXPORT_RETRY_TIMES and RETRY_PAUSE_SEC > 0:
                time.sleep(RETRY_PAUSE_SEC)
    raise RuntimeError(
        "YG-98 %s 连续 %d 次下载失败：%s"
        % (label, EXPORT_RETRY_TIMES, last_exc)
    ) from last_exc


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str = ORG_CODE,
    kinds: tuple[str, ...] = TABLE_KINDS,
) -> list[str]:
    """导出两张原始表；已有有效表跳过，缺失表单表重试三次。"""
    os.makedirs(folder, exist_ok=True)
    pending: list[str] = []
    for kind in kinds:
        if kind not in TABLE_KINDS:
            raise ValueError("YG-98 未知原始表：%r" % (kind,))
        dest = table_path(folder, data_date, kind)
        if not validate_raw_table(dest, kind, data_date):
            slog.info(
                "YG-98 %s 原始数据已存在且有效，跳过下载：%s",
                TABLE_LABELS.get(kind, kind),
                dest,
            )
        else:
            pending.append(kind)
    if pending:
        _open_list_page()
    for kind in pending:
        _download_with_retry(data_date, kind, folder, org_code=org_code)
    by_kind = {
        kind: table_path(folder, data_date, kind) for kind in kinds
    }
    return [by_kind[kind] for kind in kinds]
