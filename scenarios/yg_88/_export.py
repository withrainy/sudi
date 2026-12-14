# -*- coding: utf-8 -*-
"""YG-88 新一代寄递平台：导出「自提点取件异常情况监控表（含包裹柜）」三张原始表。

链路对齐网络录制（10.4.188.14.har）：
  POST /report-web2/a/report/tdgl/selfraisedexception/result   ← 查询（返回 HTML 结果页）
  POST /report-web2/a/report/tdgl/selfraisedexception/export   ← 导出（application/vnd.ms-excel）
两个接口都经 ``platforms.xinyidai.download.page_request`` 在已登录页面内发起同源 fetch，
再由 ``save_file`` 校验后落盘，因此不依赖 requests/py 侧 Cookie 或证书配置。

三个统计层级（statisticsLevel）：03 = 按省、04 = 按市、06 = 按支局/所/网点，
对应需求里的数据表 1/2/3；录制显示一次查询一次导出即可拿到全国数据，
不需要按省份逐个点击下载。
"""
from __future__ import annotations

import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import (
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.scenarios.yg_88._const import (
    EXPORT_FETCH_TIMEOUT,
    EXPORT_RETRY_TIMES,
    EXPORT_ROW_COUNT,
    QUERY_ECONOMY_NO,
    QUERY_IS_DATE,
    QUERY_IS_SELF_TYPE,
    QUERY_IS_SHOW_ZTDPP,
    QUERY_MAILS_PRODUCT_CODES,
    QUERY_ORG_LEVEL,
    QUERY_REPORT_TYPE,
    QUERY_STATISTICS_TYPE,
    QUERY_XTLY,
    REPORT_EXPORT,
    REPORT_LIST,
    REPORT_RESULT,
    STATISTICS_LEVELS,
)
from sudi_rpa.scenarios.yg_88._disk import stat_window, table_path


def _web():
    from packages.webdriver import webClient

    return webClient


def _open_list_page() -> None:
    """把浏览器定到报表页，保证同源 fetch 与页面上下文一致（失败不致命）。"""
    try:
        _web().open(SERVER_BASE + REPORT_LIST)
    except Exception as exc:  # 壳已打开页面时可忽略
        slog.warning("YG-88 打开报表页失败（若壳已打开可忽略）: %s", exc)


def _date_fields(start: str, end: str) -> dict[str, str]:
    """统计日期各形态字段（录制里同时提交统计日期/日期/月/年四种形态）。"""
    return {
        "statisticsDateStart": start.replace("-", ""),
        "statisticsDateEnd": end.replace("-", ""),
        "tjrqStart": start,
        "tjrqEnd": end,
        "dateStart": start,
        "dateEnd": end,
        "monthdateStart": start[:7],
        "monthdateEnd": end[:7],
        "yeardateStart": start[:4],
        "yeardateEnd": end[:4],
    }


def _result_form(start: str, end: str, level_code: str, org_code: str) -> dict[str, object]:
    form: dict[str, object] = {
        "buOrgCode": org_code,
        "orgLevel": QUERY_ORG_LEVEL,
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
    }
    form.update(_date_fields(start, end))
    form.update(
        {
            "dlvRoadseg": "",
            "ecommerceNo": QUERY_ECONOMY_NO,
            "isDate": QUERY_IS_DATE,
            "isShowZtdpp": QUERY_IS_SHOW_ZTDPP,
            "isSelfType": QUERY_IS_SELF_TYPE,
            "statisticsLevel": level_code,
            "businessUnit": "",
            "statisticsType": QUERY_STATISTICS_TYPE,
            # 多选：doseq 编码为重复字段，与页面提交一致
            "mailsProductCode": list(QUERY_MAILS_PRODUCT_CODES),
            "xtly": QUERY_XTLY,
            "planName": "",
            "planCode": "",
            "core": "",
            "isVillageUle": "",
            "reportType": QUERY_REPORT_TYPE,
        }
    )
    return form


def _export_form(start: str, end: str, level_code: str) -> dict[str, object]:
    form: dict[str, object] = {
        "provinceOrgCode": "",
        "cityOrgCode": "",
        "districtOrgCode": "",
        "code": "",
    }
    form.update(_date_fields(start, end))
    form.update(
        {
            # 导出接口用单个逗号串，不是重复字段
            "mailsProductCode": ",".join(QUERY_MAILS_PRODUCT_CODES),
            "dlvRoadseg": "",
            "employeeCode": "",
            "selfNo": "",
            "businessUnit": "",
            "statisticsType": QUERY_STATISTICS_TYPE,
            "statisticsLevel": level_code,
            "isDate": QUERY_IS_DATE,
            "reportType": QUERY_REPORT_TYPE,
            "selfType": "",
            "wlpp": "",
            "xtly": QUERY_XTLY,
            "core": "",
            "ecommerceNo": QUERY_ECONOMY_NO,
            "isShowZtdpp": QUERY_IS_SHOW_ZTDPP,
            "xzZtdpp": "",
            "employeeNameXz": "",
            "newSelfPackageParameter": "",
            "isSelfType": QUERY_IS_SELF_TYPE,
            "planCode": "",
            "planName": "",
            "isVillageUle": "",
            "drillDownBusinessUnit": "",
            "drillDownProvinceOrgCode": "",
            "drillDownCityOrgCode": "",
            "drillDownDistrictOrgCode": "",
            "drillDownCode": "",
            "parentOrgCode": "",
            "drillDownStatisticsDate": "",
            "count": EXPORT_ROW_COUNT,
            "firstDrillDownLevel": "",
            "isListDrillDown": "",
            "revertBusinessUnit": "",
            "revertProvinceOrgCode": "",
            "revertCityOrgCode": "",
            "revertDistrictOrgCode": "",
        }
    )
    return form


def _export_once(
    suffix: str,
    level_code: str,
    start: str,
    end: str,
    dest: str,
    *,
    org_code: str,
) -> None:
    timeout = int(EXPORT_FETCH_TIMEOUT.get(suffix) or 180)
    # 1) 查询：与页面点「查询」一致，结果页 HTML 本身不参与取数
    page_request(
        "POST",
        REPORT_RESULT,
        form=_result_form(start, end, level_code, org_code),
        fetch_timeout=timeout,
    )
    # 2) 导出：返回 .xls 二进制，转 base64 经槽位取回
    b64 = page_request(
        "POST",
        REPORT_EXPORT,
        form=_export_form(start, end, level_code),
        fetch_timeout=timeout,
    )
    save_file(dest, b64)


def export_tables(
    data_date: str,
    folder: str,
    *,
    org_code: str,
    suffixes: tuple[str, ...] = ("省份", "地市", "机构"),
) -> list[str]:
    """导出三张原始表到 ``folder``，返回落盘路径列表；单表异常重试三次（需求 4.1）。

    已存在且有效的表直接跳过，便于断点续跑。
    """
    level_by_suffix = {name: code for name, code in STATISTICS_LEVELS}
    start, end = stat_window(data_date)
    _open_list_page()
    saved: list[str] = []
    os.makedirs(folder, exist_ok=True)
    for suffix in suffixes:
        level_code = level_by_suffix.get(suffix)
        if not level_code:
            raise ValueError("未知统计层级：%r" % (suffix,))
        dest = table_path(folder, data_date, suffix)
        if is_valid_download_file(dest):
            slog.info("YG-88 表已存在且有效，跳过下载：%s", dest)
            saved.append(dest)
            continue
        os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
        last_exc: Exception | None = None
        for attempt in range(1, EXPORT_RETRY_TIMES + 1):
            try:
                slog.info(
                    "YG-88 导出开始 层级=%s(%s) 统计周期=%s~%s attempt=%d/%d",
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
                    start,
                    end,
                    dest,
                    org_code=org_code,
                )
                if not is_valid_download_file(dest):
                    raise ValueError("导出文件校验失败：%s" % dest)
                slog.info("YG-88 导出成功：%s", dest)
                saved.append(dest)
                last_exc = None
                break
            except Exception as exc:
                last_exc = exc
                slog.warning(
                    "YG-88 导出失败 层级=%s attempt=%d/%d：%s",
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
                "YG-88 导出「按%s」失败（已重试 %d 次）：%s"
                % (suffix, EXPORT_RETRY_TIMES, last_exc)
            ) from last_exc
    return saved
