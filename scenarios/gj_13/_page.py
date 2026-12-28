# -*- coding: utf-8 -*-
"""GJ-13 取数：同源请求「出口全程时限」，不点页面。

1. 打开报表页，建立 report-web 会话；
2. POST /result 查询，从汇总行第一个「延误量」的链接读出明细参数；
3. GET /detail 打开明细页，读出 exportForm；
4. POST /exportDetailOss，按返回的 OSS 链接下载邮件明细 CSV。

查询、明细链接和导出字段依据 2026-12-28 的 13-GJ 录制。明细页表单
action 仍写着 /export，但「导出」按钮实际提交 /exportDetailOss。
"""
from __future__ import annotations

import base64
import datetime as dt
import html
import json
import os
import re
import time
import urllib.request
from html.parser import HTMLParser
from typing import Any
from urllib.parse import urlencode

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE
from sudi_rpa.platforms.xinyidai.download import page_request
from sudi_rpa.scenarios.gj_13._const import COUNTRIES, DEMAND, QUERY_CODES
from sudi_rpa.scenarios.gj_13._detail import iter_csv

REPORT = "/report-web/a/report/exportwholelimitnew"
LIST_PATH = REPORT + "/list"
RESULT_PATH = REPORT + "/result"
DETAIL_PATH = REPORT + "/detail"
EXPORT_OSS_PATH = REPORT + "/exportDetailOss"
MAX_RETRIES = 3
QUERY_TIMEOUT = 300
DETAIL_TIMEOUT = 300
EXPORT_TIMEOUT = 900
OSS_TIMEOUT = 900
_AJAX_HEADERS = {
    "X-Requested-With": "XMLHttpRequest",
    "Accept": "application/json, text/javascript, */*; q=0.01",
}

# 国家代码 → 名称，来自录制中 listcountrykhl 的返回
COUNTRY_NAMES = {
    "AM": "亚美尼亚", "AU": "澳大利亚", "AZ": "阿塞拜疆", "BR": "巴西", "BY": "白俄罗斯",
    "CA": "加拿大", "DE": "德国", "ES": "西班牙", "FR": "法国", "GB": "英国", "IT": "意大利",
    "JP": "日本", "KG": "吉尔吉斯斯坦", "KR": "韩国", "KZ": "哈萨克斯坦", "RU": "俄罗斯",
    "US": "美国", "UZ": "乌兹别克斯坦",
}
ALL_CONTINENTS = ("AFRICA", "AMERICA", "ANTARCTICA", "ASIA", "EUROPE", "KHL", "OCEANIA",
                  "ZD12", "OZ14")
ALL_CONTINENT_NAMES = ("非洲", "美洲", "南极洲", "亚洲", "欧洲", "卡哈拉", "大洋洲", "重点12国",
                       "欧洲14国")
_DETAIL_CALL = re.compile(r"onclickShowDetail\(([^)]*)\)")


class _Forms(HTMLParser):
    """收集页面里各表单的成功控件，等价于浏览器提交表单时带的字段。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.forms: dict[str, dict[str, Any]] = {}
        self._form: dict[str, Any] | None = None
        self._select: dict[str, Any] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attr = {k: (v or "") for k, v in attrs}
        if tag == "form":
            key = attr.get("id") or attr.get("name") or ""
            self._form = self.forms.setdefault(
                key, {"action": attr.get("action", ""), "fields": []})
        elif self._form is None:
            return
        elif tag == "input" and attr.get("name"):
            kind = attr.get("type", "text").lower()
            if kind in ("submit", "button", "reset", "image", "file"):
                return
            if kind in ("checkbox", "radio") and "checked" not in attr:
                return
            self._form["fields"].append((attr["name"], attr.get("value", "")))
        elif tag == "select" and attr.get("name"):
            self._select = {"name": attr["name"], "multiple": "multiple" in attr,
                            "options": []}
        elif tag == "option" and self._select is not None:
            self._select["options"].append((attr.get("value", ""), "selected" in attr))

    def handle_endtag(self, tag: str) -> None:
        if tag == "select" and self._select is not None and self._form is not None:
            chosen = [v for v, s in self._select["options"] if s]
            if not chosen and self._select["options"] and not self._select["multiple"]:
                chosen = [self._select["options"][0][0]]
            self._form["fields"].extend((self._select["name"], v) for v in chosen)
            self._select = None
        elif tag == "form":
            self._form = None


def _forms(page: str) -> dict[str, dict[str, Any]]:
    parser = _Forms()
    parser.feed(page)
    return parser.forms


def _text(b64: str) -> str:
    return base64.b64decode(b64).decode("utf-8", "replace")


def _open_report() -> None:
    from packages.webdriver import webClient

    webClient.open(SERVER_BASE + LIST_PATH)


def _week_fields(today: dt.date) -> dict[str, str]:
    """页面默认的周、月字段：上一完整周（周一～周日）、上月。

    2026-12-28（周一）录制里查询页默认是 20261221～20261227、202611。
    查询按日期段时这两项不参与筛选，照页面原样提交。
    """
    last_monday = today - dt.timedelta(days=today.weekday() + 7)
    last_month = (today.replace(day=1) - dt.timedelta(days=1)).strftime("%Y%m")
    return {"weekbeginDate": last_monday.strftime("%Y%m%d"),
            "weekendDate": (last_monday + dt.timedelta(days=6)).strftime("%Y%m%d"),
            "monthbeginDate": last_month, "monthendDate": last_month}


def result_form(start: dt.date, end: dt.date, today: dt.date | None = None) -> dict[str, Any]:
    codes = QUERY_CODES["destCountryCode"].split(",")
    names = [COUNTRY_NAMES[c] for c in codes]
    if sorted(names) != sorted(COUNTRIES):
        raise ValueError("GJ-13 国家代码表与国家名单不一致")
    form: dict[str, Any] = {
        "userProvinceCode": "", "userCityCode": "", "userOrgCode": "", "userCountyCode": "",
        "workSect": QUERY_CODES["workSect"], "provinceCode": "", "cityCode": "",
        "countyCode": "", "orgCode": "",
        "destContinentCode": ",".join(ALL_CONTINENTS),
        "destCountryCode": QUERY_CODES["destCountryCode"],
        "timeLimit": QUERY_CODES["timeLimit"], "ecommerceNo": "",
        "transType": QUERY_CODES["transType"], "transClass": "", "next": "0", "productCode": "",
        "destContinentNameShow": ",".join(ALL_CONTINENT_NAMES),
        "destCountryNameShow": ",".join(names), "param1": "", "param2": "", "destOrg": "",
        "workSectName": QUERY_CODES["workSect"].split(","),
        "destContinentName": list(ALL_CONTINENTS), "destCountryName": codes,
        "DWM": "day", "beginDate": start.strftime("%Y%m%d"), "endDate": end.strftime("%Y%m%d"),
        "transTypeName": [QUERY_CODES["transType"]], "flightNumber": "", "newFlightNumber": "",
        "senderName": "", "sender": "",
        "acRate1": "50", "acRate2": "90", "vipFlag": "",
        "TJ": QUERY_CODES["TJ"], "timeLimitName": QUERY_CODES["timeLimit"].split(","),
        "jiankongtype": QUERY_CODES["jiankongtype"], "dataSource": "",
        "tdtjfs": "0", "tcType": "1", "isZr": "0",
    }
    form.update(_week_fields(today or dt.date.today()))
    return form


def _args(call_args: str) -> list[str]:
    """onclickShowDetail 的参数全是单引号字符串；国家代码里有逗号，按引号取。"""
    args = re.findall(r"'([^']*)'", call_args)
    if len(args) != 10:
        raise ValueError("GJ-13 明细链接参数个数不对：%s" % call_args)
    return args


def first_delay(result_html: str) -> tuple[int, str]:
    """汇总行第一个「延误量」（所选第一个 N 日准时率，GJ-13 为 3 天）：返回（件数, 明细链接参数串）。"""
    for row in re.findall(r"<tr.*?</tr>", result_html, re.S):
        cells = re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", row, re.S)
        if not cells or html.unescape(re.sub(r"<[^>]+>", "", cells[0])).strip() != "汇总":
            continue
        for cell in cells:
            call = _DETAIL_CALL.search(cell)
            if call:
                args = _args(call.group(1))
                if len(args) >= 9 and args[7] == "1":
                    return int(args[8]), call.group(1)
        raise ValueError("GJ-13 汇总行没有第一个「延误量」的明细链接")
    raise ValueError("GJ-13 查询结果里没有汇总行")


def detail_query(result_html: str, call_args: str) -> str:
    """按结果页 onclickShowDetail 的拼法生成明细页查询串，条件取自结果页的导出表单。"""
    form = _forms(result_html).get("exportForm")
    if not form:
        raise ValueError("GJ-13 查询结果页没有导出表单，无法确定查询条件")
    f = dict(form["fields"])
    missing = [k for k in ("workSect", "timeLimit", "DWM", "beginDate", "endDate",
                           "weekbeginDate", "weekendDate", "monthbeginDate",
                           "monthendDate", "TJ", "transType", "jiankongtype")
               if k not in f]
    if missing:
        raise ValueError("GJ-13 查询结果页导出表单缺少字段 %s" % missing)
    a = _args(call_args)
    pairs = [
        ("productCode", f.get("productCode", "")), ("vipFlag", f.get("vipFlag", "")),
        ("userProvinceCode", ""), ("userCityCode", ""), ("userCountyCode", ""),
        ("userOrgCode", ""), ("provinceCode", a[0]), ("cityCode", a[1]), ("orgCode", a[3]),
        ("workSect", f["workSect"]), ("destCountryCode", a[5]), ("destOrgCode", a[6]),
        ("destOrg", ""), ("timeLimit", f["timeLimit"]), ("DWM", f["DWM"]),
        ("beginDate", f["beginDate"]), ("endDate", f["endDate"]),
        ("weekbeginDate", f["weekbeginDate"]), ("weekendDate", f["weekendDate"]),
        ("monthbeginDate", f["monthbeginDate"]), ("monthendDate", f["monthendDate"]),
        ("TJ", f["TJ"]), ("ecommerceNo", ""), ("transType", f["transType"]),
        ("newFlightNumber", ""), ("countyCode", a[2]), ("sender", a[4]),
        ("limitN", a[7]), ("shuliang", a[8]), ("dataSource", ""), ("flightNumber", ""),
        ("tdtjfs", f.get("tdtjfs", "0")), ("jiankongtype", f["jiankongtype"]),
        ("transClass", f.get("transClass", "")), ("tcType", f.get("tcType", "1")),
        ("isZr", f.get("isZr", "0")),
    ]
    return urlencode(pairs)


def export_fields(detail_html: str) -> list[tuple[str, str]]:
    """明细页 exportForm 的字段。表单 action 是 /export，实际导出地址以页面脚本为准。"""
    form = _forms(detail_html).get("exportForm")
    if not form:
        raise ValueError("GJ-13 明细页没有导出表单")
    fields = list(form["fields"])
    values = dict(fields)
    missing = [k for k in ("workSect", "timeLimit", "beginDate", "endDate",
                           "limitN", "shuliang", "isAll") if k not in values]
    if missing:
        raise ValueError("GJ-13 明细页导出表单缺少字段 %s" % missing)
    return fields


def oss_url(payload_text: str) -> str:
    """exportDetailOss 返回 JSON：status=success，message 为 CSV 直链。"""
    try:
        payload = json.loads(payload_text)
    except ValueError as exc:
        raise ValueError("GJ-13 明细导出返回不是 JSON：%s" % payload_text[:120]) from exc
    if not isinstance(payload, dict) or str(payload.get("status") or "").lower() != "success":
        raise ValueError("GJ-13 明细导出失败：%s" % payload)
    url = str(payload.get("message") or "").strip()
    if not url.startswith("http"):
        raise ValueError("GJ-13 明细导出未返回有效下载链接：%r" % payload)
    return url


def _download_oss(url: str, dest: str) -> None:
    """OSS 直链按块落盘。明细可达数十万行，不能经页面 fetch 再 base64 拉回。"""
    partial = dest + ".part"
    req = urllib.request.Request(url, headers={"User-Agent": "sudi_rpa/GJ-13"})
    try:
        with urllib.request.urlopen(req, timeout=OSS_TIMEOUT) as resp, open(partial, "wb") as out:
            while True:
                chunk = resp.read(1024 * 1024)
                if not chunk:
                    break
                out.write(chunk)
        os.replace(partial, dest)
    except Exception:
        if os.path.isfile(partial):
            os.remove(partial)
        raise


def _check_csv(path: str) -> None:
    with open(path, "rb") as stream:
        head = stream.read(512).lstrip()
    if head[:1] == b"<" or head[:2] == b"PK":
        raise ValueError("GJ-13 导出内容不是 CSV（开头 %r）" % head[:40])
    if next(iter_csv(path), None) is None:
        raise ValueError("GJ-13 导出的明细没有数据行")


def _download_once(path: str, start: dt.date, end: dt.date) -> int:
    _open_report()
    result_html = _text(page_request("POST", RESULT_PATH, form=result_form(start, end),
                                     fetch_timeout=QUERY_TIMEOUT))
    count, call_args = first_delay(result_html)
    if count <= 0:
        raise ValueError("GJ-13 汇总延误量为 %d，没有可导出的明细" % count)
    query = detail_query(result_html, call_args)
    detail_html = _text(page_request("GET", DETAIL_PATH + "?" + query,
                                     fetch_timeout=DETAIL_TIMEOUT))
    fields = export_fields(detail_html)
    slog.info("GJ-13 明细 %d 件，导出 %s", count, EXPORT_OSS_PATH)
    payload = _text(page_request("POST", EXPORT_OSS_PATH, form=_multi(fields),
                                 headers=_AJAX_HEADERS, fetch_timeout=EXPORT_TIMEOUT))
    temp = path + ".part.csv"
    try:
        _download_oss(oss_url(payload), temp)
        _check_csv(temp)
        os.replace(temp, path)
    finally:
        if os.path.isfile(temp):
            os.remove(temp)
    return count


def _multi(fields: list[tuple[str, str]]) -> dict[str, Any]:
    """同名字段合并成列表，交给 page_request 按重复键提交。"""
    form: dict[str, Any] = {}
    for key, value in fields:
        if key in form:
            form[key] = (form[key] if isinstance(form[key], list) else [form[key]]) + [value]
        else:
            form[key] = value
    return form


def download_detail(path: str, start: dt.date, end: dt.date) -> int:
    """下载一周邮件明细，失败重试共 3 次；返回汇总行显示的件数。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    last_error: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            slog.info("%s 下载明细 %s～%s 第 %d/%d 次", DEMAND, start, end, attempt, MAX_RETRIES)
            return _download_once(path, start, end)
        except Exception as exc:
            last_error = exc
            slog.warning("%s 下载明细失败 第 %d/%d 次：%s", DEMAND, attempt, MAX_RETRIES, exc)
            if attempt < MAX_RETRIES:
                time.sleep(3)
    raise RuntimeError("%s 明细下载失败（已试 %d 次）：%s" % (DEMAND, MAX_RETRIES, last_error)) from last_error
