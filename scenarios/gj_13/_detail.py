# -*- coding: utf-8 -*-
"""GJ-13 邮件明细 CSV → 各寄达路向 90 分位（等价 Excel PERCENTILE.INC）。"""
from __future__ import annotations

import codecs
import csv
import datetime as dt
import re
from collections import defaultdict
from typing import Any, Iterable, Iterator, Mapping

TOTAL = "重点线路汇总"
NO_DATA = "#NUM!"

_DAY_FIELDS = {
    "全程": "全程时限(天)",
    "leg1": "leg1时限(天)",
    "leg2": "leg2时限(天)",
    "leg3": "leg3时限(天)",
}
_DIFF_FIELDS = {
    "出口互换局封发-交换站解车": ("出口邮件直封封发emc(第一次)", "交换站解车时间(最新)"),
    "交换站解车-交航": ("交换站解车时间(最新)", "交航时间"),
    "交航-承运商接收": ("交航时间", "承运商接收"),
    "承运商接收-启运": ("承运商接收", "启运信息"),
    "启运-送交境外邮政": ("启运信息", "抵达目的地"),
    "送交境外邮政-境外总包接收": ("抵达目的地", "总包到达寄达地resdes"),
    "总包接收-互换局开拆": ("总包到达寄达地resdes", "到达境外进口互换局emd"),
}
METRICS = tuple(_DAY_FIELDS) + tuple(_DIFF_FIELDS)
REQUIRED_COLUMNS = frozenset(
    {"邮件号", "寄达国家/地区"} | set(_DAY_FIELDS.values())
    | {c for pair in _DIFF_FIELDS.values() for c in pair})

_DATE_RE = re.compile(r"\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})")


def detect_encoding(path: str) -> str:
    with open(path, "rb") as stream:
        head = stream.read(65536)
    try:
        codecs.getincrementaldecoder("utf-8")().decode(head)
        return "utf-8-sig"
    except UnicodeDecodeError:
        return "gb18030"


def iter_csv(path: str) -> Iterator[dict[str, str]]:
    with open(path, encoding=detect_encoding(path), newline="") as stream:
        reader = csv.DictReader(stream)
        reader.fieldnames = [(n or "").strip() for n in reader.fieldnames or []]
        missing = sorted(REQUIRED_COLUMNS - set(reader.fieldnames))
        if missing:
            raise ValueError("GJ-13 邮件明细缺少列 %s：%s" % (missing, path))
        yield from reader


def _day(value: Any) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    match = _DATE_RE.match(str(value or ""))
    return dt.date(*map(int, match.groups())) if match else None


def _number(value: Any) -> float | None:
    text = str(value if value is not None else "").strip()
    return float(text) if text else None


def percentile90(values: list[float]) -> float | int | str:
    if not values:
        return NO_DATA
    ordered = sorted(values)
    position = (len(ordered) - 1) * 0.9
    low = int(position)
    high = min(low + 1, len(ordered) - 1)
    result = round(ordered[low] + (ordered[high] - ordered[low]) * (position - low), 10)
    return int(result) if result == int(result) else result


def compute_p90(rows: Iterable[Mapping[str, Any]]) -> tuple[dict[str, dict[str, Any]], int]:
    """返回（{寄达路向: {指标: P90}}, 明细行数）；路向含国家、国家+类型、汇总。"""
    buckets: dict[str, dict[str, list[float]]] = defaultdict(lambda: defaultdict(list))
    count = 0
    for row in rows:
        mail_no = str(row.get("邮件号") or "").strip()
        country = str(row.get("寄达国家/地区") or "").strip()
        if not mail_no:
            continue
        count += 1
        kind = "EMS" if mail_no.startswith("E") else "e邮宝"
        values = {m: _number(row.get(c)) for m, c in _DAY_FIELDS.items()}
        for metric, (begin, finish) in _DIFF_FIELDS.items():
            first, last = _day(row.get(begin)), _day(row.get(finish))
            days = (last - first).days if first and last else None
            values[metric] = days if days is not None and 0 <= days < 4000 else None
        for metric, value in values.items():
            if value is None:
                continue
            for key in (country, country + kind, TOTAL):
                buckets[key][metric].append(value)
    if not count:
        raise ValueError("GJ-13 邮件明细没有数据行")
    return ({key: {m: percentile90(data.get(m, [])) for m in METRICS}
             for key, data in buckets.items()}, count)
