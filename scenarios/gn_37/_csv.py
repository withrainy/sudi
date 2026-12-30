# -*- coding: utf-8 -*-
"""GN-37 原始 CSV 逐行读取。

全量约 300MB、60 万行、45 列。只逐行取出制表要用的列，不要把整表收成 list
或经浏览器 base64 拉回。长数字在文件里是 Excel 文本公式 ``="..."``，金额带千分位。
"""
from __future__ import annotations

import csv
import os
from decimal import Decimal, InvalidOperation
from typing import Iterator, NamedTuple

WAN = Decimal("10000")
EXPRESS_BUSINESSES = frozenset({"特快专递", "电商标快"})
PARCEL_BUSINESS = "快递包裹"
OVERDUE_BUSINESSES = EXPRESS_BUSINESSES | {PARCEL_BUSINESS}


class RawRecord(NamedTuple):
    month: str
    customer_code: str
    province: str
    business: str
    overdue: Decimal


_COLUMNS = ("统计月份", "客户编码", "省份", "业务", "账期外欠费")


def unwrap_excel_text(value: str) -> str:
    """``="202611"`` → ``202611``；普通文本原样返回。"""
    text = (value or "").strip()
    if len(text) >= 3 and text.startswith('="') and text.endswith('"'):
        return text[2:-1]
    return text


def parse_amount(value: str) -> Decimal:
    text = unwrap_excel_text(value).replace(",", "").strip()
    if not text:
        raise ValueError("金额为空")
    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise ValueError("金额无法解析：%r" % value) from exc


def iter_raw_records(path: str) -> Iterator[RawRecord]:
    """按行产出制表所需字段。调用方只做聚合，不要把返回值收成列表。"""
    if not path or not os.path.isfile(path):
        raise FileNotFoundError("GN-37 原始表不存在：%s" % path)
    with open(path, "r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        try:
            header = [cell.strip() for cell in next(reader)]
        except StopIteration as exc:
            raise ValueError("GN-37 原始表为空：%s" % path) from exc
        index = {name: pos for pos, name in enumerate(header)}
        missing = [name for name in _COLUMNS if name not in index]
        if missing:
            raise ValueError("GN-37 原始表缺少列：%s" % "、".join(missing))
        positions = tuple(index[name] for name in _COLUMNS)
        need = max(positions)
        for row_no, row in enumerate(reader, start=2):
            if len(row) <= need:
                raise ValueError(
                    "GN-37 原始表第 %d 行列数不足：%d" % (row_no, len(row))
                )
            month, customer, province, business, overdue = (
                row[pos] for pos in positions
            )
            yield RawRecord(
                month=unwrap_excel_text(month),
                customer_code=unwrap_excel_text(customer),
                province=(province or "").strip(),
                business=(business or "").strip(),
                overdue=parse_amount(overdue),
            )


def sum_overdue_by_province(path: str) -> dict[str, Decimal]:
    """按省汇总账期外欠费（万元）。只计特快专递/电商标快/快递包裹且欠费>0。"""
    totals: dict[str, Decimal] = {}
    for row in iter_raw_records(path):
        if row.business not in OVERDUE_BUSINESSES:
            continue
        if row.overdue <= 0:
            continue
        if not row.province:
            continue
        totals[row.province] = totals.get(row.province, Decimal("0")) + row.overdue
    return {province: amount / WAN for province, amount in totals.items()}
