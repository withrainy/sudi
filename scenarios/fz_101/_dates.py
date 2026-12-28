# -*- coding: utf-8 -*-
"""FZ-101 日期工具（数据日期、发送日期、结果文件名日期）。"""
from __future__ import annotations

import datetime as dt
import re
from typing import Any

from sudi_rpa.scenarios.fz_101._const import DEFAULT_TIMEZONE_HOURS

SHANGHAI_TZ = dt.timezone(dt.timedelta(hours=DEFAULT_TIMEZONE_HOURS))


def now_shanghai() -> dt.datetime:
    return dt.datetime.now(SHANGHAI_TZ)


def today_shanghai() -> dt.date:
    return now_shanghai().date()


def parse_iso_date(value: Any) -> dt.date | None:
    """宽松解析日期：date/datetime、yyyy-MM-dd、yyyy/MM/dd、yyyyMMdd 或带时间串。"""
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value or "").strip()
    if not text:
        return None
    match = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", text)
    if match:
        try:
            return dt.date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            return None
    match = re.match(r"^(\d{4})(\d{2})(\d{2})", text)
    if match:
        try:
            return dt.date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            return None
    return None


def normalize_date_text(value: Any) -> str:
    day = parse_iso_date(value)
    return day.isoformat() if day else ""


def ymd_compact(value: Any) -> str:
    day = parse_iso_date(value)
    return day.strftime("%Y%m%d") if day else ""


def ymd_from_compact(value: Any) -> str:
    """``20261221`` → ``2026-12-21``；无法解析返回空串。"""
    text = str(value or "").strip()
    if len(text) == 8 and text.isdigit():
        return "%s-%s-%s" % (text[0:4], text[4:6], text[6:8])
    return normalize_date_text(text)


def date_label(value: Any) -> str:
    """结果文件名里的日期：``12月21日``（不补前导 0）。"""
    day = parse_iso_date(value)
    if day is None:
        return ""
    return "%d月%d日" % (day.month, day.day)


def date_from_ms(value: Any) -> dt.date | None:
    """飞书消息 create_time（毫秒时间戳）→ 东八区日期。"""
    text = str(value or "").strip()
    if not text:
        return None
    try:
        stamp = float(text) / 1000.0
    except (TypeError, ValueError):
        return None
    try:
        return dt.datetime.fromtimestamp(stamp, SHANGHAI_TZ).date()
    except (OverflowError, OSError, ValueError):
        return None


def shift_date(value: Any, days: int) -> dt.date | None:
    day = parse_iso_date(value)
    if day is None:
        return None
    return day + dt.timedelta(days=days)
