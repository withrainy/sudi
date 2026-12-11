# -*- coding: utf-8 -*-
"""HTML .xls 结果页解析（自旧 scenario119 抽出，供 GJ-83 下载落盘）。"""
from __future__ import annotations

import base64
import html
import re

from sudi_rpa.platforms.xinyidai.download import DownloadResponseError

_HTML_XLS_CONTENT_TYPE = "application/vnd.ms-excel; charset=UTF-8"

def _decode_response(content):
    if not isinstance(content, str) or not content:
        raise DownloadResponseError('查询结果响应为空，不落盘')
    try:
        data = base64.b64decode(content, validate=True)
    except (ValueError, base64.binascii.Error) as exc:
        raise DownloadResponseError('查询结果响应不是有效 Base64：%s' % exc) from exc
    if not data:
        raise DownloadResponseError('查询结果响应为空，不落盘')
    return data

def _extract_result_table(text):
    """提取结果页的第一张可导出表格，优先 contentTable/table2excel。"""
    text = html.unescape(text)
    candidates = [
        re.search(r'<table\b[^>]*\bid\s*=\s*["\']?contentTable\b[^>]*>', text, re.I),
        re.search(r'<table\b[^>]*class\s*=\s*["\'][^"\']*table2excel[^"\']*["\'][^>]*>', text, re.I),
        re.search(r'<table\b[^>]*>', text, re.I),
    ]
    start_match = next((item for item in candidates if item), None)
    if start_match is None:
        raise DownloadResponseError('查询结果 HTML 中未找到结果表格')

    start = start_match.start()
    table_token = re.compile(r'</?table\b[^>]*>', re.I)
    depth = 0
    end = None
    for token in table_token.finditer(text, start):
        if token.group(0).lower().startswith('</'):
            depth -= 1
            if depth == 0:
                end = token.end()
                break
        else:
            depth += 1
    if end is None:
        raise DownloadResponseError('查询结果 HTML 中结果表格未闭合')
    return text[start:end]

def _build_html_xls(table_html, source_text):
    """生成与浏览器 table2excel 相容的 HTML `.xls` 文件。"""
    styles = ''.join(re.findall(r'<style\b[^>]*>.*?</style\s*>', source_text,
                                flags=re.I | re.S))
    return (
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel" '
        'xmlns="http://www.w3.org/TR/REC-html40">'
        '<meta http-equiv="content-type" content="%s">'
        '<head><meta charset="UTF-8">'
        '<!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>'
        '<x:ExcelWorksheet><x:Name>Sheet0</x:Name>'
        '<x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions>'
        '</x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook>'
        '<![endif]-->%s</head><body>%s</body></html>'
    ) % (_HTML_XLS_CONTENT_TYPE, styles, table_html)

