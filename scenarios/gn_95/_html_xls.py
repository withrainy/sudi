# -*- coding: utf-8 -*-
"""GN-95 表2 用：把「应集必集情况月报考核统计」查询结果页转成
浏览器「导出」（jquery.table2excel v1.1.1）生成的 HTML `.xls`。

平台该报表的「导出」按钮不是服务端下载接口，而是在浏览器端把
`table.table2excel` 表格克隆后拼成 HTML `.xls`（文件名带时间戳）。
接口 `POST .../urspcsshouldmust/result` 返回的是查询结果 HTML，这里
按插件同样的规则生成原始数据文件（隐藏的标题/统计日期行保留、
`.noExl` 的提示行排除、带 `hid` 类的单元格补 `colspan`、去掉 a/img/input）。
"""
from __future__ import annotations

import re

_STYLE_RE = re.compile(
    r"<style\b[^>]*\bid\s*=\s*[\"']?excel[\"']?[^>]*>(.*?)</style\s*>",
    re.I | re.S,
)
_TABLE_OPEN_RE = re.compile(
    r"<table\b[^>]*class\s*=\s*[\"'][^\"']*table2excel[^\"']*[\"'][^>]*>",
    re.I,
)
_TABLE_TOKEN_RE = re.compile(r"</?table\b[^>]*>", re.I)
_TR_RE = re.compile(r"<tr\b([^>]*)>(.*?)</tr>", re.I | re.S)
_CELL_RE = re.compile(r"<(t[dh])\b([^>]*)>(.*?)</\1>", re.I | re.S)
_CLASS_ATTR_RE = re.compile(
    r"class\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|([^\s>]+))", re.I
)
_ROWSPAN_RE = re.compile(r"rowspan\s*=\s*[\"']?(\d+)", re.I)
_COLSPAN_RE = re.compile(r"colspan\s*=\s*[\"']?(\d+)", re.I)


def _class_tokens(attrs: str) -> set[str]:
    match = _CLASS_ATTR_RE.search(attrs or "")
    if not match:
        return set()
    value = next((item for item in match.groups() if item is not None), "")
    return {token.lower() for token in value.split() if token}


def _extract_style(source: str) -> str:
    match = _STYLE_RE.search(source or "")
    if not match:
        raise ValueError("GN-95 表2 查询结果页缺少 #excel 样式")
    return match.group(1)


def _extract_table(source: str) -> str:
    text = source or ""
    start_match = _TABLE_OPEN_RE.search(text)
    if not start_match:
        raise ValueError("GN-95 表2 查询结果页缺少 table2excel 结果表")
    start = start_match.start()
    depth = 0
    end = None
    for token in _TABLE_TOKEN_RE.finditer(text, start):
        if token.group(0).lower().startswith("</"):
            depth -= 1
            if depth == 0:
                end = token.end()
                break
        else:
            depth += 1
    if end is None:
        raise ValueError("GN-95 表2 查询结果页的结果表未闭合")
    return text[start:end]


def _iter_rows(fragment: str):
    for attrs, body in _TR_RE.findall(fragment):
        if "noexl" in _class_tokens(attrs):
            continue
        cells = []
        for tag, cell_attrs, inner in _CELL_RE.findall(body):
            cells.append((tag, cell_attrs, inner))
        yield attrs, cells


def _column_count(fragment: str) -> int:
    total = 0
    for _attrs, cells in _iter_rows(fragment):
        count = 0
        for _tag, cell_attrs, _inner in cells:
            match = _COLSPAN_RE.search(cell_attrs)
            col_span = int(match.group(1)) if match else 1
            count += max(1, col_span)
        total = max(total, count)
    return total


def _strip_excluded_tags(value: str) -> str:
    # 插件 exclude_links: 去掉 <a ...> 与 </a>，保留链接文字
    value = re.sub(r"<a[^>]*>|</a\s*>", "", value, flags=re.I)
    # 插件 exclude_img: 有 alt 时保留 alt 文本，没有则移除
    def _replace_img(match):
        tag = match.group(0)
        alt = re.search(
            r"alt\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", tag, re.I
        )
        if alt:
            return next(
                (item for item in alt.groups() if item is not None), ""
            )
        return ""

    value = re.sub(r"<img[^>]*>", _replace_img, value, flags=re.I)

    # 插件 exclude_inputs: 去掉 <input ...>，有 value 时保留 value 文本
    def _replace_input(match):
        tag = match.group(0)
        val = re.search(
            r"value\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", tag, re.I
        )
        if val:
            return next(
                (item for item in val.groups() if item is not None), ""
            )
        return ""

    value = re.sub(r"<input[^>]*>|</input\s*>", _replace_input, value, flags=re.I)
    return value


def build_html_xls_from_result(source: str) -> str:
    """查询结果 HTML → table2excel 兼容的 HTML `.xls` 文本。"""
    text = source or ""
    if "应集必集情况月报考核统计" not in text or "应集邮件量" not in text:
        raise ValueError("GN-95 表2 查询结果页内容不是应集必集情况月报考核统计")
    style = _extract_style(text)
    fragment = _extract_table(text)
    total_cols = _column_count(fragment)

    rows_html: list[str] = []
    for _row_attrs, cells in _iter_rows(fragment):
        row_html = ["<tr>"]
        for _tag, cell_attrs, inner in cells:
            if "noexl" in _class_tokens(cell_attrs):
                row_html.append("<td  class='td'> </td>")
                continue
            # 原插件：单元格里若含 .noExl 子元素，整格替换为空
            if "noexl" in _class_tokens(inner):
                row_html.append("<td  class='td'> </td>")
                continue
            extras = ""
            row_span = _ROWSPAN_RE.search(cell_attrs)
            col_span = _COLSPAN_RE.search(cell_attrs)
            if row_span and int(row_span.group(1)) > 0:
                extras += " rowspan='%s' " % row_span.group(1)
            if col_span and int(col_span.group(1)) > 0:
                extras += " colspan='%s' " % col_span.group(1)
            # 结果页脚本会把 .hid（隐藏标题/统计日期）的 colSpan 设为总列数
            if "hid" in _class_tokens(cell_attrs) and not col_span and total_cols:
                extras += " colspan='%d' " % total_cols
            row_html.append(
                "<td class='td' style=\"mso-number-format:'\\@';\""
                + extras
                + ">"
                + inner
                + "</td>"
            )
        row_html.append("</tr>")
        rows_html.append("".join(row_html))

    table_html = _strip_excluded_tags("".join(rows_html))
    return (
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel" '
        'xmlns="http://www.w3.org/TR/REC-html40">'
        '<meta http-equiv="content-type" content="application/vnd.ms-excel; charset=UTF-8">'
        "<head><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>"
        "<x:ExcelWorksheet><x:Name>Sheet0</x:Name>"
        "<x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions>"
        "</x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml>"
        "<![endif]--><style type='text/css'>"
        + style
        + "</style></head><body><table>"
        + table_html
        + "</table></body></html>"
    )


def save_html_xls(source: str, dest: str) -> str:
    """把查询结果 HTML 生成 HTML `.xls` 并原子写入 dest。"""
    import os

    content = build_html_xls_from_result(source)
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    partial = dest + ".part"
    with open(partial, "w", encoding="utf-8", newline="") as handle:
        handle.write(content)
    os.replace(partial, dest)
    return dest
