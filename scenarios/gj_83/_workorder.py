# -*- coding: utf-8 -*-
"""GJ-83（原 task 125 / 登记册 83-GJ）· 互换局处理时限每周通报。

查询区间：最近一个已结束的「周二～周一」自然周（不是旧版运行日−3 再滑 7 天）。
模板：结果为代码生成的 Excel 2003 XML，无单独 xlsx 模板。
由旧 scenario125.py 迁入。
"""


import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from html import escape
from html.parser import HTMLParser
import os
import re
import time
from xml.etree import ElementTree

from sudi_rpa import logger as slog
def _web():
    from packages.webdriver import webClient
    return webClient

from sudi_rpa.platforms.xinyidai.download import SERVER_BASE, page_request
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.handler_base import _to_date
from sudi_rpa.scenarios.gj_83._html_xls import (
    _build_html_xls, _decode_response, _extract_result_table,
)


_ENTRY = '/report-intl-web/a/reportIntl/handlelimit/list'
_EXPORT_RESULT = '/report-intl-web/a/reportIntl/handlelimit/result'
_IMPORT_RESULT = '/report-intl-web/a/reportIntl/handlelimitimport/result'
_NON_EMS = ('EYB', 'PCL', 'UR', 'UX', 'UN', 'LET')
_METRIC_HEADERS = (
    ('（总包）上一环节发运-接收', '总包接收率'),
    ('（邮件）接收-开拆', '开拆率'),
    ('（邮件）开拆-封发', '封发率'),
    ('（邮件）接收-发运', '及时率'),
    ('（总包）发运-寄达局接收', '发运率'),
)
_METRIC_NAMES = ('总包接收率', '邮件开拆率', '邮件封发率', None, '总包发运率')
_THRESHOLDS = {
    '经济出口': (98, 98, 98, 95, 98),
    '特快出口': (98, 98, 98, 96, 98),
    '进口': (98, 98, 98, 95, 98),
}
_CATEGORIES = ('经济出口', '特快出口', '进口')
_DISPLAY_NAMES = {'经济出口': '出口经济类', '特快出口': '出口特快类', '进口': '进口类'}
_SHORT_NAMES = {'石家庄': '石庄', '呼和浩特': '呼市',
                '哈尔滨': '哈市', '乌鲁木齐': '乌市'}
_RED_STYLE = 'bad'
_XML_NS = 'urn:schemas-microsoft-com:office:spreadsheet'
_RETRY_COUNT = 3


class _TableParser(HTMLParser):
    """展开导出 HTML 的跨行/跨列单元格，并保存合并范围。"""

    def __init__(self, text):
        super().__init__(convert_charrefs=True)
        self.depth = 0
        self.raw_rows = []
        self.row = None
        self.row_attrs = {}
        self.skip_row = False
        self.cell = None
        self.feed(text)
        self.close()

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == 'table':
            self.depth += 1
        elif self.depth == 1 and tag == 'tr':
            self.row_attrs = attrs
            classes = set(attrs.get('class', '').lower().split())
            self.skip_row = (
                attrs.get('id', '').lower() in ('help', 'hint')
                or 'noexl' in classes
            )
            self.row = None if self.skip_row else []
        elif self.depth == 1 and tag in ('td', 'th') and self.row is not None:
            self.cell = {
                'text': [],
                'attrs': attrs,
                'rowspan': max(1, int(attrs.get('rowspan', '1'))),
                'colspan': max(1, int(attrs.get('colspan', '1'))),
            }
        elif tag == 'br' and self.cell is not None:
            self.cell['text'].append('\n')

    def handle_data(self, data):
        if self.cell is not None:
            self.cell['text'].append(data)

    def handle_endtag(self, tag):
        if tag in ('td', 'th') and self.cell is not None:
            self.row.append(self.cell)
            self.cell = None
        elif tag == 'tr' and self.depth == 1:
            if self.row:
                has_text = any(''.join(cell['text']).strip() for cell in self.row)
                has_helper_cell = any(
                    cell['attrs'].get('id', '').lower() in ('help', 'hint')
                    for cell in self.row
                )
                if has_text or not has_helper_cell:
                    self.raw_rows.append(self.row)
            self.row = None
            self.row_attrs = {}
            self.skip_row = False
        elif tag == 'table' and self.depth:
            self.depth -= 1

    def expanded(self):
        values = {}
        merges = {}
        for row_index, cells in enumerate(self.raw_rows):
            column = 0
            for cell in cells:
                while (row_index, column) in values:
                    column += 1
                text = ' '.join(''.join(cell['text']).split())
                down = cell['rowspan']
                across = cell['colspan']
                if down > 1 or across > 1:
                    merges[(row_index, column)] = (down, across)
                for row_offset in range(down):
                    for col_offset in range(across):
                        values[(row_index + row_offset, column + col_offset)] = (
                            text if row_offset == 0 and col_offset == 0 else '')
                column += across
        if not values:
            return [], {}
        nrows = max(row for row, _ in values) + 1
        ncols = max(col for _, col in values) + 1
        rows = [[values.get((row, col), '') for col in range(ncols)]
                for row in range(nrows)]
        return rows, merges


def latest_completed_tuesday_monday(run_day):
    """最近一个已结束的周二～周一：截止日=运行日所在周的周一（当天周一则含当天）。"""
    day = _to_date(run_day)
    end = day - datetime.timedelta(days=day.weekday())
    start = end - datetime.timedelta(days=6)
    return start, end


def _period(data_date):
    """``data_date`` 必须是目标周周二（周起始）；查询窗=该日～+6（周一）。"""
    start = _to_date(data_date)
    if start.weekday() != 1:
        raise ValueError(
            "GJ-83 周报数据日必须是周二，收到 %s（weekday=%s）"
            % (start.isoformat(), start.weekday())
        )
    return start, start + datetime.timedelta(days=6)


def _period_label(start, end):
    return '%s.%s-%s.%s' % (start.month, start.day, end.month, end.day)


def _filename(category, start, end):
    return '互换局处理时限汇总%s%s.xls' % (
        category, _period_label(start, end))


def _forms(start, end, category):
    """复现录制字段；业务指标列由源表表头定位。"""
    # 辅助周区间是统计开始日之前（若开始日为周日则含当日）的完整周。
    week_end = start - datetime.timedelta(days=(start.weekday() + 1) % 7)
    week_start = week_end - datetime.timedelta(days=6)
    month_end = end.replace(day=1) - datetime.timedelta(days=1)
    direction = 'I' if category == '进口' else 'E'
    work_sect = (() if category == '进口' else
                 ('EMS',) if category == '特快出口' else _NON_EMS)
    form = {
        'provinceCode': '', 'orgCode': '', 'workSect': ','.join(work_sect),
        'destCountryCode': '', 'transType': '', 'workType': '',
        'impExp': direction,
    }
    if direction == 'E':
        # 浏览器多选项会以重复的 workSectCode 键提交；119 的 page_request
        # 对 list 使用 urlencode(doseq=True)，与录制一致。
        form['workSectCode'] = list(work_sect) if len(work_sect) > 1 else work_sect[0]
    form.update({
        'isHaiguan': '1', 'cysleState': 'day',
        'beginDate': start.strftime('%Y%m%d'),
        'endDate': end.strftime('%Y%m%d'),
        'weekbeginDate': week_start.strftime('%Y%m%d'),
        'weekendDate': week_end.strftime('%Y%m%d'),
        'monthbeginDate': month_end.strftime('%Y%m'),
        'monthendDate': month_end.strftime('%Y%m'),
    })
    endpoint = _IMPORT_RESULT if direction == 'I' else _EXPORT_RESULT
    return endpoint, form


def _find_summary_row_index(rows):
    """按“汇总”及相邻破折号标记定位汇总行。"""
    for i, row in enumerate(rows):
        for col, value in enumerate(row):
            if value == '汇总' and any(
                    neighbor in ('——', '—', '-')
                    for neighbor in row[max(0, col - 1):col] + row[col + 1:col + 2]):
                return i
    return None


def _normalize_header(value):
    value = str(value or '').strip().lower()
    return re.sub(r'[\s\u3000（）()·:：\-－—–]+', '', value)


def _header_group_by_column(rows, merges, group_row):
    labels = [''] * len(rows[group_row])
    for col, value in enumerate(rows[group_row]):
        if not value:
            continue
        _, width = merges.get((group_row, col), (1, 1))
        for target_col in range(col, min(col + width, len(labels))):
            labels[target_col] = value
    return labels


def _resolve_layout(rows, merges):
    """从两层表头定位指标列和机构字段，不依赖列号或表总列数。"""
    title_idx = next((i for i, row in enumerate(rows[:10])
                      if any('互换局处理时限汇总' in cell for cell in row)), None)
    if title_idx is None:
        raise ValueError('125 不是互换局处理时限汇总表')

    date_idx = next((i for i, row in enumerate(rows[:10])
                     if any('统计日期' in cell for cell in row)), None)
    if date_idx is None:
        raise ValueError('125 缺少统计日期行')

    resolved_headers = None
    for leaf_row in range(1, min(12, len(rows))):
        group_row = leaf_row - 1
        groups = _header_group_by_column(rows, merges, group_row)
        metric_columns = []
        for expected_group, expected_leaf in _METRIC_HEADERS:
            group_key = _normalize_header(expected_group)
            leaf_key = _normalize_header(expected_leaf)
            matches = [col for col, leaf in enumerate(rows[leaf_row])
                       if _normalize_header(groups[col]) == group_key
                       and _normalize_header(leaf) == leaf_key]
            if len(matches) != 1:
                metric_columns = []
                break
            metric_columns.append(matches[0])
        if metric_columns:
            resolved_headers = (group_row, leaf_row, groups, metric_columns)
            break
    if resolved_headers is None:
        raise ValueError('125 无法根据两层表头唯一定位五项指标列')

    group_row, leaf_row, groups, metric_columns = resolved_headers
    labels = rows[group_row]

    def find_column(label):
        key = _normalize_header(label)
        matches = [col for col, value in enumerate(labels)
                   if _normalize_header(value) == key]
        if len(matches) != 1:
            raise ValueError('125 无法唯一定位“%s”列' % label)
        return matches[0]

    return {
        'title_row': title_idx,
        'date_row': date_idx,
        'group_row': group_row,
        'leaf_row': leaf_row,
        'metric_columns': tuple(metric_columns),
        'org_column': find_column('互换局'),
        'province_column': find_column('省份'),
        'org_code_column': find_column('机构代码'),
    }


def _read_source_bytes(payload, start, end, category):
    if not payload.lstrip().lower().startswith((b'<html', b'<!doctype html')):
        raise ValueError('125 源表不是浏览器导出的 HTML .xls')
    text = payload.decode('utf-8-sig')
    rows, merges = _TableParser(text).expanded()
    if len(rows) < 6:
        raise ValueError('125 %s 表格结构异常：行数=%s，列数=%s' % (
            category, len(rows), len(rows[0]) if rows else 0))
    try:
        layout = _resolve_layout(rows, merges)
    except ValueError as exc:
        raise ValueError('125 %s 表头结构异常：%s' % (category, exc)) from exc

    # 日期需要与本次查询区间一致，避免错用旧表或登录页。
    found = [datetime.date(*map(int, item)) for item in re.findall(
        r'(20\d{2})年(\d{1,2})月(\d{1,2})日', rows[layout['date_row']][0])]
    if found != [start, end]:
        raise ValueError('125 %s 统计日期不符：%s，预期 %s~%s' % (
            category, rows[layout['date_row']][0], start, end))

    summary_idx = _find_summary_row_index(rows)
    if summary_idx is None or summary_idx <= layout['leaf_row']:
        raise ValueError('125 %s 缺少汇总行' % category)
    layout['summary_row'] = summary_idx
    data_rows = rows[summary_idx + 1:]
    org_column = layout['org_column']
    if not any(row[org_column] not in ('', '——') for row in data_rows):
        raise ValueError('125 %s 没有互换局数据行' % category)
    return rows, merges, layout


def _source_is_valid(path, start, end, category):
    if not os.path.isfile(path):
        return False
    try:
        with open(path, 'rb') as stream:
            _read_source_bytes(stream.read(), start, end, category)
        return True
    except (OSError, UnicodeError, ValueError):
        return False


def _inject_table_headers(table_html, start, end, category):
    """补齐页面通过前端 JS 注入到 #hidde 和 #hiddde 的报表标题与统计日期行。"""
    source_rows, _ = _TableParser(table_html).expanded()
    if not source_rows:
        raise ValueError('125 %s 查询结果中没有可导出的表格行' % category)
    expected_cols = len(source_rows[0])
    start_str = start.strftime('%Y年%m月%d日')
    end_str = end.strftime('%Y年%m月%d日')
    title_tr = (
        f"<tr><td class='td' style=\"mso-number-format:'\\@';\" colspan='{expected_cols}' >"
        f"<span style=\"font-size:20px;line-height:30px;\">互换局处理时限汇总</span>"
        f"</td></tr>"
    )
    date_tr = (
        f"<tr><td class='td' style=\"mso-number-format:'\\@';\" colspan='{expected_cols}' >"
        f"<span class=\"post-detail\">统计日期:</span> "
        f"<span id=\"total-quantity\">{start_str}</span> 至 <span id=\"total-quantity\">{end_str}</span>"
        f"</td></tr>"
    )

    hidde_pat = re.compile(r'<tr\b[^>]*\bid\s*=\s*["\']?hidde\b[^>]*>.*?</tr>', re.I | re.S)
    hiddde_pat = re.compile(r'<tr\b[^>]*\bid\s*=\s*["\']?hiddde\b[^>]*>.*?</tr>', re.I | re.S)

    if hidde_pat.search(table_html) and hiddde_pat.search(table_html):
        table_html = hidde_pat.sub(title_tr, table_html, count=1)
        table_html = hiddde_pat.sub(date_tr, table_html, count=1)
    elif hidde_pat.search(table_html):
        table_html = hidde_pat.sub(title_tr + date_tr, table_html, count=1)
    elif '互换局处理时限汇总' not in table_html:
        thead_match = re.search(r'(<thead\b[^>]*>)', table_html, re.I)
        if thead_match:
            pos = thead_match.end()
            table_html = table_html[:pos] + title_tr + date_tr + table_html[pos:]
        else:
            table_match = re.search(r'(<table\b[^>]*>)', table_html, re.I)
            if table_match:
                pos = table_match.end()
                table_html = table_html[:pos] + title_tr + date_tr + table_html[pos:]
    return table_html


def _download_one(path, start, end, category):
    endpoint, form = _forms(start, end, category)
    last_error = None
    for attempt in range(1, _RETRY_COUNT + 1):
        try:
            response = page_request('POST', endpoint, form=form)
            page = _decode_response(response)
            page_text = page.decode('utf-8-sig')
            if '互换局处理时限汇总' not in page_text:
                raise ValueError('125 查询响应缺少互换局处理时限汇总，可能是登录页')
            table = _extract_result_table(page_text)
            table = _inject_table_headers(table, start, end, category)
            payload = _build_html_xls(table, page_text).encode('utf-8')
            _read_source_bytes(payload, start, end, category)
            temp_path = path + '.part'
            with open(temp_path, 'wb') as stream:
                stream.write(payload)
            os.replace(temp_path, path)
            slog.info(f'125 下载成功：{path}')
            print(f'[125] 下载成功：{path}')
            return
        except Exception as exc:
            last_error = exc
            slog.warning(
                f'125 下载失败：{category}，尝试 {attempt}/{_RETRY_COUNT}：{exc}')
            print(f'[125] 下载失败：{category}，尝试 {attempt}/{_RETRY_COUNT}：{exc}')
            if attempt < _RETRY_COUNT:
                time.sleep(1)
    raise RuntimeError(f'125 {category} 下载失败，已尝试三次') from last_error


def _rate(value, label):
    """空值不参加判断；0、0%、0.00% 均为有效的零。"""
    text = str(value).strip().replace(',', '')
    if text in ('', '——', '-', 'None'):
        return None
    try:
        number = Decimal(text[:-1]) if text.endswith('%') else Decimal(text)
    except InvalidOperation as exc:
        raise ValueError('125 %s 百分比无法解析：%r' % (label, value)) from exc
    if not number.is_finite() or number < 0 or number > 100:
        raise ValueError('125 %s 百分比越界：%r' % (label, value))
    return number


def _short_name(name):
    name = str(name).strip()
    if name.endswith('国际'):
        name = name[:-2]
    return _SHORT_NAMES.get(name, name)


def _metric_name(category, index):
    if index == 3:
        return {'经济出口': '36小时处理及时率',
                '特快出口': '24小时处理及时率',
                '进口': '进口处理及时率'}[category]
    return _METRIC_NAMES[index]


def _report_section(rows, layout, category, start, end, section_no):
    period = '%s月%s日-%s日' % (start.month, start.day, end.day)
    if start.month != end.month or start.year != end.year:
        period = '%s月%s日-%s月%s日' % (
            start.month, start.day, end.month, end.day)
    lines = ['【%s、%s%s】' % (
        section_no, period, _DISPLAY_NAMES[category])]
    summary_idx = layout['summary_row']
    summary_row = rows[summary_idx]
    data_rows = rows[summary_idx + 1:]
    for index, (column, threshold) in enumerate(zip(
            layout['metric_columns'], _THRESHOLDS[category])):
        overall = _rate(summary_row[column], '汇总' + _metric_name(category, index))
        if overall is None:
            raise ValueError('125 %s 汇总指标为空：%s' % (
                category, _metric_name(category, index)))
        names = []
        org_column = layout['org_column']
        for row in data_rows:
            org_name = row[org_column]
            if org_name in ('', '——'):
                continue
            value = _rate(row[column], org_name + _metric_name(category, index))
            if value is not None and value < threshold:
                names.append(_short_name(org_name))
        delta = abs(overall - Decimal(threshold)).quantize(
            Decimal('0.01'), rounding=ROUND_HALF_UP)
        if overall >= threshold:
            comparison = '超达标值%s个百分点' % delta
        else:
            comparison = '距离达标值%s个百分点' % delta
        overall_text = str(summary_row[column]).strip()
        if not overall_text.endswith('%'):
            overall_text = '%s%%' % overall_text
        line = '%s.%s%s，%s' % (
            index + 1, _metric_name(category, index), overall_text, comparison)
        if not names:
            line += '。各机构均达标。'
        elif index == 2:
            line += '，%s，尽快完成已开拆邮件的封发处理。' % '、'.join(names)
        elif index == 3:
            line += '，%s，尽快完成邮件的封发和发运。' % '、'.join(names)
        else:
            line += '，其中%s不达标。' % '、'.join(names)
        lines.append(line)
    return '\n'.join(lines)


def _map_merge(merges, columns):
    index = {old: new for new, old in enumerate(columns)}
    result = {}
    for (row, old_start), (height, width) in merges.items():
        kept = [index[col] for col in range(old_start, old_start + width)
                if col in index]
        if kept:
            result[(row, kept[0])] = (height, len(kept))
    return result


def _style_for(row, old_col, value, category, processed, layout):
    if row == layout['title_row']:
        return 'title'
    if row == layout['date_row']:
        return 'date'
    if row < layout['summary_row']:
        return 'header'
    metric_columns = layout['metric_columns']
    if processed and old_col in metric_columns:
        threshold = _THRESHOLDS[category][metric_columns.index(old_col)]
        number = _rate(value, '结果表格')
        if number is not None:
            return _RED_STYLE if number < threshold else 'rate'
    return 'summary' if row == layout['summary_row'] else 'body'


def _sheet_xml(rows, merges, layout, category, processed, name):
    excluded = {layout['province_column'], layout['org_code_column']}
    columns = [col for col in range(len(rows[0]))
               if not processed or col not in excluded]
    mapped = _map_merge(merges, columns)
    covered = set()
    for (row, col), (height, width) in mapped.items():
        for rr in range(row, row + height):
            for cc in range(col, col + width):
                if (rr, cc) != (row, col):
                    covered.add((rr, cc))
    parts = ['<Worksheet ss:Name="%s"><Table>' % escape(name, quote=True)]
    for new_col, old_col in enumerate(columns):
        width = 115 if old_col in (layout['province_column'], layout['org_column']) else 88
        if old_col in layout['metric_columns']:
            width = 100
        parts.append('<Column ss:Index="%s" ss:Width="%s"/>' % (new_col + 1, width))
    for row_index, row in enumerate(rows):
        parts.append('<Row>')
        for new_col, old_col in enumerate(columns):
            if (row_index, new_col) in covered:
                continue
            value = row[old_col]
            if processed and row_index == 0 and old_col == 0:
                value = {
                    '经济出口': '互换局出口经济类处理时限汇总',
                    '特快出口': '互换局出口特快类处理时限汇总',
                    '进口': '互换局进口处理时限汇总',
                }[category]
            style = _style_for(row_index, old_col, value, category, processed, layout)
            attrs = ['ss:Index="%s"' % (new_col + 1), 'ss:StyleID="%s"' % style]
            height, width = mapped.get((row_index, new_col), (1, 1))
            if width > 1:
                attrs.append('ss:MergeAcross="%s"' % (width - 1))
            if height > 1:
                attrs.append('ss:MergeDown="%s"' % (height - 1))
            if processed and style in ('rate', _RED_STYLE):
                cell_type = 'Number'
                cell_value = str(_rate(value, '结果表格') / 100)
            else:
                cell_type = 'String'
                cell_value = str(value)
            parts.append('<Cell %s><Data ss:Type="%s">%s</Data></Cell>' % (
                ' '.join(attrs), cell_type, escape(cell_value)))
        parts.append('</Row>')
    parts.append('</Table></Worksheet>')
    return ''.join(parts)


def _workbook_bytes(rows, merges, layout, category):
    parts = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<?mso-application progid="Excel.Sheet"?>',
        '<Workbook xmlns="%s" xmlns:ss="%s">' % (_XML_NS, _XML_NS),
        '<Styles>',
        '<Style ss:ID="title"><Font ss:Bold="1" ss:Size="14"/>'
        '<Alignment ss:Horizontal="Center"/></Style>',
        '<Style ss:ID="date"><Alignment ss:Horizontal="Center"/></Style>',
        '<Style ss:ID="header"><Font ss:Bold="1"/>'
        '<Alignment ss:Horizontal="Center" ss:Vertical="Center" ss:WrapText="1"/>'
        '<Interior ss:Color="#DCE6F1" ss:Pattern="Solid"/></Style>',
        '<Style ss:ID="summary"><Font ss:Bold="1"/>'
        '<Interior ss:Color="#F2F2F2" ss:Pattern="Solid"/></Style>',
        '<Style ss:ID="body"/>',
        '<Style ss:ID="rate"><NumberFormat ss:Format="0.00%"/></Style>',
        '<Style ss:ID="bad"><Font ss:Color="#9C0006"/>'
        '<Interior ss:Color="#FFC7CE" ss:Pattern="Solid"/>'
        '<NumberFormat ss:Format="0.00%"/></Style>',
        '</Styles>',
        _sheet_xml(rows, merges, layout, category, False, 'Sheet0'),
        _sheet_xml(rows, merges, layout, category, True, 'Sheet1'),
        '</Workbook>',
    ]
    payload = ''.join(parts).encode('utf-8')
    ElementTree.fromstring(payload)  # 写盘前检查两个工作表的 XML 结构完整。
    return payload


def _write_atomic(path, data):
    temp_path = path + '.part'
    with open(temp_path, 'wb') as stream:
        stream.write(data)
    os.replace(temp_path, path)


def generate_report(folder, data_date):
    """从三张原始表生成同名结果表和完整通报文字。"""
    start, end = _period(data_date)
    parsed = {}
    for category in _CATEGORIES:
        path = os.path.join(folder, _filename(category, start, end))
        with open(path, 'rb') as stream:
            parsed[category] = _read_source_bytes(stream.read(), start, end, category)
    sections = [
        _report_section(parsed[category][0], parsed[category][2], category, start, end, no)
        for category, no in zip(_CATEGORIES, ('一', '二', '三'))
    ]
    report_text = '\n\n'.join(sections)
    outputs = {}
    for category in _CATEGORIES:
        rows, merges, layout = parsed[category]
        outputs[category] = _workbook_bytes(rows, merges, layout, category)
    result_dir = os.path.join(folder, '结果文件')
    os.makedirs(result_dir, exist_ok=True)
    for category, payload in outputs.items():
        _write_atomic(os.path.join(result_dir, _filename(category, start, end)), payload)
    text_path = os.path.join(result_dir, '通报文字%s.txt' % _period_label(start, end))
    _write_atomic(text_path, report_text.encode('utf-8'))
    return {'output_path': os.path.join(result_dir, _filename(_CATEGORIES[0], start, end)),
            'messages': {'report_text': report_text}}


class Gj83Handler(HandlerBase):
    default_offset_days = 0  # 取数日由 plan 给出：目标周周二（周起始）
    scene_name = '互换局处理时限每周通报'
    message_keys = ('report_text',)

    def _download_files_complete(self, data_date):
        start, end = _period(data_date)
        return all(_source_is_valid(
            os.path.join(self.scene_dir(data_date), _filename(category, start, end)),
            start, end, category) for category in _CATEGORIES)

    def is_download_complete(self, data_date):
        # downloaded.flag 不能掩盖缺失、过期或误下载成登录页的源文件。
        return self._download_files_complete(self._ensure_data_date(data_date))

    def download(self, data_date=None):
        data_date = self._ensure_data_date(data_date)
        start, end = _period(data_date)
        folder = self.scene_dir(data_date)
        if self._download_files_complete(data_date):
            return 'skipped'
        os.makedirs(folder, exist_ok=True)
        _web().open(SERVER_BASE + _ENTRY)
        downloaded = 0
        for category in _CATEGORIES:
            path = os.path.join(folder, _filename(category, start, end))
            if _source_is_valid(path, start, end, category):
                continue
            _download_one(path, start, end, category)
            downloaded += 1
        return 'success' if downloaded else 'skipped'

    def _generate_report(self, folder, data_date):
        return generate_report(folder, data_date)

    def _mail_attachments(self, folder, data_date):
        start, end = _period(data_date)
        paths = [os.path.join(folder, '结果文件', _filename(category, start, end))
                 for category in _CATEGORIES]
        missing = [path for path in paths if not os.path.isfile(path)]
        if missing:
            raise FileNotFoundError('125 通报附件不完整：%s' % missing)
        return paths

    def _mail_title(self, data_date):
        start, end = _period(data_date)
        return '互换局处理时限每周通报（%s）' % _period_label(start, end)

    def _mail_body(self, data_date):
        message = ((self.process_result or {}).get('messages') or {}).get('report_text')
        if message:
            return message
        start, end = _period(data_date)
        path = os.path.join(self.scene_dir(data_date), '结果文件',
                            '通报文字%s.txt' % _period_label(start, end))
        with open(path, 'r', encoding='utf-8') as stream:
            return stream.read()
