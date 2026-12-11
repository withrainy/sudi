# -*- coding: utf-8 -*-
"""GJ-22（原场景19+20 / task 119+120 / 登记册 22-GJ）· 国际口岸运行质量通报。

一步：下载互换局8张 + 交换站13张原始表，再套 ``template_GJ-22.xlsx`` 制表发信。
数据日期 = 报告月1号；查询窗 = 该自然月。模板随包 templates/。
"""

from __future__ import annotations

import base64
import datetime
import html
import math
import os
import re
import sys
import tempfile
import zipfile

import openpyxl
from openpyxl.cell.cell import MergedCell

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError,
    SERVER_BASE,
    page_request,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader, XlsxTemplate
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date


def _web():
    from packages.webdriver import webClient
    return webClient


_MUTUAL_ENTRY = '/report-intl-web/a/reportIntl/handlelimit/list'
_MUTUAL_EXPORT_RESULT = '/report-intl-web/a/reportIntl/handlelimit/result'
_MUTUAL_IMPORT_RESULT = '/report-intl-web/a/reportIntl/handlelimitimport/result'

_EXCHANGE_ENTRY = '/report-intl-web/a/reportIntl/swapDisposeLimit/list'
_EXCHANGE_EXPORT_RESULT = '/report-intl-web/a/reportIntl/swapDisposeLimit/exportResult'
_EXCHANGE_IMPORT_RESULT = '/report-intl-web/a/reportIntl/swapDisposeLimit/importResult'

_DOWNLOAD_RETRY = 3
_HTML_XLS_CONTENT_TYPE = 'application/vnd.ms-excel; charset=UTF-8'

TEMPLATE_NAME = 'template_GJ-22.xlsx'
OUTPUT_PREFIX = '国际口岸运行质量通报报表'
RAW_ZIP_PREFIX = '国际口岸运行质量通报原始数据'

# (序号, 稳定文件名, 进出口, workSect, transType)
TABLE_SPECS = (
    (1, '出互包裹', 'E', 'PCL', None),
    (2, '出互EMS', 'E', 'EMS', None),
    (3, '出互e邮宝', 'E', 'EYB', None),
    (4, '出互信刷', 'E', 'LET', None),
    (5, '出互小包', 'E', ['UR', 'UX', 'UN'], None),
    (6, '进互包裹', 'I', 'PCL', None),
    (7, '进互EMS', 'I', 'EMS', None),
    (8, '进互函件', 'I', 'LET', None),
    (9, '出交包裹-信息', 'E', 'PCL', None),
    (10, '出交包裹-时限', 'E', 'PCL', 'A'),
    (11, '出交EMS-信息', 'E', 'EMS', None),
    (12, '出交EMS-时限', 'E', 'EMS', 'A'),
    (13, '出交e邮宝-信息', 'E', 'EYB', None),
    (14, '出交e邮宝-时限', 'E', 'EYB', 'A'),
    (15, '出交信刷-信息', 'E', 'LET', None),
    (16, '出交信刷-时限', 'E', 'LET', 'A'),
    (17, '出交小包-信息', 'E', ['UX', 'UR'], None),
    (18, '出交小包-时限', 'E', ['UX', 'UR'], 'A'),
    (19, '进交包裹', 'I', 'PCL', None),
    (20, '进交EMS', 'I', 'EMS', None),
    (21, '进交函件', 'I', ['PC', 'GH'], None),
)

RAW_SHEETS = tuple((number, name) for number, name, *_ in TABLE_SPECS)
_FILE_EXTENSIONS = ('.xls', '.xlsx')
_TOTAL_ROWS = ('合计', '总计', '全国')


def resolve_report_month(data_date):
    """``data_date`` = 报告月1号 → (year, month)。"""
    date_value = _to_date(data_date)
    if date_value.day != 1:
        raise ValueError(
            'GJ-22 月报数据日必须是报告月1号，收到 %s' % date_value.isoformat())
    return date_value.year, date_value.month


def _report_month_dates(data_date):
    """报告月起止，以及页面后端校验用的报告月最后完整周。"""
    month_start = _to_date(data_date)
    if month_start.day != 1:
        raise ValueError(
            'GJ-22 月报数据日必须是报告月1号，收到 %s' % month_start.isoformat())
    if month_start.month == 12:
        month_end = datetime.date(month_start.year, 12, 31)
    else:
        month_end = (
            datetime.date(month_start.year, month_start.month + 1, 1)
            - datetime.timedelta(days=1)
        )
    week_end = month_end - datetime.timedelta(days=month_end.weekday() + 1)
    week_start = week_end - datetime.timedelta(days=6)
    return month_start, month_end, week_start, week_end


def _date_forms(data_date):
    month_start, month_end, week_start, week_end = _report_month_dates(data_date)
    year_month = month_start.strftime('%Y%m')
    return {
        'beginDate': month_start.strftime('%Y%m%d'),
        'endDate': month_end.strftime('%Y%m%d'),
        'weekbeginDate': week_start.strftime('%Y%m%d'),
        'weekendDate': week_end.strftime('%Y%m%d'),
        'monthbeginDate': year_month,
        'monthendDate': year_month,
    }


def _as_form_value(value):
    if isinstance(value, (list, tuple)):
        return ','.join(str(item) for item in value)
    return value


def _mutual_form(data_date, direction, work_sect):
    form = {
        'provinceCode': '',
        'orgCode': '',
        'workSect': _as_form_value(work_sect),
        'destCountryCode': '',
        'transType': '',
        'workType': '',
        'impExp': direction,
        'workSectCode': work_sect,
        'isHaiguan': '1',
        'cysleState': 'month',
    }
    form.update(_date_forms(data_date))
    return form


def _exchange_form(data_date, direction, work_sect, trans_type=None):
    form = {
        'provinceNo': '',
        'orgCodeNo': '',
        'ieType': direction,
        'workSect': work_sect,
        'cysleState': 'day',
    }
    if trans_type:
        form['transType'] = trans_type
    form.update(_date_forms(data_date))
    return form


def _source_paths(folder):
    return {
        number: os.path.join(folder, '%02d_%s.xls' % (number, name))
        for number, name, _, _, _ in TABLE_SPECS
    }


def _is_html_xls(data):
    if not data:
        return False
    text = data.decode('utf-8', errors='ignore')
    probe = text.lstrip('\ufeff \t\r\n').lower()
    return probe.startswith(('<html', '<!doctype html')) and '<table' in probe


def _is_source_file_valid(path):
    if not os.path.isfile(path):
        return False
    try:
        with open(path, 'rb') as stream:
            data = stream.read()
        if data.startswith(b'\xd0\xcf\x11\xe0'):
            return True
        return _is_html_xls(data)
    except OSError:
        return False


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


def _save_result_xls(target, content, title_marker):
    data = _decode_response(content)
    if data.startswith(b'\xd0\xcf\x11\xe0'):
        payload = data
    else:
        text = data.decode('utf-8-sig', errors='ignore')
        if title_marker and title_marker not in html.unescape(text):
            raise DownloadResponseError(
                '查询结果 HTML 不包含预期标题“%s”，疑似登录页或错误页' % title_marker)
        table_html = _extract_result_table(text)
        payload = _build_html_xls(table_html, text).encode('utf-8')

    if not (payload.startswith(b'\xd0\xcf\x11\xe0') or _is_html_xls(payload)):
        raise DownloadResponseError('查询结果不是可识别的 Excel/HTML 表格')
    os.makedirs(os.path.dirname(target), exist_ok=True)
    temp_path = target + '.part'
    with open(temp_path, 'wb') as stream:
        stream.write(payload)
    os.replace(temp_path, target)


def _is_mutual_spec(spec):
    return spec[0] <= 8


def default_template_dir(task_id=None):
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates')


def _download_result_with_retry(label, endpoint, form, target, title_marker):
    last_error = None
    for attempt in range(1, _DOWNLOAD_RETRY + 1):
        try:
            slog.info('%s 下载尝试 %d/%d：POST %s form=%s',
                      label, attempt, _DOWNLOAD_RETRY, endpoint, form)
            content = page_request('POST', endpoint, form=form)
            _save_result_xls(target, content, title_marker)
            slog.info('%s 下载成功：%s', label, target)
            return
        except Exception as exc:
            last_error = exc
            slog.warning('%s 下载失败：attempt=%d/%d error=%s',
                         label, attempt, _DOWNLOAD_RETRY, exc)
            if attempt >= _DOWNLOAD_RETRY:
                raise RuntimeError(
                    '%s 下载失败（已重试%d次）：%s' %
                    (label, _DOWNLOAD_RETRY, last_error)
                ) from last_error


class Gj22Handler(HandlerBase):
    """合并原119下载 + 120制表发信。"""

    default_offset_days = 0
    scene_name = '国际口岸运行质量通报'
    message_keys = ('summary_message',)
    download_required = True

    def _download_files_complete(self, data_date):
        folder = self.scene_dir(data_date)
        paths = _source_paths(folder)
        return all(_is_source_file_valid(paths[number]) for number, *_ in TABLE_SPECS)

    def is_download_complete(self, data_date):
        data_date = self._ensure_data_date(data_date)
        return self._download_files_complete(data_date)

    def download(self, data_date=None):
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('GJ-22 下载跳过：21张原始表均已存在且有效，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        paths = _source_paths(folder)
        downloaded = 0
        skipped = 0
        missing_mutual = [
            spec for spec in TABLE_SPECS
            if _is_mutual_spec(spec) and not _is_source_file_valid(paths[spec[0]])
        ]
        missing_exchange = [
            spec for spec in TABLE_SPECS
            if not _is_mutual_spec(spec) and not _is_source_file_valid(paths[spec[0]])
        ]

        if missing_mutual:
            _web().open(SERVER_BASE + _MUTUAL_ENTRY)
            for spec in missing_mutual:
                self._download_one_mutual(spec, data_date, paths[spec[0]])
                downloaded += 1
        skipped += 8 - len(missing_mutual)

        if missing_exchange:
            _web().open(SERVER_BASE + _EXCHANGE_ENTRY)
            for spec in missing_exchange:
                self._download_one_exchange(spec, data_date, paths[spec[0]])
                downloaded += 1
        skipped += 13 - len(missing_exchange)

        status = 'skipped' if downloaded == 0 and skipped else 'success'
        slog.info('GJ-22 下载完成：status=%s downloaded=%d skipped=%d folder=%s',
                  status, downloaded, skipped, folder)
        return status

    @staticmethod
    def _download_one_mutual(spec, data_date, target):
        number, name, direction, work_sect, _ = spec
        endpoint = (_MUTUAL_EXPORT_RESULT if direction == 'E'
                    else _MUTUAL_IMPORT_RESULT)
        form = _mutual_form(data_date, direction, work_sect)
        title = '互换局处理时限汇总'
        _download_result_with_retry(
            'GJ-22-%02d %s' % (number, name), endpoint, form, target, title)

    @staticmethod
    def _download_one_exchange(spec, data_date, target):
        number, name, direction, work_sect, trans_type = spec
        endpoint = (_EXCHANGE_EXPORT_RESULT if direction == 'E'
                    else _EXCHANGE_IMPORT_RESULT)
        form = _exchange_form(data_date, direction, work_sect, trans_type)
        title = '交换站处理时限-%s汇总' % ('出口' if direction == 'E' else '进口')
        _download_result_with_retry(
            'GJ-22-%02d %s' % (number, name), endpoint, form, target, title)

    def _generate_report(self, folder, data_date):
        year, month = resolve_report_month(data_date)
        return generate_report(
            data_folder=folder,
            source_folder=folder,
            template_dir=default_template_dir(self.task_id),
            data_year=year,
            data_month=month,
        )

    def _mail_title(self, data_date):
        year, month = resolve_report_month(data_date)
        return '%d年%d月份%s' % (year, month, self.scene_name)

    def _mail_attachments(self, folder, data_date):
        """同一封邮件：21张原表ZIP + 通报成表。"""
        year, month = resolve_report_month(data_date)
        output = (self.process_result or {}).get('output_path')
        if not output:
            output = os.path.join(
                folder, '%s%d%02d.xlsx' % (OUTPUT_PREFIX, year, month))
        if not os.path.isfile(output):
            raise FileNotFoundError('GJ-22 邮件附件缺少结果报表：%s' % output)

        zip_path = (self.process_result or {}).get('zip_path') or _raw_zip_path(
            folder, year, month)
        source_paths = _resolve_raw_source_paths(folder)
        expected_names = [
            os.path.basename(source_paths[name]) for _, name in RAW_SHEETS
        ]
        if not _raw_zip_is_valid(zip_path, expected_names):
            zip_path = _create_raw_zip(source_paths, folder, year, month)
        return [zip_path, output]


class Scenario120Report:
    """将21张原始表写入 GJ-22 公式模板。"""

    def __init__(self, template_dir, output_dir=None):
        self.template_dir = template_dir
        self.output_dir = output_dir

    def build(self, data_folder, source_folder, data_year, data_month,
              previous_benchmark_path=None):
        source_paths = {}
        missing = []
        for table_no, sheet_name in RAW_SHEETS:
            path = _find_source_file(source_folder, table_no, sheet_name)
            if path is None and source_folder != data_folder:
                path = _find_source_file(data_folder, table_no, sheet_name)
            if path is None:
                missing.append('%d:%s' % (table_no, sheet_name))
            else:
                source_paths[sheet_name] = path
        if missing:
            raise FileNotFoundError(
                'GJ-22 报表生成中止：21张原始表不完整，缺少 %s。' % '、'.join(missing))

        template_path = _resolve_template_path(self.template_dir)
        template = XlsxTemplate(template_path).load()
        for _, sheet_name in RAW_SHEETS:
            if sheet_name not in template.wb.sheetnames:
                raise ValueError('GJ-22 模板缺少原始数据sheet：%s' % sheet_name)
            _copy_source_sheet(template.sheet(sheet_name), source_paths[sheet_name])

        previous_path = previous_benchmark_path or _find_previous_report(
            data_folder, data_year, data_month)
        previous_values = _read_previous_benchmarks(
            previous_path, template.wb['通报用数据'], data_year, data_month)
        _update_notice_data(template.wb, data_year, data_month, previous_values)
        _enable_formula_recalculation(template.wb)

        output_dir = self.output_dir or data_folder
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(
            output_dir, '%s%d%02d.xlsx' % (OUTPUT_PREFIX, data_year, data_month))
        template.save(output_path)

        # Windows + WPS：生成后后台打开重算并保存；下月读取上月前也会再重算一次。
        # 成败细节只写 slog，不进邮件正文（summary_message）。
        try:
            _recalc_workbook_with_wps(output_path)
            slog.info('GJ-22 生成后 WPS 后台重算成功：%s', output_path)
        except Exception as exc:
            slog.warning('GJ-22 生成后 WPS 重算失败（读取上月前会再试）: %s', exc)

        zip_path = _create_raw_zip(source_paths, output_dir, data_year, data_month)

        if previous_values is None:
            slog.info(
                'GJ-22 邮件摘要：上月环比未写入（E列留空）；详见上方上月报表诊断日志')
        else:
            slog.info('GJ-22 邮件摘要：已写入上月环比基准，指标数=%d', len(previous_values))

        note = '已填充21张原始表；原表已压缩为%s，与成表一并发送' % (
            os.path.basename(zip_path),)
        return output_path, zip_path, note

def generate_report(data_folder, source_folder=None, template_dir=None,
                    data_year=None, data_month=None, previous_benchmark_path=None):
    if source_folder is None:
        source_folder = data_folder
    if template_dir is None:
        template_dir = default_template_dir()
    if data_year is None or data_month is None:
        raise ValueError('GJ-22 报表生成需要明确的报告年、报告月')
    scene = Scenario120Report(template_dir=template_dir, output_dir=data_folder)
    output_path, zip_path, message = scene.build(
        data_folder=data_folder,
        source_folder=source_folder,
        data_year=data_year,
        data_month=data_month,
        previous_benchmark_path=previous_benchmark_path,
    )
    return {
        'output_path': output_path,
        'zip_path': zip_path,
        'messages': {'summary_message': message},
    }


# 表格 COM：本机实测 KET 常因 CLSID 只挂在 Wow6432Node 而 CoCreate 失败；
# Excel.Application（即使未激活）可完成 CalculateFullRebuild + Save 写公式缓存。
_SHEET_PROGIDS = (
    'Excel.Application',  # 优先：前置机已验证可重算写缓存
    'KET.Application',
    'KET.Application.9',
    'ET.Application',
    'ET.Application.9',
)
_WPS_SHEET_CLSID = (
    '{45540001-5750-5300-4B49-4E47534F4655}',  # KET
    '{45540001-5750-5300-4B49-4E47534F4654}',  # ET
)


def _registry_wps_sheet_progids():
    """从 HKCU/HKCR 扫 WPS 表格相关 ProgID（含仅当前用户注册的情况）。"""
    try:
        import winreg  # type: ignore
    except ImportError:
        return []
    found = []
    roots = []
    for name in ('HKEY_CURRENT_USER', 'HKEY_CLASSES_ROOT', 'HKEY_LOCAL_MACHINE'):
        hive = getattr(winreg, name, None)
        if hive is None:
            continue
        if name == 'HKEY_CURRENT_USER':
            roots.append((hive, r'SOFTWARE\Classes'))
        elif name == 'HKEY_LOCAL_MACHINE':
            roots.append((hive, r'SOFTWARE\Classes'))
        else:
            roots.append((hive, ''))
    markers = ('ket.application', 'et.application')
    for hive, sub in roots:
        try:
            key = winreg.OpenKey(hive, sub) if sub else winreg.OpenKey(hive, '')
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    name = winreg.EnumKey(key, i)
                except OSError:
                    break
                i += 1
                lower = name.lower()
                if not any(lower == m or lower.startswith(m + '.') for m in markers):
                    continue
                if name not in found:
                    found.append(name)
        finally:
            winreg.CloseKey(key)
    return found


def _registry_local_server_commands(clsid):
    """读取 CLSID 的 LocalServer32（含 Wow6432Node / HKCU）。"""
    try:
        import winreg  # type: ignore
    except ImportError:
        return []
    clsid = clsid.strip()
    if not clsid.startswith('{'):
        clsid = '{%s}' % clsid
    access_flags = [getattr(winreg, 'KEY_READ', 0)]
    for flag_name in ('KEY_WOW64_64KEY', 'KEY_WOW64_32KEY'):
        flag = getattr(winreg, flag_name, 0)
        if flag:
            access_flags.append(getattr(winreg, 'KEY_READ', 0) | flag)
    commands = []
    for hive_name in ('HKEY_CURRENT_USER', 'HKEY_LOCAL_MACHINE', 'HKEY_CLASSES_ROOT'):
        hive = getattr(winreg, hive_name, None)
        if hive is None:
            continue
        paths = (
            r'SOFTWARE\Classes\CLSID\%s\LocalServer32' % clsid,
            r'SOFTWARE\Classes\CLSID\%s\LocalServer' % clsid,
            r'CLSID\%s\LocalServer32' % clsid,
        )
        for access in access_flags:
            for path in paths:
                try:
                    key = winreg.OpenKey(hive, path, 0, access)
                except OSError:
                    continue
                try:
                    value, _ = winreg.QueryValueEx(key, '')
                except OSError:
                    value = None
                finally:
                    winreg.CloseKey(key)
                text = (value or '').strip()
                if text and text not in commands:
                    commands.append(text)
    return commands


def _try_launch_from_local_server(win32com_client, errors):
    """用注册表 LocalServer32 拉起 wps/et，再 GetActiveObject。"""
    import subprocess
    import time

    get_active = getattr(win32com_client, 'GetActiveObject', None)
    if get_active is None:
        return None, None

    commands = []
    for clsid in _WPS_SHEET_CLSID:
        for cmd in _registry_local_server_commands(clsid):
            if cmd not in commands:
                commands.append(cmd)
    for cmd in commands:
        try:
            subprocess.Popen(cmd, shell=False)
        except Exception:
            try:
                subprocess.Popen(cmd, shell=True)
            except Exception as exc:
                errors.append('LocalServer Popen -> %s (%s)' % (exc, cmd))
                continue
        time.sleep(2.5)
        for prog_id in ('KET.Application', 'ET.Application', 'Excel.Application'):
            try:
                app = get_active(prog_id)
                identity = _com_app_identity(app)
                slog.info(
                    'GJ-22 已启动表格 COM：LocalServer + GetActiveObject(%s) '
                    'cmd=%s identity=%s',
                    prog_id, cmd, identity)
                return app, 'LocalServer/%s' % prog_id
            except Exception as exc:
                errors.append('GetActiveObject(%s) after %s -> %s' % (
                    prog_id, cmd, exc))
    return None, None


def _launch_wps_sheet_app():
    """启动表格 COM（Excel 优先，其次 KET/ET，再 LocalServer 拉起）。"""
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError('缺少 win32com/pythoncom，无法调用表格 COM：%s' % exc) from exc

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass

    candidates = []
    for item in list(_SHEET_PROGIDS) + _registry_wps_sheet_progids():
        if item not in candidates:
            candidates.append(item)

    errors = []
    for prog_id in candidates:
        for factory_name, factory in (
            ('DispatchEx', getattr(win32com.client, 'DispatchEx', None)),
            ('Dispatch', win32com.client.Dispatch),
            ('GetActiveObject', getattr(win32com.client, 'GetActiveObject', None)),
        ):
            if factory is None:
                continue
            try:
                app = factory(prog_id)
                identity = _com_app_identity(app)
                slog.info(
                    'GJ-22 已启动表格 COM：%s via %s identity=%s',
                    prog_id, factory_name, identity)
                return app, prog_id
            except Exception as exc:
                errors.append('%s/%s -> %s' % (prog_id, factory_name, exc))

    for clsid in _WPS_SHEET_CLSID:
        try:
            app = win32com.client.Dispatch(clsid)
            identity = _com_app_identity(app)
            slog.info(
                'GJ-22 已启动表格 COM：CLSID %s identity=%s', clsid, identity)
            return app, clsid
        except Exception as exc:
            errors.append('CLSID %s -> %s' % (clsid, exc))

    app, label = _try_launch_from_local_server(win32com.client, errors)
    if app is not None:
        return app, label

    scanned = _registry_wps_sheet_progids()
    hint = (
        '无法创建表格 COM。本机常见情况：KET CLSID 只在 Wow6432Node，'
        '64 位进程 CoCreate 失败；可用 Excel.Application（未激活也可重算写缓存）。'
        '注册表扫到=%s；尝试记录=%s'
        % (scanned or '无', ' | '.join(errors[:12]))
    )
    raise RuntimeError('无法启动 WPS/Excel 表格：%s' % hint)


def _com_app_identity(app):
    parts = []
    for attr in ('Name', 'Version', 'Path'):
        try:
            parts.append('%s=%r' % (attr, getattr(app, attr)))
        except Exception:
            continue
    return ', '.join(parts) or '(unknown)'


def _recalc_workbook_with_wps(path):
    """Windows：后台用 Excel/WPS COM 打开工作簿全量重算并保存，写入公式缓存。

    生成成表后、以及读取上月环比前各调用一次。
    前置机实测：KET 常注册残缺；未激活的 Microsoft Excel 仍可 Calculate+Save。
    """
    if sys.platform != 'win32':
        raise RuntimeError('表格 COM 重算仅支持 Windows，当前 platform=%s' % sys.platform)

    abs_path = os.path.abspath(path)
    if not os.path.isfile(abs_path):
        raise FileNotFoundError('表格重算文件不存在：%s' % abs_path)

    app, launched_as = _launch_wps_sheet_app()
    wb = None
    try:
        try:
            app.Visible = False
        except Exception:
            pass
        try:
            app.DisplayAlerts = False
        except Exception:
            pass
        wb = app.Workbooks.Open(abs_path, UpdateLinks=False, ReadOnly=False)
        calculated = False
        for method_name in ('CalculateFullRebuild', 'CalculateFull', 'Calculate'):
            method = getattr(app, method_name, None)
            if callable(method):
                try:
                    method()
                    calculated = True
                    break
                except Exception:
                    continue
        if not calculated:
            try:
                wb.Application.Calculate()
                calculated = True
            except Exception as exc:
                raise RuntimeError('表格 COM 无可用重算接口：%s' % exc) from exc
        wb.Save()
        slog.info(
            'GJ-22 表格重算完成：launcher=%s identity=%s path=%s',
            launched_as, _com_app_identity(app), abs_path)
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=True)
            except Exception:
                try:
                    wb.Close(SaveChanges=0)
                except Exception:
                    pass
        try:
            app.Quit()
        except Exception:
            pass


def _raw_zip_path(folder, year, month):
    return os.path.join(
        folder, '%s%d%02d.zip' % (RAW_ZIP_PREFIX, year, month))


def _resolve_raw_source_paths(folder):
    """按 RAW_SHEETS 查齐 21 张原表。"""
    source_paths = {}
    missing = []
    for table_no, sheet_name in RAW_SHEETS:
        path = _find_source_file(folder, table_no, sheet_name)
        if path is None:
            missing.append('%d:%s' % (table_no, sheet_name))
        else:
            source_paths[sheet_name] = path
    if missing:
        raise FileNotFoundError(
            'GJ-22 原始表不完整，缺少 %s。' % '、'.join(missing))
    return source_paths


def _raw_zip_is_valid(path, expected_names):
    if not os.path.isfile(path):
        return False
    try:
        with zipfile.ZipFile(path, 'r') as archive:
            return (archive.namelist() == expected_names and
                    archive.testzip() is None)
    except (OSError, zipfile.BadZipFile):
        return False


def _create_raw_zip(source_paths, folder, year, month):
    """将 21 张原表打成 ZIP，校验后原子落盘。"""
    ordered_paths = [source_paths[name] for _, name in RAW_SHEETS]
    names = [os.path.basename(path) for path in ordered_paths]
    if len(set(names)) != len(RAW_SHEETS):
        raise ValueError('GJ-22 原始ZIP文件名重复，无法安全打包')
    for path in ordered_paths:
        if not os.path.isfile(path) or os.path.getsize(path) == 0:
            raise FileNotFoundError('GJ-22 原始ZIP缺少有效源表：%s' % path)
    os.makedirs(folder, exist_ok=True)
    target = _raw_zip_path(folder, year, month)
    fd, staged = tempfile.mkstemp(
        prefix='.gj22_raw_', suffix='.zip', dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(
                staged, 'w', compression=zipfile.ZIP_DEFLATED,
                compresslevel=6, allowZip64=True) as archive:
            for path, name in zip(ordered_paths, names):
                archive.write(path, arcname=name)
        with zipfile.ZipFile(staged, 'r') as archive:
            if archive.namelist() != names or archive.testzip() is not None:
                raise ValueError('GJ-22 原始ZIP校验失败，不落盘')
        os.replace(staged, target)
    finally:
        if os.path.exists(staged):
            try:
                os.unlink(staged)
            except OSError:
                pass
    slog.info('GJ-22 原始数据ZIP完成：21张源表 path=%s', target)
    return target


def _resolve_template_path(template_dir):
    path = os.path.join(template_dir, TEMPLATE_NAME)
    if not os.path.isfile(path):
        raise FileNotFoundError(
            'GJ-22 模板文件缺失：请将 %s 放入 %s。' % (TEMPLATE_NAME, template_dir))
    return path


def _normalise_file_text(value):
    return re.sub(r'\s+', '', str(value or '')).replace('（', '(').replace('）', ')')


def _find_source_file(folder, table_no, sheet_name):
    if not os.path.isdir(folder):
        return None
    target = _normalise_file_text(sheet_name)
    number_forms = ('%d' % table_no, '%02d' % table_no)
    candidates = []
    for filename in sorted(os.listdir(folder)):
        if not filename.lower().endswith(_FILE_EXTENSIONS):
            continue
        stem = _normalise_file_text(os.path.splitext(filename)[0])
        exact = stem == target
        has_name = target and target in stem
        prefixes = []
        for number in number_forms:
            prefixes.extend((
                number + '_', number + '-', '表' + number + '_', '表' + number + '-',
            ))
        has_number = any(stem.startswith(prefix) for prefix in prefixes)
        if exact or (has_name and (has_number or stem.startswith(target))):
            candidates.append(os.path.join(folder, filename))
    return candidates[0] if candidates else None


def _copy_source_sheet(ws, source_path):
    source = XlsReader.open_sheet(source_path, 0)
    source_merges = _source_merge_ranges(source)
    existing_merges = {
        (item.min_row, item.max_row, item.min_col, item.max_col): str(item)
        for item in ws.merged_cells.ranges
    }
    desired_merges = set(source_merges)

    for bounds, reference in existing_merges.items():
        if bounds not in desired_merges:
            ws.unmerge_cells(reference)
    for min_row, max_row, min_col, max_col in source_merges:
        bounds = (min_row, max_row, min_col, max_col)
        if bounds not in existing_merges:
            ws.merge_cells(
                start_row=min_row, end_row=max_row,
                start_column=min_col, end_column=max_col,
            )

    max_row = max(ws.max_row, source.nrows)
    max_col = max(ws.max_column, source.ncols)
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            target = ws.cell(row=row, column=col)
            if not isinstance(target, MergedCell):
                target.value = None
    for row in range(source.nrows):
        for col in range(source.ncols):
            value = source.cell_value(row, col)
            target = ws.cell(row=row + 1, column=col + 1)
            if isinstance(target, MergedCell):
                if value not in (None, ''):
                    raise ValueError(
                        '原始表合并子格包含数据，与合并结构不一致：%s!R%dC%d' %
                        (ws.title, row + 1, col + 1))
                continue
            target.value = value


def _source_merge_ranges(source):
    ranges = getattr(source, 'merged_cells', ()) or ()
    if callable(ranges):
        ranges = ranges()

    result = []
    for item in ranges:
        if len(item) != 4:
            raise ValueError('无法识别原始表合并范围：%r' % (item,))
        row_lo, row_hi, col_lo, col_hi = (int(value) for value in item)
        if (row_lo < 0 or col_lo < 0 or row_hi <= row_lo
                or col_hi <= col_lo or row_hi > source.nrows
                or col_hi > source.ncols):
            raise ValueError('原始表合并范围越界：%r' % (item,))
        result.append((row_lo + 1, row_hi, col_lo + 1, col_hi))
    return sorted(set(result))


def _update_notice_data(wb, year, month, previous_values=None):
    if '通报用数据' not in wb.sheetnames:
        raise ValueError('GJ-22 模板缺少“通报用数据”sheet')
    ws = wb['通报用数据']
    ws['A1'] = year * 100 + month
    ws['B1'] = month
    ws['D1'] = (month - 2) % 12 + 1
    for row in range(3, ws.max_row + 1):
        ws.cell(row=row, column=5).value = (
            previous_values.get(row) if previous_values is not None else None)
        comparison = ws.cell(row=row, column=6)
        if comparison.value == '=B%d-E%d' % (row, row):
            comparison.value = '=IF(E%d="","",B%d-E%d)' % (row, row, row)


def _find_previous_report(data_folder, year, month):
    """上一报告月成表：``{GJ-22}/{上月1号}/国际口岸运行质量通报报表YYYYMM.xlsx``。"""
    previous = datetime.date(year, month, 1) - datetime.timedelta(days=1)
    filename = '%s%d%02d.xlsx' % (OUTPUT_PREFIX, previous.year, previous.month)
    prev_key = previous.replace(day=1).strftime('%Y-%m-%d')
    parent = os.path.dirname(data_folder.rstrip(os.sep))
    if not parent:
        return None
    path = os.path.join(parent, prev_key, filename)
    return path if os.path.isfile(path) else None


def _describe_previous_raw(raw):
    if raw is None:
        return 'None'
    return '%s(%r)' % (type(raw).__name__, raw)


def _diagnose_previous_rate(raw):
    """返回 (parsed_or_None, reason)。reason 仅在解析失败时有值。"""
    if raw is None:
        return None, 'B列为空(无公式缓存)'
    if isinstance(raw, bool):
        return None, 'B列类型为bool，忽略'
    if isinstance(raw, (int, float)):
        number = float(raw)
        if not math.isfinite(number):
            return None, 'B列数值非有限数'
        if number < 0 or number > 1:
            return None, 'B列数值不在[0,1]（当前=%s，若为百分数需/100）' % number
        return number, None
    if isinstance(raw, str):
        text = raw.strip()
        if text.endswith(('%', '％')):
            try:
                number = float(text[:-1].replace(',', '').replace('，', '')) / 100
            except ValueError:
                return None, 'B列百分数字符串无法解析：%r' % raw
            if not math.isfinite(number) or number < 0 or number > 1:
                return None, 'B列百分数换算后不在[0,1]：%r -> %s' % (raw, number)
            return number, None
        return None, 'B列是字符串但非百分数：%r' % raw
    return None, 'B列类型不支持：%s' % _describe_previous_raw(raw)


def _read_previous_benchmarks(path, target_ws, year, month):
    if not path or not os.path.isfile(path):
        return None
    previous = datetime.date(year, month, 1) - datetime.timedelta(days=1)
    token = '%d%02d' % (previous.year, previous.month)
    # 读取前先用 WPS 后台打开重算，确保 B 列有公式缓存（生成时也会重算一次）
    wps_recalc_ok = False
    wps_recalc_err = None
    try:
        _recalc_workbook_with_wps(path)
        wps_recalc_ok = True
    except Exception as exc:
        wps_recalc_err = exc
        slog.warning(
            'GJ-22 读取上月前 WPS 重算失败，将尝试直接读缓存：path=%s error=%s',
            path, exc)
    wb = None
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        if '通报用数据' not in wb.sheetnames:
            raise ValueError('缺少“通报用数据”sheet')
        ws = wb['通报用数据']
        a1 = ws['A1'].value
        if str(a1).strip() != token:
            raise ValueError('报告月份不匹配：期望A1=%s，实际A1=%r' % (token, a1))

        source_raw = {}
        source_parsed = {}
        source_diag = {}
        for row in range(3, ws.max_row + 1):
            key = _normalise_file_text(ws.cell(row=row, column=1).value)
            if not key:
                continue
            if key in source_raw:
                raise ValueError('上月指标名称重复：row=%d key=%s' % (row, key))
            raw = ws.cell(row=row, column=2).value
            parsed, reason = _diagnose_previous_rate(raw)
            source_raw[key] = raw
            source_parsed[key] = parsed
            source_diag[key] = reason

        source_n = len(source_raw)
        ok_n = sum(1 for v in source_parsed.values() if v is not None)
        empty_n = sum(1 for raw in source_raw.values() if raw is None)
        bad_n = source_n - ok_n
        if source_n == 0:
            raise ValueError('上月“通报用数据”未读到任何指标名（A列从第3行起为空）')
        if ok_n == 0:
            sample = []
            for key, raw in list(source_raw.items())[:8]:
                sample.append('%s -> %s (%s)' % (
                    key, _describe_previous_raw(raw), source_diag.get(key) or 'ok'))
            raise ValueError(
                '上月成表 B 列全部不可用：指标数=%d 空缓存=%d；样例：%s'
                % (source_n, empty_n, ' | '.join(sample)))

        result = {}
        missing = []
        unusable = []
        for row in range(3, target_ws.max_row + 1):
            key = _normalise_file_text(target_ws.cell(row=row, column=1).value)
            if not key:
                continue
            if key not in source_raw:
                missing.append('模板row=%d 指标=%s（上月A列无同名）' % (row, key))
                continue
            value = source_parsed.get(key)
            if value is None:
                unusable.append(
                    '模板row=%d 指标=%s raw=%s reason=%s' % (
                        row, key, _describe_previous_raw(source_raw.get(key)),
                        source_diag.get(key) or '未知'))
                continue
            result[row] = value

        if missing or unusable:
            source_keys_preview = list(source_raw.keys())[:12]
            raise ValueError(
                '上月环比对齐失败：模板待对齐=%d 成功=%d 缺名=%d 有名但B不可用=%d；'
                '上月侧指标=%d 可解析B=%d 空B=%d 其它B异常=%d；WPS重算=%s%s；'
                '缺名=%s；B不可用=%s；上月A列样例=%s'
                % (
                    len(missing) + len(unusable) + len(result),
                    len(result),
                    len(missing),
                    len(unusable),
                    source_n,
                    ok_n,
                    empty_n,
                    bad_n - empty_n,
                    '成功' if wps_recalc_ok else '失败',
                    ('' if wps_recalc_ok else '(%s)' % wps_recalc_err),
                    missing or '无',
                    unusable or '无',
                    source_keys_preview,
                ))
        if not result:
            raise ValueError('上月报表没有可用指标数据（模板侧也无指标名）')
        slog.info(
            'GJ-22 上月环比已对齐：path=%s month=%s matched=%d source=%d wps_recalc=%s',
            path, token, len(result), source_n, wps_recalc_ok)
        return result
    except Exception as exc:
        slog.warning(
            'GJ-22 上月报表不可用，环比基准留空：path=%s month=%s wps_recalc=%s detail=%s',
            path, token, wps_recalc_ok, exc)
        return None
    finally:
        if wb is not None:
            wb.close()


def _enable_formula_recalculation(wb):
    calculation = getattr(wb, 'calculation', None)
    if calculation is not None:
        calculation.calcMode = 'auto'
        calculation.fullCalcOnLoad = True
        calculation.forceFullCalc = True
