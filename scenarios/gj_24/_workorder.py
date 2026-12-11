# -*- coding: utf-8 -*-
"""GJ-24（原 task 121 / 登记册 24-GJ）· 国际口岸关键生产指标情况通报。

模板：``scenarios/gj_24/templates/template_GJ-24.xlsx``。
由旧 scenario121.py 迁入；业务口径保持不变。
"""

import base64
from copy import copy
import datetime
import os
import re
import tempfile
import zipfile

import openpyxl

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError,
    SERVER_BASE,
    is_valid_download_file,
    page_request,
    save_file,
)
def _web():
    from packages.webdriver import webClient
    return webClient

from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.handler_base import _to_date
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader


TEMPLATE_NAME = 'template_GJ-24.xlsx'
OUTPUT_PREFIX = '附件2'
RAW_ZIP_PREFIX = '附件1'
CORE_SHEETS = (
    '1.出口验单处理情况统计表',
    '2.互换局退回邮袋扫描率统计表',
    '3.交换站退回邮袋扫描率统计表',
    '4.收寄局国际出口邮件差异重量汇总表',
    '5.国际互封转关单核销情况表',
)
NOTICE_SHEET = '通报文字'

# 3.3（场景21）5个查询页面及导出接口。每个页面均在同一登录会话内
# 先 POST 查询，再 POST 导出；否则部分模块会导出空表或沿用上一次查询条件。
_VERIFICATION_ENTRY = '/intIvcWeb/a/intverify/ivcexportmonitor/find'
_VERIFICATION_RESULT = _VERIFICATION_ENTRY
_VERIFICATION_EXPORT = '/intIvcWeb/a/intverify/ivcexportmonitor/exportExcel'

_CUSTOMS_ENTRY = '/report-intl-web/a/reportIntl/exchangebagcheck/list'
_CUSTOMS_RESULT = '/report-intl-web/a/reportIntl/exchangebagcheck/result'
_CUSTOMS_EXPORT = '/report-intl-web/a/reportIntl/exchangebagcheck/export'

_MUTUAL_ENTRY = '/report-web/a/report/jhzajthzbclqk/list'
_MUTUAL_RESULT = '/report-web/a/report/jhzajthzbclqk/result'
_MUTUAL_EXPORT = '/report-web/a/report/jhzajthzbclqk/export'

_EXCHANGE_ENTRY = '/report-web/a/report/exchangecheckreturn/list'
_EXCHANGE_RESULT = '/report-web/a/report/exchangecheckreturn/tobag'
_EXCHANGE_EXPORT = '/report-web/a/report/exchangecheckreturn/exportbag'

_WEIGHT_ENTRY = '/report-web/a/report/weightchecksum2/list'
_WEIGHT_RESULT = '/report-web/a/report/weightchecksum2/toprovince'
_WEIGHT_EXPORT = '/report-web/a/report/weightchecksum2/exportprovince'

# 需求书 4.1：单个表格下载异常后尝试三次。
_DOWNLOAD_RETRY = 3

# 真 xls 的公共文件头。215 页面导出的文件是 HTML 伪 xls，单独处理。
_OLE2_PREFIX = b'\xd0\xcf\x11\xe0'

# 下载层应使用这些稳定业务键命名文件。文件名可以有日期、前缀或后缀，
# _find_source_file 只按关键词匹配，不依赖接口返回的文件名。
SOURCE_SPECS = (
    ('verification', 1, ('出口验单监控统计',)),
    ('customs_export', 2, ('互封转关单核销情况', '出口')),
    ('customs_import', 3, ('互封转关单核销情况', '进口')),
    ('mutual_scan', 4, ('互换局安检退回总包处理情况',)),
    ('exchange_scan', 5, ('交换站安检退回处理总包统计',)),
    # 页面标题和实际下载文件名在录制中包含“及台港澳”，历史 4 月原始文件
    # 则省略该短语；用稳定的两段关键词兼容两种版本。
    ('weight_difference', 6, ('收寄局', '出口邮件差异重量汇总表')),
)

_EXTENSIONS = ('.xls', '.xlsx')
_TOTAL_NAMES = ('合计', '总计', '全国', '汇总')
_SUMMARY_SENTINELS = ('*', '-', '—', '——')


def resolve_report_month(data_date):
    """``data_date`` = 报告月1号 → (year, month)。"""
    date_value = _to_date(data_date)
    if date_value.day != 1:
        raise ValueError(
            'GJ-24 月报数据日必须是报告月1号，收到 %s' % date_value.isoformat())
    return date_value.year, date_value.month


def default_template_dir(task_id=None):
    """模板随包 ``scenarios/gj_24/templates/``。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")



class Gj24Handler(HandlerBase):
    """场景21：下载6张源表并生成关键生产指标附件。"""

    default_offset_days = 0
    scene_name = '国际口岸关键生产指标情况'
    message_keys = ('summary_message',)
    download_required = True

    def download(self, data_date=None):
        """按需求下载6张源表，已存在且有效的文件不重复下载。

        215 的“导出”由页面 table2excel 在浏览器端生成，没有真正的文件响应；
        因此优先保存查询结果 HTML（其内含完整结果表），必要时再尝试页面隐藏
        form 的 /exportprovince。保存的 HTML 仍使用 .xls 扩展名，后续读取阶段
        按内容识别处理。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('121 下载跳过：6张源表均已存在且有效，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        start_date, end_date = _report_month_range(data_date)
        start_dash = start_date.strftime('%Y-%m-%d')
        end_dash = end_date.strftime('%Y-%m-%d')
        start_compact = start_date.strftime('%Y%m%d')
        end_compact = end_date.strftime('%Y%m%d')
        month = start_date.strftime('%Y%m')
        download_date = datetime.date.today().strftime('%Y%m%d')

        paths = _source_paths(folder, download_date)
        downloaded = 0
        skipped = 0

        # 211：出口验单监控统计
        verification_form = {
            'pageNo': '1', 'pageSize': '20', 'officeCode': '', 'workSect': '',
            'startTime': start_dash, 'endTime': end_dash,
        }
        if _source_file_is_valid('verification', paths['verification']):
            skipped += 1
        else:
            self._download_binary_report(
                '121-211 出口验单监控统计', _VERIFICATION_ENTRY,
                _VERIFICATION_RESULT, _VERIFICATION_EXPORT,
                verification_form, paths['verification'])
            downloaded += 1

        # 212：互封转关单核销，出口和进口各自查询、各自导出。
        customs_common = {
            'workSect': '', 'userProvinceCode': '', 'userOrgCode': '',
            'provinceCode': '', 'orgCode': '', 'sendOrgCode': '',
            'recvOrgCode': '', 'oriOrgCode': '', 'flag': '1',
            'beginDate': start_compact, 'endDate': end_compact,
        }
        for direction, ie_flag, key in (
                ('出口', 'E', 'customs_export'),
                ('进口', 'I', 'customs_import')):
            form = dict(customs_common, ieFlag=ie_flag)
            if _source_file_is_valid(key, paths[key]):
                skipped += 1
                continue
            export_form = dict(form, isAll='1')
            self._download_binary_report(
                '121-212 互封转关单核销（%s）' % direction,
                _CUSTOMS_ENTRY, _CUSTOMS_RESULT, _CUSTOMS_EXPORT,
                form, paths[key], export_form=export_form)
            downloaded += 1

        # 213：统计方式选择“日”。beginMonth/endMonth 等字段是页面原始表单
        # 的伴随字段，保留以兼容服务端校验；dateType=d 时主要使用日期区间。
        mutual_form = {
            'forgCode': '', 'orgCode': ' ', 'workSectCode': ' ',
            'tuiYinCode': ' ', 'provinceCode': ' ', 'cityCode': ' ',
            'orgRecv': '', 'dateType': 'd',
            'beginDate': start_compact, 'endDate': end_compact,
            'beginMonth': month, 'endMonth': month,
            'beginYear': str(start_date.year - 1),
            'endYear': str(start_date.year - 1),
        }
        if _source_file_is_valid('mutual_scan', paths['mutual_scan']):
            skipped += 1
        else:
            self._download_binary_report(
                '121-213 互换局安检退回总包处理情况', _MUTUAL_ENTRY,
                _MUTUAL_RESULT, _MUTUAL_EXPORT, mutual_form,
                paths['mutual_scan'])
            downloaded += 1

        # 214：统计周期“月表”、查询类型“按邮袋”。查询接口是 POST，
        # 导出接口是 POST 但参数位于 query string，body 为空。
        exchange_form = {
            'workSect': '', 'provinceCode': '', 'destCountryCode': '',
            'destCountryCode2': '', 'destExchangeCode': '', 'orgCode': '',
            'changeCodeNo': ' ', 'changeName': '', 'tJ': '1',
            'radioGroup0': '1', 'beginMonth': month, 'endMonth': month,
            'packageCode': '', 'bagCode': '', 'itemId': '', 'mailSafe': '',
            'ifExcRe': '',
        }
        exchange_export_params = {
            'tJ': '1', 'destCountryCode': '', 'destCountryName': '',
            'destExchangeCode': '', 'destExchangeName': '', 'beginDate': '',
            'endDate': '', 'beginMonth': month, 'endMonth': month,
            'year': '', 'workSect': '', 'countryCode': '', 'cityCode': '',
            'countyCode': '', 'provinceCode': '', 'orgCode': '',
            'radioGroup0': '1', 'ifExcRe': '', 'bagReason': '',
        }
        if _source_file_is_valid('exchange_scan', paths['exchange_scan']):
            skipped += 1
        else:
            self._download_binary_report(
                '121-214 交换站安检退回处理总包统计', _EXCHANGE_ENTRY,
                _EXCHANGE_RESULT, _EXCHANGE_EXPORT, exchange_form,
                paths['exchange_scan'], export_params=exchange_export_params)
            downloaded += 1

        # 215：是否 VIP=全部，对应空 vipFlag。
        weight_form = {
            'workSect': '', 'provinceCode': '', 'cityCode': '',
            'countyCode': '', 'orgCode': '', 'userProvinceCode': '',
            'userCityCode': '', 'userOrgCode': '', 'userCountyCode': '',
            'destCountryCode': '', 'destCountryCode2': '',
            'changeCodeNo': ' ', 'timeLimits': '',
            'beginDate': start_compact, 'endDate': end_compact,
            'vipFlag': '',
        }
        if _source_file_is_valid('weight_difference', paths['weight_difference']):
            skipped += 1
        else:
            self._download_weight_report(weight_form, paths['weight_difference'])
            downloaded += 1

        status = 'skipped' if downloaded == 0 and skipped else 'success'
        slog.info('121 下载完成：status=%s downloaded=%d skipped=%d folder=%s',
                    status, downloaded, skipped, folder)
        return status

    def _download_files_complete(self, data_date):
        """兼容没有 downloaded.flag 的历史目录，并允许215 HTML伪xls。"""
        folder = self.scene_dir(data_date)
        D = datetime.date.today().strftime('%Y%m%d')
        paths = _source_paths(folder, D)
        return all(_source_file_is_valid(key, path)
                   for key, path in paths.items())

    def is_download_complete(self, data_date):
        """按6张源文件实际内容判断完成，绕过基类对215 HTML伪xls的误判。"""
        data_date = self._ensure_data_date(data_date)
        return self._download_files_complete(data_date)

    @staticmethod
    def _download_binary_report(label, entry_path, result_path, export_path,
                                result_form, target, export_form=None,
                                export_params=None):
        """通用 result → export 下载链，单表最多重试三次。"""
        export_form = result_form if export_form is None else export_form
        for attempt in range(1, _DOWNLOAD_RETRY + 1):
            try:
                slog.info('%s 下载尝试 %d/%d：打开入口页 %s',
                            label, attempt, _DOWNLOAD_RETRY, entry_path)
                _web().open(SERVER_BASE + entry_path)
                page_request('POST', result_path, form=result_form)
                if export_params is not None:
                    content = page_request('POST', export_path,
                                           params=export_params)
                else:
                    content = page_request('POST', export_path,
                                           form=export_form)
                save_file(target, content)
                slog.info('%s 下载成功：%s', label, target)
                return
            except Exception as exc:
                slog.warning('%s 下载失败：attempt=%d/%d error=%s',
                               label, attempt, _DOWNLOAD_RETRY, exc)
                if attempt >= _DOWNLOAD_RETRY:
                    raise RuntimeError(
                        '%s 下载失败（已重试%d次）：%s' %
                        (label, _DOWNLOAD_RETRY, exc)) from exc

    @staticmethod
    def _download_weight_report(form, target):
        """下载215结果表。

        录制显示导出按钮由 table2excel 在浏览器本地生成 HTML 文件，
        HAR 中的 exportprovincelog 只是空响应日志。因此先保存 /toprovince
        的结果 HTML；如果当前平台返回的结果页不含表格，再尝试隐藏表单的
        /exportprovince 接口。
        """
        last_error = None
        for attempt in range(1, _DOWNLOAD_RETRY + 1):
            try:
                slog.info('121-215 收寄局差异重量下载尝试 %d/%d：打开入口页',
                            attempt, _DOWNLOAD_RETRY)
                _web().open(SERVER_BASE + _WEIGHT_ENTRY)
                result_content = page_request('POST', _WEIGHT_RESULT, form=form)
                try:
                    _save_weight_response(target, result_content)
                except DownloadResponseError:
                    # 某些环境的 /toprovince 只返回外层页面，隐藏 form
                    # 仍可能返回可保存的结果。
                    export_content = page_request('POST', _WEIGHT_EXPORT,
                                                  form=form)
                    _save_weight_response(target, export_content)
                slog.info('121-215 收寄局差异重量下载成功：%s', target)
                return
            except Exception as exc:
                last_error = exc
                slog.warning('121-215 下载失败：attempt=%d/%d error=%s',
                               attempt, _DOWNLOAD_RETRY, exc)
        raise RuntimeError(
            '121-215 收寄局国际出口邮件差异重量汇总表下载失败（已重试%d次）：%s' %
            (_DOWNLOAD_RETRY, last_error)) from last_error

    def _generate_report(self, folder, data_date):
        year, month = resolve_report_month(data_date)
        return generate_report(
            data_folder=folder,
            template_dir=default_template_dir(self.task_id),
            data_year=year,
            data_month=month,
        )

    def _mail_title(self, data_date):
        year, month = resolve_report_month(data_date)
        return '%d年%d月份%s' % (year, month, self.scene_name)

    def _mail_attachments(self, folder, data_date):
        """同一封邮件附上6张原表ZIP（附件1）和通报工作簿（附件2）。"""
        output = (self.process_result or {}).get('output_path')
        year, month = resolve_report_month(data_date)
        if not output:
            output = os.path.join(
                folder, '%s：%d年%d月份国际口岸关键生产指标情况.xlsx' %
                (OUTPUT_PREFIX, year, month))
        if not os.path.isfile(output):
            raise FileNotFoundError('121 邮件附件缺少结果报表：%s' % output)
        zip_path = ((self.process_result or {}).get('zip_path') or
                    _raw_zip_path(folder, year, month))
        source_paths = _resolve_source_paths(folder)
        expected_names = [os.path.basename(source_paths[key])
                          for key, _, _ in SOURCE_SPECS]
        if not _raw_zip_is_valid(zip_path, expected_names):
            # 兼容旧目录或损坏ZIP：发送前按实际参与报表加工的6张原表补建。
            zip_path = _create_raw_zip(source_paths, folder, year, month)
        return [zip_path, output]


def _report_month_range(data_date):
    """``data_date`` 为报告月1号时，返回该自然月起止。"""
    start_date = _to_date(data_date)
    if start_date.day != 1:
        raise ValueError(
            'GJ-24 月报数据日必须是报告月1号，收到 %s' % start_date.isoformat())
    if start_date.month == 12:
        end_date = datetime.date(start_date.year, 12, 31)
    else:
        end_date = datetime.date(
            start_date.year, start_date.month + 1, 1) - datetime.timedelta(days=1)
    return start_date, end_date


def _previous_month_range(data_date):
    """兼容旧名：现等于报告月区间（data_date 已是报告月1号）。"""
    return _report_month_range(data_date)


def _source_paths(folder, download_date):
    """生成6张源表的规范落盘路径。

    文件名使用下载日期，避免同一报告月重复补取时互相覆盖；报表读取阶段
    只依赖业务关键词，不依赖日期部分。
    """
    return {
        'verification': os.path.join(
            folder, '出口验单监控统计%s.xls' % download_date),
        'customs_export': os.path.join(
            folder, '国际及台港澳互封转关单核销情况（出口）%s.xls' % download_date),
        'customs_import': os.path.join(
            folder, '国际及台港澳互封转关单核销情况（进口）%s.xls' % download_date),
        'mutual_scan': os.path.join(
            folder, '互换局安检退回总包处理情况%s.xls' % download_date),
        'exchange_scan': os.path.join(
            folder, '交换站安检退回处理总包统计%s.xls' % download_date),
        'weight_difference': os.path.join(
            folder, '收寄局国际及台港澳出口邮件差异重量汇总表%s.xls' % download_date),
    }


def _is_weight_html(data):
    """判断215响应是否是包含目标表格的 HTML，而非登录页。"""
    text = data.decode('utf-8', errors='ignore')
    normalised = re.sub(r'\s+', '', text)
    lower = normalised.lower()
    return (
        '<table' in lower and
        '收寄局' in text and
        '差异重量' in text and
        '出口邮件' in text
    )


def _decode_response(content):
    """解码 page_request 返回的 Base64 响应。"""
    if not isinstance(content, str) or not content:
        raise DownloadResponseError('下载返回为空，不落盘')
    try:
        return base64.b64decode(content, validate=True)
    except (ValueError, base64.binascii.Error) as exc:
        raise DownloadResponseError(
            '下载返回不是有效的 Base64 内容，不落盘：%s' % exc) from exc


def _save_weight_response(target, content):
    """保存215的二进制 xls 或 HTML 伪 xls 响应。"""
    data = _decode_response(content)
    if data.startswith(_OLE2_PREFIX) or _is_weight_html(data):
        os.makedirs(os.path.dirname(target), exist_ok=True)
        with open(target, 'wb') as stream:
            stream.write(data)
        return target
    raise DownloadResponseError(
        '215 下载响应不是差异重量表（既非 xls 也非包含目标表格的 HTML），不落盘')


def _is_weight_file_valid(path):
    """校验215文件，允许录制中实际产生的 HTML `.xls`。"""
    if not os.path.isfile(path):
        return False
    try:
        with open(path, 'rb') as stream:
            data = stream.read()
        return data.startswith(_OLE2_PREFIX) or _is_weight_html(data)
    except OSError:
        return False


def _source_file_is_valid(key, path):
    """按源表格式校验文件，避免 HTML 伪xls被公共校验器误判为无效。"""
    if key == 'weight_difference':
        return _is_weight_file_valid(path)
    return is_valid_download_file(path)


class Gj24HandlerReport:
    """6张原始表 → 5张核心结果表、通报文字页及原始数据ZIP。"""

    def __init__(self, template_path=None, output_dir=None):
        self.template_path = template_path
        self.output_dir = output_dir

    def build(self, data_folder, data_year, data_month):
        source_paths = _resolve_source_paths(data_folder)

        verification = _read_verification(source_paths['verification'])
        mutual = _read_scan(
            source_paths['mutual_scan'],
            ('原寄互换局名称', '原寄互换局', '互换局名称'),
            ('交换站安检退回袋数', '安检退回袋数', '交换站退回袋数'),
            ('互换局已在安检模块处理袋数', '已在安检模块处理袋数', '互换局处理袋数'),
            '121 互换局退回邮袋扫描表', scan_kind='mutual',
        )
        exchange = _read_scan(
            source_paths['exchange_scan'],
            ('发运交换站', '交换站名称', '交换站'),
            ('互换局在安检模块处理袋数', '安检模块处理袋数', '互换局处理袋数'),
            ('交换站安检退回扫描袋数', '安检退回扫描袋数', '交换站退回袋数'),
            '121 交换站退回邮袋扫描表', scan_kind='exchange',
        )
        customs = _read_customs(
            source_paths['customs_export'], source_paths['customs_import'])
        weight_rows = _read_rows(source_paths['weight_difference'])

        template_path = self.template_path
        wb = _prepare_workbook(template_path)
        _write_verification_sheet(wb[CORE_SHEETS[0]], verification, data_year, data_month)
        _write_scan_sheet(wb[CORE_SHEETS[1]], mutual, data_year, data_month, mutual=True)
        _write_scan_sheet(wb[CORE_SHEETS[2]], exchange, data_year, data_month, mutual=False)
        _write_weight_sheet(wb[CORE_SHEETS[3]], weight_rows, data_year, data_month)
        _write_customs_sheet(wb[CORE_SHEETS[4]], customs, data_year, data_month)
        _write_notice_sheet(
            wb[NOTICE_SHEET], verification, mutual, exchange, customs,
            weight_rows, data_year, data_month)

        _enable_formula_recalculation(wb)
        output_dir = self.output_dir or data_folder
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(
            output_dir, '%s：%d年%d月份国际口岸关键生产指标情况.xlsx' %
            (OUTPUT_PREFIX, data_year, data_month))
        wb.save(output_path)
        zip_path = _create_raw_zip(
            source_paths, output_dir, data_year, data_month)

        message = _build_summary_message(
            verification, mutual, exchange, customs, weight_rows,
            data_year, data_month, os.path.basename(output_path))
        message += '\n6张原始下载表已压缩为%s，与附件2报表一并发送。' % (
            os.path.basename(zip_path))
        return output_path, message


def generate_report(data_folder, template_dir=None, data_year=None, data_month=None):
    """生成场景121双附件，返回统一process交接结构。"""
    if data_year is None or data_month is None:
        raise ValueError('121 报表生成需要明确的报告年、报告月')
    template_path = None
    if template_dir:
        candidate = os.path.join(template_dir, TEMPLATE_NAME)
        if os.path.isfile(candidate):
            template_path = candidate
    scene = Gj24HandlerReport(template_path=template_path, output_dir=data_folder)
    output_path, message = scene.build(data_folder, data_year, data_month)
    return {
        'output_path': output_path,
        'zip_path': _raw_zip_path(data_folder, data_year, data_month),
        'messages': {'summary_message': message},
    }


def _normalise(value):
    if value is None:
        return ''
    return re.sub(r'\s+', '', str(value)).replace('（', '(').replace('）', ')')


def _find_source_file(folder, number, keywords):
    if not os.path.isdir(folder):
        return None
    keyword_text = tuple(_normalise(keyword) for keyword in keywords)
    ranked = []
    for filename in sorted(os.listdir(folder)):
        if not filename.lower().endswith(_EXTENSIONS):
            continue
        stem = _normalise(os.path.splitext(filename)[0])
        if not all(keyword in stem for keyword in keyword_text):
            continue
        number_mark = any(
            stem.startswith(prefix) for prefix in (
                '%d_' % number, '%02d_' % number,
                '%d-' % number, '%02d-' % number,
            ))
        ranked.append((0 if number_mark else 1, filename, os.path.join(folder, filename)))
    ranked.sort()
    return ranked[0][2] if ranked else None


def _resolve_source_paths(folder):
    """按业务键查齐6张原表；报表加工与ZIP使用同一批文件。"""
    source_paths = {}
    missing = []
    for key, number, keywords in SOURCE_SPECS:
        path = _find_source_file(folder, number, keywords)
        if path is None:
            missing.append('%d:%s' % (number, '、'.join(keywords)))
        else:
            source_paths[key] = path
    if missing:
        raise FileNotFoundError(
            '121 原始表不完整，缺少 %s。' % '、'.join(missing))
    return source_paths


def _raw_zip_path(folder, year, month):
    return os.path.join(
        folder, '%s：%d年%d月份国际口岸关键生产指标原始数据.zip' %
        (RAW_ZIP_PREFIX, year, month))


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
    """只将6张实际参与加工的源表打包，并在校验后原子落盘。"""
    ordered_paths = [source_paths[key] for key, _, _ in SOURCE_SPECS]
    names = [os.path.basename(path) for path in ordered_paths]
    if len(set(names)) != len(SOURCE_SPECS):
        raise ValueError('121 原始ZIP文件名重复，无法安全打包')
    for path in ordered_paths:
        if not os.path.isfile(path) or os.path.getsize(path) == 0:
            raise FileNotFoundError('121 原始ZIP缺少有效源表：%s' % path)
    os.makedirs(folder, exist_ok=True)
    target = _raw_zip_path(folder, year, month)
    fd, staged = tempfile.mkstemp(
        prefix='.121_raw_', suffix='.zip', dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(
                staged, 'w', compression=zipfile.ZIP_DEFLATED,
                compresslevel=6, allowZip64=True) as archive:
            for path, name in zip(ordered_paths, names):
                archive.write(path, arcname=name)
        with zipfile.ZipFile(staged, 'r') as archive:
            if archive.namelist() != names or archive.testzip() is not None:
                raise ValueError('121 原始ZIP校验失败，不落盘')
        os.replace(staged, target)
    finally:
        if os.path.exists(staged):
            os.unlink(staged)
    slog.info('121 原始数据ZIP完成：6张源表 path=%s', target)
    return target


def _read_rows(path):
    sheet = XlsReader.open_sheet(path, 0)
    return [[sheet.cell_value(row, col) for col in range(sheet.ncols)]
            for row in range(sheet.nrows)]


def _find_column(headers, aliases):
    normalised = [_normalise(value) for value in headers]
    alias_text = tuple(_normalise(alias) for alias in aliases)
    for alias in alias_text:
        for index, header in enumerate(normalised):
            if header == alias:
                return index
    for alias in alias_text:
        for index, header in enumerate(normalised):
            if alias and header and (alias in header or header in alias):
                return index
    return None


def _find_header(rows, dimension_aliases, metric_aliases, label):
    best = None
    candidates = []
    scan_end = min(len(rows), 30)
    for row_index in range(scan_end):
        candidates.append((row_index, rows[row_index]))
        # 真实导出可能把“出口/进口”或“应发验单量”放在上一行，
        # 与下一行的叶子表头合并后再匹配业务字段。
        if row_index + 1 < scan_end:
            candidates.append((row_index + 1, _merge_header_rows(
                rows[row_index], rows[row_index + 1])))
    for header_end, headers in candidates:
        dimension_col = _find_column(headers, dimension_aliases)
        if dimension_col is None:
            continue
        found = sum(_find_column(headers, aliases) is not None for aliases in metric_aliases)
        candidate = (found, -header_end, dimension_col, headers)
        if best is None or candidate[:3] > best[:3]:
            best = candidate
    if best is None or best[0] < len(metric_aliases):
        raise ValueError('%s 找不到完整表头，请核对接口导出字段' % label)
    header_end = -best[1]
    headers = best[3]
    columns = [_find_column(headers, aliases) for aliases in metric_aliases]
    return header_end, best[2], columns


def _merge_header_rows(first, second):
    width = max(len(first), len(second))
    merged = []
    for index in range(width):
        first_text = _normalise(first[index]) if index < len(first) else ''
        second_text = _normalise(second[index]) if index < len(second) else ''
        merged.append(first_text + second_text if first_text and second_text
                      else first_text or second_text)
    return merged


def _read_verification(path):
    rows = _read_rows(path)
    metric_aliases = (
        ('单式修改类报验量', '单式修改类应发验单量', '单式修改类报验报验量'),
        ('互换局报验量', '互换局应发验单量', '互换局报验报验量'),
        ('交换站报验量', '交换站应发验单量', '交换站报验报验量'),
        ('验单系统报验量', '验单系统应发验单量', '验单系统报验报验量'),
        ('合计报验量', '合计应发验单量', '合计报验报验量'),
        ('合计已生成验单量', '已生成验单量'),
        ('已发送电子验单量', '电子验单量'),
        ('寄送纸质验单量', '已寄送纸质验单量', '寄送纸质验单量'),
        ('合计发出验单量', '合计已发验单量', '合计发出验单量'),
    )
    header_row, institution_col, metric_cols = _find_header(
        rows, ('验单处理机构', '机构'), metric_aliases, '121 出口验单监控统计')
    grouped = {}
    for row in rows[header_row + 1:]:
        name = _text_at(row, institution_col)
        if _is_summary_row(row, institution_col):
            continue
        values = [_number_at(row, col) for col in metric_cols]
        if name:
            current = grouped.setdefault(name, [0.0] * len(values))
            for index, value in enumerate(values):
                current[index] += value
    result = list(grouped.items())
    if not result:
        raise ValueError('121 出口验单监控统计没有可汇总机构数据')
    return result


def _read_scan(path, dimension_aliases, denominator_aliases, numerator_aliases,
               label, scan_kind=None):
    rows = _read_rows(path)
    header_row, dimension_col, metric_cols = _find_header(
        rows, dimension_aliases, (denominator_aliases, numerator_aliases), label)
    org_code_col = None
    if scan_kind == 'mutual':
        org_code_col = _find_column(
            rows[header_row], ('原寄互换局代码', '互换局代码'))
    grouped = {}
    for row in rows[header_row + 1:]:
        name = _text_at(row, dimension_col)
        if _is_summary_row(row, dimension_col):
            continue
        # 4月业务样例只统计国内互换局（CN代码）；原始导出还包含
        # 川崎/东京/布鲁塞尔等境外机构，不能混入国内扫描率合计。
        if scan_kind == 'mutual' and org_code_col is not None:
            code = _normalise(_text_at(row, org_code_col)).upper()
            if code and not code.startswith('CN'):
                continue
        # 交换站样例只保留交换站，原表偶尔混入“青岛国际”等互换局。
        if scan_kind == 'exchange' and not name.endswith(('交换', '交换站')):
            continue
        if name:
            current = grouped.setdefault(name, [0.0, 0.0])
            current[0] += _number_at(row, metric_cols[0])
            current[1] += _number_at(row, metric_cols[1])
    result = [(name, values[0], values[1]) for name, values in grouped.items()]
    if not result:
        raise ValueError('%s没有可汇总机构数据' % label)
    return result


def _read_customs(export_path, import_path):
    result = {}
    for path, direction in ((export_path, 'export'), (import_path, 'import')):
        rows = _read_rows(path)
        metric_aliases = (
            ('转关单已核销总包', '已核销总包', '转关单核销总包'),
            ('转关单未核销总包', '未核销总包'),
        )
        header_row, destination_col, metric_cols = _find_header(
            rows,
            ('互换局（指运地）', '互换局(指运地)', '指运地', '目的地', '互换局'),
            metric_aliases,
            '121 %s互封转关单核销情况' % ('出口' if direction == 'export' else '进口'),
        )
        for row in rows[header_row + 1:]:
            name = _text_at(row, destination_col)
            if _is_summary_row(row, destination_col):
                continue
            if not name:
                continue
            values = result.setdefault(name, [0.0, 0.0, 0.0, 0.0])
            offset = 0 if direction == 'export' else 2
            values[offset] += _number_at(row, metric_cols[0])
            values[offset + 1] += _number_at(row, metric_cols[1])
    if not result:
        raise ValueError('121 互封转关单核销情况没有可汇总目的地数据')
    return result


def _text_at(row, index):
    if index is None or index >= len(row):
        return ''
    return str(row[index] or '').strip()


def _number_at(row, index):
    if index is None or index >= len(row):
        return 0.0
    value = row[index]
    if isinstance(value, str):
        value = value.replace(',', '').replace('，', '')
    return XlsReader.parse_number(value)


def _skip_name(value):
    normalised = _normalise(value)
    return (
        not normalised or
        normalised in tuple(_normalise(name) for name in _TOTAL_NAMES) or
        normalised in tuple(_normalise(name) for name in _SUMMARY_SENTINELS)
    )


def _is_summary_row(row, dimension_col):
    """过滤源表合计/汇总行。

    导出表的汇总标记并不一定出现在分组维度列：扫描表的第一列
    是“合计”，维度列却是 ``*``；转关单表第一列是“汇总”，
    “指运地”列却是 ``-``。两处都要校验，避免把已汇总数据再求和一次。
    """
    leading = _normalise(_text_at(row, 0))
    dimension = _text_at(row, dimension_col)
    total_names = tuple(_normalise(name) for name in _TOTAL_NAMES)
    return leading in total_names or _skip_name(dimension)


def _prepare_workbook(template_path):
    """加载业务模板并保留其原始 sheet。

    121 的表头合并、字体、边框、行高和列宽都是交付格式的一部分；
    不得在加载后删除核心 sheet 再新建空表。
    """
    if not template_path or not os.path.isfile(template_path):
        raise FileNotFoundError(
            '121 模板缺失：请提供 template_GJ-24.xlsx，'
            '本场景不再使用空白工作簿降级生成。')
    wb = openpyxl.load_workbook(template_path)
    missing = [name for name in CORE_SHEETS if name not in wb.sheetnames]
    if missing:
        raise ValueError('121 模板缺少核心sheet：%s' % '、'.join(missing))
    if NOTICE_SHEET not in wb.sheetnames:
        raise ValueError('121 模板缺少“通报文字”sheet：请更新 template_GJ-24.xlsx')
    return wb


def _capture_row_template(ws, row, max_col):
    """捕获一行的样式和行属性，供动态明细行/合计行复用。"""
    dimension = ws.row_dimensions[row]
    return {
        'styles': [copy(ws.cell(row, col)._style)
                   for col in range(1, max_col + 1)],
        'height': dimension.height,
        'hidden': dimension.hidden,
        'outlineLevel': dimension.outlineLevel,
        'collapsed': dimension.collapsed,
    }


def _apply_row_template(ws, row, template, column_map=None):
    """将捕获的行样式应用到目标行。"""
    styles = template['styles']
    target_width = len(column_map) if column_map is not None else len(styles)
    for target_col in range(1, target_width + 1):
        source_col = (column_map[target_col - 1]
                      if column_map is not None else target_col)
        ws.cell(row, target_col)._style = copy(styles[source_col - 1])
    dimension = ws.row_dimensions[row]
    dimension.height = template['height']
    dimension.hidden = template['hidden']
    dimension.outlineLevel = template['outlineLevel']
    dimension.collapsed = template['collapsed']


def _clear_body_rows(ws, start_row):
    """删除旧数据区，保留表头、合并结构与 sheet 页面设置。"""
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)
    for row in list(ws.row_dimensions):
        if isinstance(row, int) and row >= start_row:
            del ws.row_dimensions[row]


def _find_total_row(ws, column, start_row):
    total_names = tuple(_normalise(name) for name in _TOTAL_NAMES)
    for row in range(start_row, ws.max_row + 1):
        if _normalise(ws.cell(row, column).value) in total_names:
            return row
    raise ValueError('%s 模板找不到合计/总计行' % ws.title)


def _write_rows(ws, start_row, rows):
    for row_index, values in enumerate(rows, start=start_row):
        for col_index, value in enumerate(values, start=1):
            ws.cell(row_index, col_index).value = value


def _set_print_area(ws, max_col, max_row):
    last_column = openpyxl.utils.get_column_letter(max_col)
    ws.print_area = 'A1:%s%d' % (last_column, max_row)


def _write_verification_sheet(ws, records, year, month):
    max_col = 13
    total_template_row = _find_total_row(ws, 2, 5)
    data_template = _capture_row_template(ws, 5, max_col)
    total_template = _capture_row_template(ws, total_template_row, max_col)
    _clear_body_rows(ws, 5)

    ws['A1'] = '附件2-1'
    ws['A2'] = '%d年%d月份出口验单处理情况统计表' % (year, month)
    row = 5
    totals = [0.0] * 9
    for number, (name, values) in enumerate(records, start=1):
        for index, value in enumerate(values):
            totals[index] += value
        _apply_row_template(ws, row, data_template)
        _write_rows(ws, row, [[number, name] + values[:5] + [values[5],
            '=H%d/G%d' % (row, row), values[6], values[7], values[8],
            '=L%d/H%d' % (row, row)]])
        row += 1
    _apply_row_template(ws, row, total_template)
    _write_rows(ws, row, [[None, '总计'] + totals[:5] + [totals[5],
        '=H%d/G%d' % (row, row), totals[6], totals[7], totals[8],
        '=L%d/H%d' % (row, row)]])
    _set_print_area(ws, max_col, row)


def _write_scan_sheet(ws, records, year, month, mutual):
    if mutual:
        title = '附件2-2'
        subtitle = '%d年%d月份互换局退回邮袋扫描率统计表' % (year, month)
    else:
        title = '附件2-3'
        subtitle = '%d年%d月份交换站退回邮袋扫描率统计表' % (year, month)

    max_col = 5
    data_template = _capture_row_template(ws, 5, max_col)
    _clear_body_rows(ws, 5)
    ws['A1'] = title
    ws['A2'] = subtitle
    total_denominator = sum(record[1] for record in records)
    total_numerator = sum(record[2] for record in records)
    ws['A4'] = '合计'
    ws['C4'] = total_denominator
    ws['D4'] = total_numerator
    ws['E4'] = '=D4/C4'
    for row, (name, denominator, numerator) in enumerate(records, start=5):
        _apply_row_template(ws, row, data_template)
        _write_rows(ws, row, [[row - 4, name, denominator, numerator,
                               '=D%d/C%d' % (row, row)]])
    _set_print_area(ws, max_col, 4 + len(records))


def _write_weight_sheet(ws, source_rows, year, month):
    if len(source_rows) < 5:
        raise ValueError('121 差异重量表行数不足，无法识别标题/表头/合计行')
    source_width = max(len(row) for row in source_rows)
    if source_width < 6 or (source_width - 2) % 4:
        raise ValueError(
            '121 差异重量表列结构异常：共%d列，'
            '期望为“序号+收寄省+N组4列指标”' % source_width)

    # 4月样例把原始导出中全零的“一点清关”“其他”组省略，
    # 把合计组留在最后。未来新增组若有业务数据则仍动态扩列。
    selected_columns = [0, 1]
    total_start = source_width - 4
    for start_col in range(2, total_start, 4):
        has_data = any(
            _number_at(row, col) != 0.0
            for row in source_rows[4:]
            for col in range(start_col, start_col + 4)
        )
        if has_data:
            selected_columns.extend(range(start_col, start_col + 4))
    selected_columns.extend(range(total_start, source_width))
    column_count = len(selected_columns)
    projected_rows = [
        [row[col] if col < len(row) else '' for col in selected_columns]
        for row in source_rows
    ]

    template_width = ws.max_column
    if template_width < 6 or (template_width - 2) % 4:
        raise ValueError('121 模板差异重量表列结构异常：%d列' % template_width)
    row_templates = {
        row: _capture_row_template(ws, row, template_width)
        for row in range(1, 8)
    }
    column_templates = {}
    for col in range(1, template_width + 1):
        dimension = ws.column_dimensions[openpyxl.utils.get_column_letter(col)]
        column_templates[col] = {
            'width': dimension.width,
            'hidden': dimension.hidden,
            'bestFit': dimension.bestFit,
            'outlineLevel': dimension.outlineLevel,
            'collapsed': dimension.collapsed,
        }

    template_total_start = template_width - 3
    target_total_start = column_count - 3
    normal_style_start = max(3, template_total_start - 4)
    column_map = []
    for target_col in range(1, column_count + 1):
        if target_col <= 2:
            source_col = target_col
        elif target_col >= target_total_start:
            source_col = template_total_start + target_col - target_total_start
        elif target_col < template_total_start:
            source_col = target_col
        else:
            source_col = normal_style_start + (target_col - 3) % 4
        column_map.append(source_col)

    for merged in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged))
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)
    for row in list(ws.row_dimensions):
        if isinstance(row, int):
            del ws.row_dimensions[row]

    start_date = datetime.date(year, month, 1)
    next_month = (start_date.replace(day=28) + datetime.timedelta(days=4)).replace(day=1)
    end_date = next_month - datetime.timedelta(days=1)
    title = _text_at(projected_rows[0], 0) or '收寄局国际及台港澳出口邮件差异重量汇总表'
    period = '开始日期: %s - 结束日期：%s' % (
        start_date.strftime('%Y%m%d'), end_date.strftime('%Y%m%d'))
    output_rows = [
        ['附件2-4'], [title], [period],
        list(projected_rows[2]), list(projected_rows[3]),
    ] + [list(row) for row in projected_rows[4:]]

    for col, source_col in enumerate(column_map, start=1):
        target = ws.column_dimensions[openpyxl.utils.get_column_letter(col)]
        source = column_templates[source_col]
        target.width = source['width']
        target.hidden = source['hidden']
        target.bestFit = source['bestFit']
        target.outlineLevel = source['outlineLevel']
        target.collapsed = source['collapsed']
    for row in range(1, len(output_rows) + 1):
        source_row = row if row <= 6 else 7
        _apply_row_template(ws, row, row_templates[source_row], column_map)
    _write_rows(ws, 1, output_rows)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=column_count)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=column_count)
    ws.merge_cells(start_row=4, start_column=1, end_row=5, end_column=1)
    ws.merge_cells(start_row=4, start_column=2, end_row=5, end_column=2)
    for start_col in range(3, column_count + 1, 4):
        ws.merge_cells(start_row=4, start_column=start_col,
                       end_row=4, end_column=start_col + 3)
    ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=2)
    _set_print_area(ws, column_count, len(output_rows))


def _write_customs_sheet(ws, records, year, month):
    max_col = 8
    total_template_row = _find_total_row(ws, 2, 5)
    data_template = _capture_row_template(ws, 5, max_col)
    total_template = _capture_row_template(ws, total_template_row, max_col)
    _clear_body_rows(ws, 5)
    ws['A1'] = '附件2-5'
    ws['A2'] = '%d年%d月份国际互封转关单核销情况表' % (year, month)

    total = [0.0] * 4
    for name, values in records.items():
        for index, value in enumerate(values):
            total[index] += value
    for row, (name, values) in enumerate(records.items(), start=5):
        _apply_row_template(ws, row, data_template)
        _write_rows(ws, row, [[row - 4, name] + values + [
            values[0] + values[2], values[1] + values[3]]])
    total_row = 5 + len(records)
    _apply_row_template(ws, total_row, total_template)
    _write_rows(ws, total_row, [[None, '合计'] + total + [
        total[0] + total[2], total[1] + total[3]]])
    _set_print_area(ws, max_col, total_row)


def _enable_formula_recalculation(wb):
    calculation = getattr(wb, 'calculation', None)
    if calculation is not None:
        calculation.calcMode = 'auto'
        calculation.fullCalcOnLoad = True
        calculation.forceFullCalc = True


def _ratio(numerator, denominator):
    return numerator / denominator if denominator else 0.0


def _percent_text(value):
    return '%.2f%%' % (value * 100)


def _bad_names(records, threshold, denominator_index=1, numerator_index=2):
    names = []
    for record in records:
        if _ratio(record[numerator_index], record[denominator_index]) < threshold:
            names.append(record[0])
    return names


def _weight_difference_kg(rows):
    """返回重量差异表最后“合计”分组的净差异kg。

    每个业务种类都有一列“差异重量kg”，最后一列是这些分类的合计。
    如果将所有差异重量列相加，会把净差异重复计算一次。
    """
    header_row = None
    columns = []
    for row_index, row in enumerate(rows[:15]):
        found = [index for index, value in enumerate(row)
                 if '差异重量' in _normalise(value)]
        if len(found) > len(columns):
            header_row, columns = row_index, found
    if header_row is None:
        return 0.0
    total_difference_col = max(columns)
    total = 0.0
    for row in rows[header_row + 1:]:
        if _is_summary_row(row, 1):
            continue
        total += _number_at(row, total_difference_col)
    return total


def _remove_suffix(value, suffix):
    text = str(value or '')
    return text[:-len(suffix)] if suffix and text.endswith(suffix) else text


def _notice_rate_text(rate, threshold=None):
    """通报文字按样例简洁展示百分比，同时避免四舍五入掩盖未达标。"""
    percent = rate * 100
    standard = threshold * 100 if threshold is not None else None
    for digits in (1, 2, 3, 4):
        formatted = ('%.*f' % (digits, percent)).rstrip('0').rstrip('.')
        rounded = float(formatted)
        if ((percent >= 100 or rounded < 100) and
                (standard is None or (percent < standard) == (rounded < standard))):
            return formatted + '%'
    return ('%.4f' % percent).rstrip('0').rstrip('.') + '%'


def _notice_threshold_text(rate, threshold):
    standard = '%d%%' % round(threshold * 100)
    if rate == threshold:
        return '达到达标值（%s）' % standard
    difference = abs(rate - threshold) * 100
    for digits in (1, 2, 3, 4):
        points = ('%.*f' % (digits, difference)).rstrip('0').rstrip('.')
        if float(points) > 0:
            break
    direction = '高于' if rate > threshold else '低于'
    return '%s达标值（%s）%s个百分点' % (direction, standard, points)


def _notice_bad_names(records, threshold, denominator_index, numerator_index,
                      suffixes=()):
    names = []
    for record in records:
        denominator = record[denominator_index]
        if denominator <= 0 or record[numerator_index] / denominator >= threshold:
            continue
        name = str(record[0])
        for suffix in suffixes:
            name = _remove_suffix(name, suffix)
        names.append(name)
    return names


def _notice_result_text(names, unit):
    return ('、'.join(names) + '未达标。') if names else ('各%s均达标。' % unit)


def _notice_contents(verification, mutual, exchange, customs, weight_rows,
                     year, month):
    """把五张核心表的汇总值组织为需求书 3.3 的概览和五项分析。"""
    verify_expected = sum(values[4] for _, values in verification)
    verify_generated = sum(values[5] for _, values in verification)
    verify_sent = sum(values[8] for _, values in verification)
    mutual_denominator = sum(record[1] for record in mutual)
    mutual_numerator = sum(record[2] for record in mutual)
    exchange_denominator = sum(record[1] for record in exchange)
    exchange_numerator = sum(record[2] for record in exchange)
    if not all((verify_expected, verify_generated,
                mutual_denominator, exchange_denominator)):
        raise ValueError('121 通报文字生成中止：关键指标全国分母为0')

    generation_rate = verify_generated / verify_expected
    sending_rate = verify_sent / verify_generated
    mutual_rate = mutual_numerator / mutual_denominator
    exchange_rate = exchange_numerator / exchange_denominator
    import_unverified = round(sum(values[3] for values in customs.values()))
    export_unverified = round(sum(values[1] for values in customs.values()))
    weight_tons = _weight_difference_kg(weight_rows) / 1000

    bad_generation = [
        _remove_suffix(name, '国际') for name, values in verification
        if values[4] > 0 and values[5] / values[4] < 0.98]
    bad_sending = [
        _remove_suffix(name, '国际') for name, values in verification
        if values[5] > 0 and values[8] / values[5] < 0.98]
    bad_mutual = _notice_bad_names(mutual, 0.95, 1, 2)
    bad_exchange = _notice_bad_names(
        exchange, 0.95, 1, 2, ('交换站', '交换'))

    overview = (
        '%d月份，全国国际验单生成率%s，国际验单寄送率%s；'
        '互换局退回邮袋扫描率%s，交换站退回邮袋扫描率%s；'
        '重量稽核差异重量%.2f吨；进口互封转关单未核销总包%d个，'
        '出口互封转关单未核销总包%d个。' % (
            month, _notice_rate_text(generation_rate),
            _notice_rate_text(sending_rate), _notice_rate_text(mutual_rate),
            _notice_rate_text(exchange_rate), weight_tons,
            import_unverified, export_unverified))
    analyses = (
        ('国际验单生成率', generation_rate, 0.98,
         _notice_result_text(bad_generation, '验单处理机构')),
        ('国际验单寄送率', sending_rate, 0.98,
         _notice_result_text(bad_sending, '验单处理机构')),
        ('互换局退回邮袋扫描率', mutual_rate, 0.95,
         _notice_result_text(bad_mutual, '互换局')),
        ('交换站退回邮袋扫描率', exchange_rate, 0.95,
         _notice_result_text(bad_exchange, '交换站')),
    )
    contents = {
        1: '%d年%d月份国际口岸关键生产指标情况通报' % (year, month),
        3: overview,
        5: '（一）关键生产指标完成情况',
    }
    for number, (name, rate, threshold, result_text) in enumerate(analyses, start=1):
        heading_row = 7 + (number - 1) * 3
        contents[heading_row] = '%d. %s' % (number, name)
        contents[heading_row + 1] = (
            '%d月份，全国%s%s，%s。%s' % (
                month, name, _notice_rate_text(rate, threshold),
                _notice_threshold_text(rate, threshold), result_text))
    contents[19] = '5. 互封转关单核销情况'
    contents[20] = (
        '%d月份，全国互换局进出口互封转关单未核销总包%d个（详见附件2）。' % (
            month, import_unverified + export_unverified))
    return contents


def _write_notice_sheet(ws, verification, mutual, exchange, customs,
                        weight_rows, year, month):
    """把完整通报文字写入模板新增的“通报文字”页。"""
    contents = _notice_contents(
        verification, mutual, exchange, customs, weight_rows, year, month)
    for row, value in contents.items():
        ws.cell(row=row, column=1).value = value
    for row in (3, 8, 11, 14, 17, 20):
        width = sum(2 if ord(char) > 255 else 1 for char in contents[row])
        lines = max(2, (width + 95) // 96)
        ws.row_dimensions[row].height = 22 * lines
    ws.sheet_view.showGridLines = False
    _set_print_area(ws, 8, 20)


def _build_summary_message(verification, mutual, exchange, customs, weight_rows,
                           year, month, output_name):
    verify_expected = sum(record[1][4] for record in verification)
    verify_generated = sum(record[1][5] for record in verification)
    verify_sent = sum(record[1][8] for record in verification)
    mutual_denominator = sum(record[1] for record in mutual)
    mutual_numerator = sum(record[2] for record in mutual)
    exchange_denominator = sum(record[1] for record in exchange)
    exchange_numerator = sum(record[2] for record in exchange)
    export_unverified = sum(values[1] for values in customs.values())
    import_unverified = sum(values[3] for values in customs.values())
    weight_tons = _weight_difference_kg(weight_rows) / 1000.0
    message = (
        '%d年%d月份关键生产指标附件已生成：%s；验单生成率%s，验单寄送率%s，'
        '互换局退回邮袋扫描率%s，交换站退回邮袋扫描率%s，差异重量净额%.2f吨；'
        '互封转关单未核销总包（出口%.0f、进口%.0f）。' % (
            year, month, output_name,
            _percent_text(_ratio(verify_generated, verify_expected)),
            _percent_text(_ratio(verify_sent, verify_generated)),
            _percent_text(_ratio(mutual_numerator, mutual_denominator)),
            _percent_text(_ratio(exchange_numerator, exchange_denominator)),
            weight_tons,
            export_unverified, import_unverified))
    warnings = []
    bad_generation = [name for name, values in verification
                      if _ratio(values[5], values[4]) < 0.98]
    bad_sending = [name for name, values in verification
                   if _ratio(values[8], values[5]) < 0.98]
    bad_mutual = _bad_names(mutual, 0.95)
    bad_exchange = _bad_names(exchange, 0.95)
    if bad_generation:
        warnings.append('验单生成率未达98%%机构：%s' % '、'.join(
            _remove_suffix(name, '国际') for name in bad_generation))
    if bad_sending:
        warnings.append('验单寄送率未达98%%机构：%s' % '、'.join(
            _remove_suffix(name, '国际') for name in bad_sending))
    if bad_mutual:
        warnings.append('互换局扫描率未达95%%机构：%s' % '、'.join(bad_mutual))
    if bad_exchange:
        warnings.append('交换站扫描率未达95%%机构：%s' % '、'.join(
            _remove_suffix(name, '交换') for name in bad_exchange))
    return message + (' ' + '；'.join(warnings) if warnings else '')
