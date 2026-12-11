# -*- coding: utf-8 -*-
"""GJ-75（原 task 122 / 登记册 75-GJ）· 出口全程时限每日通报（美向e邮宝）。

复用统一登录态与 HandlerBase 调度。下载请求按 2026-09-16 的接口录制：
打开 /list → POST /result → 从结果页 exportForm 取参数 → POST /export。
查询保留录制中默认的全部寄达洲，并仅限寄达国家/地区美国（US）；收寄省份保留全选。
每天下载当月累计 85/90、85/95 两张表；T−7 为月末时再下载上月整月两张表。47 列省份
源表按需求书生成原格式；
46 列录制源表按寄达地生成明确标注的独立结果，不伪造省份数据。
"""

from copy import copy
import base64
import datetime
from decimal import Decimal
from html.parser import HTMLParser
import os
import re
import time

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError, SERVER_BASE, is_valid_download_file, page_request,
    save_file,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date

def _web():
    from packages.webdriver import webClient
    return webClient


_PREFIX = '/report-web/a/report/exportwholelimitnew'
_ENTRY = _PREFIX + '/list'
_RESULT = _PREFIX + '/result'
_EXPORT = _PREFIX + '/export'
_TEMPLATE_NAME = 'template_GJ-75.xlsx'
_MAX_RETRIES = 3
_RETRY_WAIT_SECONDS = 1
_RECORDED_CONTINENTS = [
    ('AFRICA', '非洲'), ('AMERICA', '美洲'), ('ANTARCTICA', '南极洲'),
    ('ASIA', '亚洲'), ('EUROPE', '欧洲'), ('KHL', '卡哈拉'),
    ('OCEANIA', '大洋洲'), ('ZD12', '重点12国'), ('OZ14', '欧洲14国'),
]

_RECORDED_COUNTRIES = [
    ('AD', '安道尔'), ('AE', '阿联酋'), ('AF', '阿富汗'), ('AG', '安提瓜和巴布达'),
    ('AI', '安圭拉岛（英）'), ('AL', '阿尔巴尼亚'), ('AM', '亚美尼亚'), ('AO', '安哥拉'),
    ('AQ', '南极洲'), ('AR', '阿根廷'), ('AS', '美属萨摩亚'), ('AT', '奥地利'),
    ('AU', '澳大利亚'), ('AW', '阿鲁巴'), ('AX', '奥兰群岛（芬兰自治省）'), ('AZ', '阿塞拜疆'),
    ('BA', '波斯尼亚和黑塞哥维那（波黑）'), ('BB', '巴巴多斯'), ('BD', '孟加拉国'), ('BE', '比利时'),
    ('BF', '布基纳法索'), ('BG', '保加利亚'), ('BH', '巴林'), ('BI', '布隆迪'),
    ('BJ', '贝宁'), ('BL', '圣巴泰勒米'), ('BM', '百慕大'), ('BN', '文莱'),
    ('BO', '玻利维亚'), ('BQ', '博内尔岛、圣尤斯特歇斯岛和萨巴岛(荷兰加勒比地区)'),
    ('BR', '巴西'), ('BS', '巴哈马'), ('BT', '不丹'), ('BV', '布韦岛'),
    ('BW', '博茨瓦纳'), ('BY', '白俄罗斯'), ('BZ', '伯利兹'), ('CA', '加拿大'),
    ('CC', '科科斯（基灵）群岛'), ('CD', '刚果（金）'), ('CF', '中非共和国'), ('CG', '刚果（布）'),
    ('CH', '瑞士'), ('CI', '科特迪瓦'), ('CK', '库克群岛'), ('CL', '智利'),
    ('CM', '喀麦隆'), ('CN', '中国'), ('CO', '哥伦比亚'), ('CR', '哥斯达黎加'),
    ('CU', '古巴'), ('CV', '佛得角'), ('CW', '库拉索'), ('CX', '圣诞岛'),
    ('CY', '塞浦路斯'), ('CZ', '捷克'), ('DE', '德国'), ('DJ', '吉布提'),
    ('DK', '丹麦'), ('DM', '多米尼克'), ('DO', '多米尼加'), ('DZ', '阿尔及利亚'),
    ('EC', '厄瓜多尔'), ('EE', '爱沙尼亚'), ('EG', '埃及'), ('EH', '西撒哈拉'),
    ('ER', '厄立特里亚'), ('ES', '西班牙'), ('ET', '埃塞俄比亚'), ('FI', '芬兰'),
    ('FJ', '斐济'), ('FK', '福克兰群岛（马尔维纳斯）'), ('FM', '密克罗尼西亚'), ('FO', '法罗群岛'),
    ('FR', '法国'), ('GA', '加蓬'), ('GB', '英国'), ('GD', '格林纳达'),
    ('GE', '格鲁吉亚'), ('GF', '法属圭亚那'), ('GG', '根西岛'), ('GH', '加纳'),
    ('GI', '直布罗陀'), ('GL', '格陵兰'), ('GM', '冈比亚'), ('GN', '几内亚'),
    ('GP', '瓜德罗普'), ('GQ', '赤道几内亚'), ('GR', '希腊'),
    ('GS', '南乔治亚岛和南桑威奇群岛'), ('GT', '危地马拉'), ('GU', '关岛'),
    ('GW', '几内亚比绍'), ('GY', '圭亚那'), ('HK', '香港（中国特别行政区）'),
    ('HM', '赫德岛和麦克唐纳岛'), ('HN', '洪都拉斯'), ('HR', '克罗地亚'), ('HT', '海地'),
    ('HU', '匈牙利'), ('ID', '印度尼西亚'), ('IE', '爱尔兰'), ('IL', '以色列'),
    ('IM', '马恩岛'), ('IN', '印度'), ('IO', '英属印度洋领地'), ('IQ', '伊拉克'),
    ('IR', '伊朗'), ('IS', '冰岛'), ('IT', '意大利'), ('JE', '泽西岛'),
    ('JM', '牙买加'), ('JO', '约旦'), ('JP', '日本'), ('KE', '肯尼亚'),
    ('KG', '吉尔吉斯斯坦'), ('KH', '柬埔寨'), ('KI', '基里巴斯'), ('KM', '科摩罗'),
    ('KN', '圣基茨和尼维斯'), ('KP', '朝鲜'), ('KR', '韩国'), ('KW', '科威特'),
    ('KY', '开曼群岛'), ('KZ', '哈萨克斯坦'), ('LA', '老挝'), ('LB', '黎巴嫩'),
    ('LC', '圣卢西亚'), ('LI', '列支敦士登'), ('LK', '斯里兰卡'), ('LR', '利比里亚'),
    ('LS', '莱索托'), ('LT', '立陶宛'), ('LU', '卢森堡'), ('LV', '拉脱维亚'),
    ('LY', '利比亚'), ('MA', '摩洛哥'), ('MC', '摩纳哥'), ('MD', '摩尔多瓦'),
    ('ME', '黑山'), ('MF', '圣马丁（法属）'), ('MG', '马达加斯加'), ('MH', '马绍尔群岛'),
    ('MK', '北马其顿'), ('ML', '马里'), ('MM', '缅甸'), ('MN', '蒙古国'),
    ('MO', '澳门（中国特别行政区）'), ('MP', '北马里亚纳群岛'), ('MQ', '马提尼克'),
    ('MR', '毛里塔尼亚'), ('MS', '蒙特塞拉特'), ('MT', '马耳他'), ('MU', '毛里求斯'),
    ('MV', '马尔代夫'), ('MW', '马拉维'), ('MX', '墨西哥'), ('MY', '马来西亚'),
    ('MZ', '莫桑比克'), ('NA', '纳米比亚'), ('NC', '新喀里多尼亚'), ('NE', '尼日尔'),
    ('NF', '诺福克岛'), ('NG', '尼日利亚'), ('NI', '尼加拉瓜'), ('NL', '荷兰'),
    ('NO', '挪威'), ('NP', '尼泊尔'), ('NR', '瑙鲁'), ('NU', '纽埃'),
    ('NZ', '新西兰'), ('OM', '阿曼'), ('PA', '巴拿马'), ('PE', '秘鲁'),
    ('PF', '法属波利尼西亚'), ('PG', '巴布亚新几内亚'), ('PH', '菲律宾'), ('PK', '巴基斯坦'),
    ('PL', '波兰'), ('PM', '圣皮埃尔和密克隆'), ('PN', '皮特凯恩群岛'), ('PR', '波多黎各'),
    ('PS', '巴勒斯坦'), ('PT', '葡萄牙'), ('PW', '帕劳'), ('PY', '巴拉圭'),
    ('QA', '卡塔尔'), ('RE', '留尼汪'), ('RO', '罗马尼亚'), ('RS', '塞尔维亚'),
    ('RU', '俄罗斯'), ('RW', '卢旺达'), ('SA', '沙特阿拉伯'), ('SB', '所罗门群岛'),
    ('SC', '塞舌尔'), ('SD', '苏丹'), ('SE', '瑞典'), ('SG', '新加坡'),
    ('SH', '圣赫勒拿–阿森松–特里斯坦–达库尼亚'), ('SI', '斯洛文尼亚'),
    ('SJ', '斯瓦尔巴和扬马延'), ('SK', '斯洛伐克'), ('SL', '塞拉利昂'), ('SM', '圣马力诺'),
    ('SN', '塞内加尔'), ('SO', '索马里'), ('SR', '苏里南'), ('SS', '南苏丹'),
    ('ST', '圣多美和普林西比'), ('SV', '萨尔瓦多'), ('SX', '圣马丁（荷兰属）'),
    ('SY', '叙利亚'), ('SZ', '斯威士兰'), ('TC', '特克斯和凯科斯群岛'), ('TD', '乍得'),
    ('TF', '法属南部领地'), ('TG', '多哥'), ('TH', '泰国'), ('TJ', '塔吉克斯坦'),
    ('TK', '托克劳'), ('TL', '东帝汶'), ('TM', '土库曼斯坦'), ('TN', '突尼斯'),
    ('TO', '汤加'), ('TR', '土耳其'), ('TT', '特立尼达和多巴哥'), ('TV', '图瓦卢'),
    ('TW', '中国台湾'), ('TZ', '坦桑尼亚'), ('UA', '乌克兰'), ('UG', '乌干达'),
    ('UM', '美国本土外小岛屿'), ('US', '美国'), ('UY', '乌拉圭'), ('UZ', '乌兹别克斯坦'),
    ('VA', '梵蒂冈'), ('VC', '圣文森特和格林纳丁斯'),
    ('VE', '委内瑞拉玻利瓦尔共和国（委内瑞拉）'), ('VG', '英属维尔京群岛'),
    ('VI', '美属维尔京群岛'), ('VN', '越南'), ('VU', '瓦努阿图'),
    ('WF', '瓦利斯和富图纳'), ('WS', '萨摩亚'), ('YE', '也门'), ('YT', '马约特'),
    ('ZA', '南非'), ('ZM', '赞比亚'), ('ZW', '津巴布韦'),
]

_RECORDED_PROVINCES = [
    '110000', '120000', '130000', '140000', '150000', '210000',
    '220000', '230000', '310000', '320000', '330000', '340000',
    '350000', '360000', '370000', '410000', '420000', '430000',
    '440000', '450000', '460000', '500000', '510000', '520000',
    '530000', '540000', '610000', '620000', '630000', '640000',
    '650000', '710000', '810000', '820000',
]


def _periods(data_date):
    """data_date 是报表截止日 T−7；文件名日期为实际运行日 T。"""
    end = _to_date(data_date)
    start = end.replace(day=1)
    previous_end = start - datetime.timedelta(days=1)
    previous_start = previous_end.replace(day=1)
    run_date = end + datetime.timedelta(days=7)
    return (
        (start, end, run_date.strftime('%Y%m%d')),
        (previous_start, previous_end, previous_end.strftime('%Y%m')),
    )


def _source_filename(stamp, second_rate):
    return '出口全程时限%s（达成率85、%s%%）.xls' % (stamp, second_rate)


def _is_month_end(data_date):
    """数据截止日 T−7 为自然月最后一天时，触发上月整月表。"""
    end = _to_date(data_date)
    return (end + datetime.timedelta(days=1)).day == 1


def _expected_sources(data_date):
    (start, end, stamp), (prev_start, prev_end, prev_stamp) = _periods(data_date)
    sources = [
        (start, end, second_rate, _source_filename(stamp, second_rate))
        for second_rate in (90, 95)
    ]
    if _is_month_end(data_date):
        sources.extend(
            (prev_start, prev_end, second_rate,
             _source_filename(prev_stamp, second_rate))
            for second_rate in (90, 95)
        )
    return sources


def _query_form(start, end, second_rate, run_date):
    """复现 /result 表单；寄达洲保留默认全选，寄达国家限为 US，省份保留录制全选。"""
    continents = [item[0] for item in _RECORDED_CONTINENTS]
    countries = [code for code, _ in _RECORDED_COUNTRIES if code == 'US']
    continent_names = [item[1] for item in _RECORDED_CONTINENTS]
    country_names = [name for code, name in _RECORDED_COUNTRIES
                     if code in countries]
    provinces = list(_RECORDED_PROVINCES)
    week_end = run_date - datetime.timedelta(days=run_date.weekday() + 1)
    week_start = week_end - datetime.timedelta(days=6)
    previous_month = (run_date.replace(day=1) - datetime.timedelta(days=1))
    return {
        'userProvinceCode': '', 'userCityCode': '', 'userOrgCode': '',
        'userCountyCode': '', 'workSect': 'EYB',
        'provinceCode': ','.join(provinces),
        'cityCode': '', 'countyCode': '', 'orgCode': '',
        'destContinentCode': ','.join(continents),
        'destCountryCode': ','.join(countries),
        'timeLimit': '10,12', 'ecommerceNo': '', 'transType': '',
        'transClass': '', 'next': '1', 'productCode': '',
        'destContinentNameShow': ','.join(continent_names),
        'destCountryNameShow': ','.join(country_names),
        'param1': '', 'param2': '', 'destOrg': '', 'workSectName': 'EYB',
        'destContinentName': continents,
        'destCountryName': countries,
        'provinceCodeName': provinces,
        'DWM': 'day', 'beginDate': start.strftime('%Y%m%d'),
        'weekbeginDate': week_start.strftime('%Y%m%d'),
        'monthbeginDate': previous_month.strftime('%Y%m'),
        'endDate': end.strftime('%Y%m%d'),
        'weekendDate': week_end.strftime('%Y%m%d'),
        'monthendDate': previous_month.strftime('%Y%m'),
        'flightNumber': '', 'newFlightNumber': '', 'senderName': '',
        'sender': '', 'acRate1': '85', 'acRate2': str(second_rate),
        'vipFlag': '', 'TJ': '0', 'timeLimitName': ['10', '12'],
        'jiankongtype': '0', 'dataSource': '', 'tcType': '1', 'isZr': '0',
    }


class _ExportFormParser(HTMLParser):
    """从 /result 返回页中提取浏览器点击“导出”时提交的表单。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.in_form = False
        self.action = None
        self.fields = {}

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == 'form' and attrs.get('id') == 'exportForm':
            self.in_form = True
            self.action = attrs.get('action')
        elif self.in_form and tag == 'input' and attrs.get('name'):
            self.fields[attrs['name']] = attrs.get('value', '')

    def handle_endtag(self, tag):
        if tag == 'form' and self.in_form:
            self.in_form = False


def _export_form(result_base64, start, end, second_rate):
    """解析本次查询结果的 exportForm，不复用 /result 查询表单。"""
    try:
        html = base64.b64decode(result_base64, validate=True).decode(
            'utf-8', errors='replace')
    except (TypeError, ValueError) as exc:
        raise DownloadResponseError('122 查询结果不是有效的 Base64 页面') from exc

    parser = _ExportFormParser()
    parser.feed(html)
    if parser.action != _EXPORT or not parser.fields:
        raise DownloadResponseError(
            '122 查询结果中未找到预期 exportForm，疑似会话失效或页面已变更')

    expected = {
        'beginDate': start.strftime('%Y%m%d'),
        'endDate': end.strftime('%Y%m%d'),
        'acRate1': '85',
        'acRate2': str(second_rate),
        'workSect': 'EYB',
        'DWM': 'day',
        'timeLimit': '10,12',
        'isAll': '1',
    }
    for key, value in expected.items():
        if parser.fields.get(key) != value:
            raise ValueError(
                '122 查询结果导出参数不符：%s=%r，预期 %r'
                % (key, parser.fields.get(key), value))
    for key in ('destOrgCode', 'tdtjfs'):
        if key not in parser.fields:
            raise ValueError('122 查询结果导出参数缺少：%s' % key)
    return parser.fields


def _download_one(path, start, end, second_rate, run_date):
    last_error = None
    form = _query_form(start, end, second_rate, run_date)
    for attempt in range(1, _MAX_RETRIES + 1):
        try:
            slog.info(f'122 下载尝试：{os.path.basename(path)} ({attempt}/{_MAX_RETRIES})')
            result = page_request('POST', _RESULT, form=form)
            export_form = _export_form(result, start, end, second_rate)
            exported = page_request('POST', _EXPORT, form=export_form)
            save_file(path, exported)
            return
        except DownloadResponseError:
            raise
        except Exception as exc:
            last_error = exc
            slog.warning(f'122 下载失败：{os.path.basename(path)} ({attempt}/{_MAX_RETRIES}): {exc}')
            if attempt < _MAX_RETRIES:
                time.sleep(_RETRY_WAIT_SECONDS)
    raise RuntimeError(f'122 下载失败（已尝试三次）：{path}') from last_error


class Gj75Handler(HandlerBase):
    default_offset_days = 7
    scene_name = '美向e邮宝每日通报'
    message_keys = ('proc_message',)

    def _download_files_complete(self, data_date):
        folder = self.scene_dir(data_date)
        return all(is_valid_download_file(os.path.join(folder, name))
                   for _, _, _, name in _expected_sources(data_date))

    def is_download_complete(self, data_date):
        """下载标记不能掩盖当日应下载源表缺失。"""
        return self._download_files_complete(self._ensure_data_date(data_date))

    def download(self, data_date=None):
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self._download_files_complete(data_date):
            slog.info(f'122 下载跳过：文件已完整存在，data_date={data_date}')
            return 'skipped'
        os.makedirs(folder, exist_ok=True)
        _web().open(SERVER_BASE + _ENTRY)
        run_date = _to_date(data_date) + datetime.timedelta(days=7)
        count = 0
        for start, end, second_rate, name in _expected_sources(data_date):
            path = os.path.join(folder, name)
            if is_valid_download_file(path):
                slog.info(f'122 下载跳过：{name}（文件已存在且有效）')
                continue
            _download_one(path, start, end, second_rate, run_date)
            count += 1
        status = 'success' if count else 'skipped'
        slog.info(f'122 下载完成：status={status} downloaded={count}')
        return status

    def _generate_report(self, folder, data_date):
        result = generate_report(folder, data_date)
        output = result['output_path']
        notice = ('源表无收寄省份，已按寄达国家/地区生成独立通报；'
                  '此文件不能替代需求书中的美向省份通报。'
                  if result['mode'] == 'country' else '')
        return {'output_path': output, 'messages': {
            'proc_message': '已生成 %s。%s' % (os.path.basename(output), notice)}}

    def _mail_attachments(self, folder, data_date):
        raw = [os.path.join(folder, name) for _, _, _, name
               in _expected_sources(data_date)]
        output = (self.process_result or {}).get('output_path')
        if not output or not os.path.isfile(output):
            candidates = [os.path.join(folder, _output_filename(data_date, mode))
                          for mode in ('province', 'country')]
            existing = [path for path in candidates if os.path.isfile(path)]
            if len(existing) > 1:
                raise ValueError('122 同一数据目录存在两种口径的结果文件，无法自动确定邮件附件')
            output = existing[0] if existing else candidates[0]
        missing = [path for path in raw + [output] if not os.path.isfile(path)]
        if missing:
            raise FileNotFoundError('122 邮件附件不完整：%s' % missing)
        return raw + [output]


_REQUIRED_FIELDS = (
    '寄达国家/地区', '业务量', '退回妥投量', '10天准时率',
    '12天准时率', '达成率85%(天)', '已投递邮件量', '国内经转中-数量',
    '国际及台港澳运输中-数量', '境外邮政转运中-数量',
)
_COPY_FIELDS = (
    '业务量', '退回妥投量', '10天准时率', '12天准时率',
    '达成率85%(天)', '已投递邮件量', '国内经转中-数量',
    '国际及台港澳运输中-数量', '境外邮政转运中-数量',
)


def _number(value, label):
    if value in ('', None, '-'):
        raise ValueError('122 源表字段 %s 缺少数值' % label)
    if isinstance(value, str):
        text = value.strip().replace(',', '')
        if text.endswith('%'):
            return float(Decimal(text[:-1]) / 100)
        return float(text)
    return float(value)


def _read_source(path, start, end, second_rate):
    if not is_valid_download_file(path):
        raise FileNotFoundError('122 源表缺失或文件格式无效：%s' % path)
    sheet = XlsReader.open_sheet(path, 0)
    if sheet.nrows < 5:
        raise ValueError('122 源表无表头或数据行：%s' % path)
    date_text = str(sheet.cell_value(2, 0))
    dates = re.findall(r'(20\d{2})年(\d{1,2})月(\d{1,2})日', date_text)
    actual = [datetime.date(*map(int, item)) for item in dates]
    if actual != [start, end]:
        raise ValueError('122 源表统计日期不符：%s，实际 %s，预期 %s～%s' % (
            path, date_text, start, end))
    headers = {str(sheet.cell_value(3, col)).strip(): col
               for col in range(sheet.ncols)
               if str(sheet.cell_value(3, col)).strip()}
    mode = 'province' if '收寄省份' in headers else 'country'
    required = set(_REQUIRED_FIELDS)
    if mode == 'province':
        required.add('收寄省份')
    required.add('达成率%s%%(天)' % second_rate)
    missing = sorted(required - set(headers))
    if missing:
        raise ValueError('122 源表缺少字段 %s：%s' % (missing, path))
    rows = {}
    summary = None
    for index in range(4, sheet.nrows):
        first = str(sheet.cell_value(index, 0)).strip()
        if first in ('', 'None'):
            continue
        record = {name: sheet.cell_value(index, col)
                  for name, col in headers.items() if name in required}
        if mode == 'country':
            record['收寄省份'] = '-'
        if first == '汇总':
            summary = record
            continue
        key = (str(record['收寄省份']).strip(),
               str(record['寄达国家/地区']).strip())
        if not key[0] or not key[1] or key in rows:
            raise ValueError('122 源表省份/寄达地为空或重复：%s，行 %s' % (
                path, index + 1))
        rows[key] = record
    if not rows or summary is None:
        raise ValueError('122 源表缺少数据行或汇总行：%s' % path)
    return rows, summary, mode


def _pair_tables(first, second, label):
    rows1, total1, mode1 = first
    rows2, total2, mode2 = second
    if mode1 != mode2:
        raise ValueError('122 %s 的 85/90 与 85/95 源表汇总维度不一致' % label)
    if rows1.keys() != rows2.keys():
        raise ValueError('122 %s 的 85/90 与 85/95 源表行键不一致' % label)
    for key in rows1:
        for field in _COPY_FIELDS:
            if _number(rows1[key][field], field) != _number(rows2[key][field], field):
                raise ValueError('122 %s 的两张源表公共字段不一致：%s %s' % (
                    label, key, field))
    for field in _COPY_FIELDS:
        if _number(total1[field], field) != _number(total2[field], field):
            raise ValueError('122 %s 的两张源表汇总字段不一致：%s' % (label, field))


def _output_filename(data_date, mode='province'):
    (start, end, _), _ = _periods(data_date)
    stem = '%s-%s' % (start.strftime('%m%d'), end.strftime('%m%d'))
    if mode == 'country':
        return stem + '国际e邮宝在途及时限达成情况_按寄达地.xlsx'
    return stem + '美向e邮宝在途及时限达成情况.xlsx'


def _fill_row(ws, row_no, record90, record95, previous90=None, previous95=None,
              summary=False):
    def number(name):
        return _number(record90[name], name)

    def integer(name):
        return int(number(name))

    values = [
        '汇总' if summary else None,
        '-' if summary else str(record90['收寄省份']).strip(),
        '-' if summary else str(record90['寄达国家/地区']).strip(),
        integer('业务量'), integer('退回妥投量'), number('10天准时率'),
        number('12天准时率'), integer('达成率85%(天)'), None,
        integer('达成率90%(天)'), None,
        int(_number(record95['达成率95%(天)'], '达成率95%(天)')), None,
        integer('已投递邮件量'), integer('国内经转中-数量'),
        integer('国际及台港澳运输中-数量'), integer('境外邮政转运中-数量'),
    ]
    if previous90 is not None and previous95 is not None:
        values[8] = values[7] - int(_number(previous90['达成率85%(天)'], '达成率85%(天)'))
        values[10] = values[9] - int(_number(previous90['达成率90%(天)'], '达成率90%(天)'))
        values[12] = values[11] - int(_number(previous95['达成率95%(天)'], '达成率95%(天)'))
    for col_no, value in enumerate(values, start=1):
        if col_no == 1 and not summary:
            continue
        ws.cell(row_no, col_no, value)
    for col_no in (6, 7):
        ws.cell(row_no, col_no).number_format = '0.00%'


def _template_path():
    """模板随包分发：``scenarios/gj_75/templates/template_GJ-75.xlsx``。"""
    path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "templates", _TEMPLATE_NAME)
    if not os.path.isfile(path):
        raise FileNotFoundError('GJ-75 模板文件缺失：期望路径 %s' % path)
    return path


def generate_report(data_folder, data_date):
    """按源表生成需求书的 17 列结果，返回输出文件路径。"""
    (start, end, stamp_curr), (prev_start, prev_end, stamp_prev) = _periods(data_date)
    curr_90_path = os.path.join(data_folder, _source_filename(stamp_curr, 90))
    curr_95_path = os.path.join(data_folder, _source_filename(stamp_curr, 95))
    current90 = _read_source(curr_90_path, start, end, 90)
    current95 = _read_source(curr_95_path, start, end, 95)
    _pair_tables(current90, current95, '当前期')
    mode = current90[2]

    previous90 = None
    previous95 = None
    if _is_month_end(data_date):
        # 只有 T−7 为月末时才下载、读取上月整月表并计算环比。
        prev_90_path = os.path.join(
            data_folder, _source_filename(stamp_prev, 90))
        prev_95_path = os.path.join(
            data_folder, _source_filename(stamp_prev, 95))
        previous90 = _read_source(prev_90_path, prev_start, prev_end, 90)
        previous95 = _read_source(prev_95_path, prev_start, prev_end, 95)
        _pair_tables(previous90, previous95, '上期')
        if previous90[2] != mode:
            raise ValueError('122 当前期与上期源表汇总维度不一致')

    current_rows, current_total, _ = current90
    current95_rows, current95_total, _ = current95
    previous_rows = previous90[0] if previous90 else {}
    previous95_rows = previous95[0] if previous95 else {}

    template = openpyxl.load_workbook(_template_path())
    ws = template.active
    if ws.max_column < 17:
        raise ValueError('122 结果模板列数不足 17 列')
    data_style = [copy(ws.cell(3, col)._style) for col in range(1, 18)]
    summary_style = [copy(ws.cell(ws.max_row, col)._style) for col in range(1, 18)]
    if ws.max_row > 2:
        ws.delete_rows(3, ws.max_row - 2)
    ordered = sorted(current_rows, key=lambda key: -_number(
        current_rows[key]['业务量'], '业务量'))
    for offset, key in enumerate(ordered, start=3):
        for col in range(1, 18):
            ws.cell(offset, col)._style = copy(data_style[col - 1])
        _fill_row(ws, offset, current_rows[key], current95_rows[key],
                  previous_rows.get(key), previous95_rows.get(key))
        ws.cell(offset, 1, offset - 2)
    summary_row = len(ordered) + 3
    for col in range(1, 18):
        ws.cell(summary_row, col)._style = copy(summary_style[col - 1])
    _fill_row(ws, summary_row, current_total, current95_total,
              previous90[1] if previous90 else None,
              previous95[1] if previous95 else None,
              summary=True)

    volume = _number(current_total['业务量'], '业务量')
    if volume <= 0:
        raise ValueError('122 当前期业务量汇总为零，无法计算已投递率/在途率')
    delivered = _number(current_total['已投递邮件量'], '已投递邮件量')
    transit = sum(_number(current_total[name], name) for name in (
        '国内经转中-数量', '国际及台港澳运输中-数量', '境外邮政转运中-数量'))
    if mode == 'country':
        ws['B2'] = '收寄省份（源表未提供）'
        ws['A1'] = '%s-%s收寄国际e邮宝（按寄达地汇总）' % (
            start.strftime('%m%d'), end.strftime('%m%d'))
    else:
        ws['A1'] = '%s-%s收寄美向e邮宝' % (
            start.strftime('%m%d'), end.strftime('%m%d'))
    ws['F1'] = ('已投递（%s%%）\n（达成率：按投递天数升序排序，以投递量乘以对应百分位'
                '所得的位次对应的天数计算）') % (int(delivered) * 100 // int(volume))
    ws['O1'] = '在途（%s%%）' % (int(transit) * 100 // int(volume))
    ws.conditional_formatting._cf_rules.clear()
    if previous90 and previous95:
        for col in ('I', 'K', 'M'):
            span = '%s3:%s%d' % (col, col, summary_row)
            ws.conditional_formatting.add(span, CellIsRule(
                operator='greaterThan', formula=['0'], font=Font(color='930005')))
            ws.conditional_formatting.add(span, CellIsRule(
                operator='lessThan', formula=['0'], font=Font(color='008000')))
    ws.conditional_formatting.add('P3:P%d' % (summary_row - 1), CellIsRule(
        operator='greaterThan', formula=['1000'], font=Font(color='FF0000')))
    output = os.path.join(data_folder, _output_filename(data_date, mode))
    template.save(output)
    return {'output_path': output, 'mode': mode}
