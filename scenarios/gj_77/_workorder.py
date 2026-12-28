# -*- coding: utf-8 -*-
"""GJ-77 境外时限与断更监控（原 task 124 / 登记册 77-GJ）。

配置读取离线 HTML 工具导出的 config.json。按配置查询两个页面，各自从查询结果
HTML 的导出表单读取服务器生成的隐藏字段，再提交导出接口下载原始报表。
下载完成后解析提取时限（标准达成率、环比、同比）与断更（合计在途量、方案1、方案2）
核心监控指标，与配置阈值逐一比对，当时限异常时自动补充导出分环节明细表，并生成标准预警消息。

配置路径：构造参数 config_path → {基础路径}/GJ-77/config.json → 旧目录 {基础路径}/124/config.json。
没有外部文件时使用内置配置。
"""

import base64
import binascii
import csv
import datetime
import json
import os
import re
import time
import zipfile
from html.parser import HTMLParser
from urllib.parse import urlsplit

import openpyxl

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError, SERVER_BASE, is_valid_download_file, page_request,
    save_file,
)
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
from sudi_rpa.scenarios.gj_77._const import DEMAND, LEGACY_TASK_ID


def _web():
    from packages.webdriver import webClient
    return webClient


_TIME_ENTRY = '/report-intl-web/a/reportIntl/exportlegthreesx/list'
_TIME_RESULT = '/report-intl-web/a/reportIntl/exportlegthreesx/result'
_TIME_EXPORT = '/report-intl-web/a/reportIntl/exportlegthreesx/exportSum'
_INTERRUPT_ENTRY = '/report-intl-web/a/reportIntl/interrupt/interruptInfo'
_INTERRUPT_SCHEME = '/report-intl-web/a/reportIntl/interrupt/selectScheme'
_INTERRUPT_RESULT = '/report-intl-web/a/reportIntl/interrupt/getInterruptInfoList'
_INTERRUPT_EXPORT = '/report-intl-web/a/reportIntl/interrupt/exportSum'
_MAX_RETRIES = 3
_RETRY_WAIT_SECONDS = 1

_CONTINENT_CODES = {
    '重点12国': 'ZD12',
    '欧洲14国': 'OZ14',
    '亚洲': 'ASIA',
    '欧洲': 'EUROPE',
    '美洲': 'AMERICA',
    '大洋洲': 'OCEANIA',
    '非洲': 'AFRICA',
    '南极洲': 'ANTARCTICA',
    '卡哈拉': 'KHL',
}

# HTML 配置工具只导出国家中文名称；平台表单使用 ISO 两位代码。
# 名称取自工具 DEFAULT_DICT.countryMap，未知/自定义名称会明确报错，不猜测代码。
_COUNTRY_CODES = {
    '巴西': 'BR', '美国': 'US', '俄罗斯': 'RU', '英国': 'GB', '日本': 'JP',
    '澳大利亚': 'AU', '德国': 'DE', '加拿大': 'CA', '法国': 'FR', '西班牙': 'ES',
    '韩国': 'KR', '意大利': 'IT', '荷兰': 'NL', '波兰': 'PL', '瑞典': 'SE',
    '瑞士': 'CH', '比利时': 'BE', '爱尔兰': 'IE', '葡萄牙': 'PT', '奥地利': 'AT',
    '希腊': 'GR', '挪威': 'NO', '芬兰': 'FI', '丹麦': 'DK', '捷克': 'CZ',
    '匈牙利': 'HU', '新加坡': 'SG', '泰国': 'TH', '马来西亚': 'MY', '越南': 'VN',
    '印度尼西亚': 'ID', '菲律宾': 'PH', '阿联酋': 'AE', '沙特阿拉伯': 'SA',
    '以色列': 'IL', '哈萨克斯坦': 'KZ', '蒙古': 'MN', '蒙古国': 'MN',
    '巴基斯坦': 'PK', '印度': 'IN', '新西兰': 'NZ', '南非': 'ZA', '埃及': 'EG',
    '尼日利亚': 'NG', '肯尼亚': 'KE', '摩洛哥': 'MA', '加纳': 'GH', '中国': 'CN',
    '中国香港': 'HK', '中国香港（中国特别行政区）': 'HK',
}


class _FormParser(HTMLParser):
    """从查询结果 HTML 中取指定导出 form 的 action 和表单字段。"""

    def __init__(self, form_id):
        super().__init__(convert_charrefs=True)
        self.form_id = form_id
        self.in_form = False
        self.action = None
        self.fields = {}

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == 'form' and attrs.get('id') == self.form_id:
            self.in_form = True
            self.action = attrs.get('action')
            return
        if not self.in_form or tag != 'input' or not attrs.get('name'):
            return
        if attrs.get('type', '').lower() in ('submit', 'button', 'reset', 'image'):
            return
        name, value = attrs['name'], attrs.get('value', '')
        if name not in self.fields:
            self.fields[name] = value
        elif isinstance(self.fields[name], list):
            self.fields[name].append(value)
        else:
            self.fields[name] = [self.fields[name], value]

    def handle_endtag(self, tag):
        if tag == 'form' and self.in_form:
            self.in_form = False


def _decode_page(content, label):
    try:
        return base64.b64decode(content, validate=True).decode('utf-8', errors='replace')
    except (binascii.Error, TypeError, ValueError) as exc:
        raise DownloadResponseError('%s 响应不是有效的 Base64 页面' % label) from exc


def _export_form(result_base64, form_id, expected_action, label):
    parser = _FormParser(form_id)
    parser.feed(_decode_page(result_base64, label))
    actual_action = urlsplit(parser.action or '').path
    if actual_action != expected_action or not parser.fields:
        raise DownloadResponseError(
            '%s 查询结果中未找到预期导出表单 %s（页面/会话可能已变化）'
            % (label, form_id))
    return parser.fields


def _required_list(section, key, label):
    if not isinstance(section, dict):
        raise ValueError('GJ-77 配置项 %s 必须是对象' % label)
    value = section.get(key)
    if not isinstance(value, list) or not value or any(
            not isinstance(item, str) or not item.strip() for item in value):
        raise ValueError('GJ-77 配置项 %s.%s 必须是非空字符串数组' % (label, key))
    return list(dict.fromkeys(item.strip() for item in value))


def _extract_timeliness_thresholds(settings):
    th1 = settings.get('th1')
    th2 = settings.get('th2')
    th3 = settings.get('th3')
    if th1 is None and isinstance(settings.get('thresholds'), dict):
        th_dict = settings['thresholds']
        th1 = th_dict.get('standard_rate', th_dict.get('standardRate'))
        th2 = th_dict.get('mom_rate', th_dict.get('momRate'))
        th3 = th_dict.get('yoy_rate', th_dict.get('yoyRate'))

    def _to_float(v):
        if v is None or v == '':
            return None
        try:
            return float(v)
        except (ValueError, TypeError):
            return None

    return {
        'th1': _to_float(th1),
        'th2': _to_float(th2),
        'th3': _to_float(th3),
    }


def _extract_interrupt_thresholds(settings):
    th1 = settings.get('th1')
    th2 = settings.get('th2')
    th3 = settings.get('th3')
    if th1 is None and isinstance(settings.get('thresholds'), dict):
        th_dict = settings['thresholds']
        th1 = th_dict.get('total_on_route', th_dict.get('totalOnRoute'))
        th2 = th_dict.get('scheme1_on_route', th_dict.get('scheme1OnRoute'))
        th3 = th_dict.get('scheme2_on_route', th_dict.get('scheme2OnRoute'))

    def _to_float(v):
        if v is None or v == '':
            return None
        try:
            return float(v)
        except (ValueError, TypeError):
            return None

    return {
        'th1': _to_float(th1),
        'th2': _to_float(th2),
        'th3': _to_float(th3),
    }


def _extract_notifiers(settings):
    notifiers = settings.get('notifiers') or []
    names = []
    for n in notifiers:
        if isinstance(n, dict):
            name = n.get('name') or ''
            phone = n.get('phone') or ''
            if name and phone:
                names.append('%s(%s)' % (name.strip(), phone.strip()))
            elif name:
                names.append(name.strip())
            elif phone:
                names.append(phone.strip())
        elif isinstance(n, str) and n.strip():
            names.append(n.strip())
    return names


def _config_codes(config):
    """把 HTML 导出的名称值映射成平台接口的代码，并验证配置引用完整。"""
    try:
        if 'configuration' in config:
            configuration = config['configuration']
            timeliness = configuration.get('timeliness', {})
            interrupt = configuration.get('interrupt', {})
        elif 'leg3_timeliness' in config:
            configuration = config
            timeliness = config.get('leg3_timeliness', {})
            interrupt = config.get('leg3_interrupt', {})
        else:
            raise KeyError('configuration / leg3_timeliness')

        dictionaries = config['dictionaries']
        product_mapping = config.get('productCodeMapping') or config.get('product_code_mapping', {})
    except (KeyError, TypeError) as exc:
        raise ValueError(
            'GJ-77 配置结构不完整：需要 configuration、dictionaries、productCodeMapping') from exc

    if not all(isinstance(value, dict) for value in (
            configuration, dictionaries, product_mapping, timeliness, interrupt)):
        raise ValueError('GJ-77 配置 configuration/dictionaries/productCodeMapping 类型错误')

    for key in ('continents', 'workSects', 'schemes'):
        if key not in dictionaries:
            # 兼容下划线命名 work_sects
            alt_key = 'work_sects' if key == 'workSects' else key
            if alt_key not in dictionaries:
                raise ValueError('GJ-77 配置缺少 dictionaries.%s' % key)

    def map_section(section, label):
        continents = _required_list(section, 'continents', label)
        countries = _required_list(section, 'countries', label)
        work_sects = _required_list(section, 'workSects' if 'workSects' in section else 'work_sects', label)
        products_raw = section.get('products') or []
        if isinstance(products_raw, str):
            products_raw = [products_raw] if products_raw.strip() else []
        products = list(dict.fromkeys(p.strip() for p in products_raw if isinstance(p, str) and p.strip()))

        # 清洗大洲/路向/业务种类前缀（如 'AMERICA_美洲' → '美洲'）
        def clean_val(v):
            return v.split('_', 1)[1] if '_' in v else v

        continent_names = [clean_val(c) for c in continents]
        country_names = [clean_val(c) for c in countries]
        work_sect_names = [clean_val(w) for w in work_sects]

        continent_codes = []
        for name in continent_names:
            if name not in _CONTINENT_CODES:
                raise ValueError('GJ-77 配置包含无法映射的大洲：%s' % name)
            continent_codes.append(_CONTINENT_CODES[name])

        country_codes = []
        for name in country_names:
            if name not in _COUNTRY_CODES:
                raise ValueError('GJ-77 配置国家暂不支持代码映射：%s' % name)
            country_codes.append(_COUNTRY_CODES[name])

        work_codes = []
        for w in work_sects:
            if '_' in w:
                code = w.split('_', 1)[0]
                work_codes.append(code)
            else:
                # 查表反推
                matched = False
                for p_key in (dictionaries.get('productMap') or dictionaries.get('product_map') or {}):
                    if '_' in p_key and p_key.split('_', 1)[1] == w:
                        work_codes.append(p_key.split('_', 1)[0])
                        matched = True
                        break
                if not matched:
                    # 兼容简称
                    short_map = {'EMS': 'EMS', 'e邮宝': 'EYB', '国际包裹': 'PCL', '国际小包': 'UR'}
                    work_codes.append(short_map.get(w, 'EMS'))

        product_codes = []
        for product in products:
            code = product_mapping.get(product)
            if isinstance(code, str) and code.strip():
                product_codes.append(code.strip())
            elif product not in ('EMS', 'e邮宝', '国际EMS', '国际包裹', '国际小包'):
                raise ValueError('GJ-77 配置产品缺少 productCodeMapping：%s' % product)

        return {
            'continent_names': continent_names,
            'country_names': country_names,
            'work_sect_names': work_sect_names,
            'product_names': products,
            'continent_codes': continent_codes,
            'country_codes': country_codes,
            'work_sect_codes': work_codes,
            'product_codes': product_codes,
        }

    time_codes = map_section(timeliness, 'timeliness')
    interrupt_codes = map_section(interrupt, 'interrupt')

    scheme = interrupt.get('scheme')
    if not isinstance(scheme, str) or not scheme.strip():
        raise ValueError('GJ-77 配置项 interrupt.scheme 必须是非空字符串')

    try:
        start_days = int(interrupt.get('startDays') or interrupt.get('start_days') or 7)
        end_days = int(interrupt.get('endDays') or interrupt.get('end_days') or 1)
    except (KeyError, TypeError, ValueError) as exc:
        raise ValueError('GJ-77 配置 startDays/endDays 必须为正整数') from exc
    if start_days < 1 or end_days < 1 or end_days > start_days:
        raise ValueError('GJ-77 配置断更日期天数非法：须满足 startDays >= endDays >= 1')

    _SHORT_WORK_MAP = {
        'EMS': 'EMS',
        '国际EMS': 'EMS',
        'e邮宝': 'EYB',
        '国际包裹': 'PCL',
        '国际小包': 'UR',
    }

    def _to_clean_float(v):
        if v is None or v == '' or str(v).strip() in ('空', 'None', '-'):
            return None
        try:
            return float(v)
        except (ValueError, TypeError):
            return None

    enriched_time_rules = []
    for r in (timeliness.get('rules') or []):
        cont = (r.get('continent') or '').split('_')[-1].strip()
        country = (r.get('country') or '').split('_')[-1].strip()
        prod = (r.get('product') or '').strip()
        cont_code = _CONTINENT_CODES.get(cont, 'EUROPE')
        country_code = _COUNTRY_CODES.get(country, country)
        work_code = _SHORT_WORK_MAP.get(prod, 'EMS')
        prod_code = product_mapping.get(prod, '')

        th1 = r.get('th1_standard_rate', r.get('th1'))
        th2 = r.get('th2_mom_rate', r.get('th2'))
        th3 = r.get('th3_yoy_rate', r.get('th3'))

        tag = '%s_%s' % (country_code, prod or work_code)
        enriched_time_rules.append({
            'continent': cont,
            'continent_code': cont_code,
            'country': country,
            'country_code': country_code,
            'product': prod,
            'work_sect_code': work_code,
            'product_code': prod_code,
            'tag': tag,
            'name': '%s - %s' % (country, prod or work_code),
            'thresholds': {
                'th1': _to_clean_float(th1),
                'th2': _to_clean_float(th2),
                'th3': _to_clean_float(th3),
            },
            'notifiers': _extract_notifiers(r) or _extract_notifiers(timeliness),
            'raw': r,
        })

    enriched_inter_rules = []
    for r in (interrupt.get('rules') or []):
        cont = (r.get('continent') or '').split('_')[-1].strip()
        country = (r.get('country') or '').split('_')[-1].strip()
        work = (r.get('work_sect') or r.get('workSect') or '').strip()
        prod = (r.get('product') or '').strip()
        cont_code = _CONTINENT_CODES.get(cont, 'AMERICA')
        country_code = _COUNTRY_CODES.get(country, country)
        work_code = _SHORT_WORK_MAP.get(work, work or 'EMS')
        prod_code = product_mapping.get(prod, '')

        rule_scheme = r.get('scheme') or scheme
        try:
            start_d = int(r.get('start_days') or r.get('startDays') or start_days)
            end_d = int(r.get('end_days') or r.get('endDays') or end_days)
        except (ValueError, TypeError):
            start_d, end_d = start_days, end_days

        th1 = r.get('th1_total_on_route', r.get('th1'))
        th2 = r.get('th2_scheme1_on_route', r.get('th2'))
        th3 = r.get('th3_scheme2_on_route', r.get('th3'))

        tag = '%s_%s' % (country_code, work or prod or work_code)
        enriched_inter_rules.append({
            'continent': cont,
            'continent_code': cont_code,
            'country': country,
            'country_code': country_code,
            'work_sect': work,
            'work_sect_code': work_code,
            'product': prod,
            'product_code': prod_code,
            'scheme': rule_scheme,
            'start_days': start_d,
            'end_days': end_d,
            'tag': tag,
            'name': '%s - %s' % (country, work or prod or work_code),
            'thresholds': {
                'th1': _to_clean_float(th1),
                'th2': _to_clean_float(th2),
                'th3': _to_clean_float(th3),
            },
            'notifiers': _extract_notifiers(r) or _extract_notifiers(interrupt),
            'raw': r,
        })

    time_codes.update({
        'settings': timeliness,
        'thresholds': _extract_timeliness_thresholds(timeliness),
        'notifiers': _extract_notifiers(timeliness),
        'rules': timeliness.get('rules') or [],
        'enriched_rules': enriched_time_rules,
    })
    interrupt_codes.update({
        'settings': interrupt,
        'scheme': scheme,
        'start_days': start_days,
        'end_days': end_days,
        'thresholds': _extract_interrupt_thresholds(interrupt),
        'notifiers': _extract_notifiers(interrupt),
        'rules': interrupt.get('rules') or [],
        'enriched_rules': enriched_inter_rules,
    })
    return time_codes, interrupt_codes


def _scheme_id(response_base64, scheme_name):
    try:
        response = json.loads(_decode_page(response_base64, '断更方案查询'))
    except (TypeError, ValueError) as exc:
        raise DownloadResponseError('断更方案接口未返回有效 JSON') from exc
    if response.get('status') not in (0, '0') or not isinstance(response.get('items'), list):
        raise DownloadResponseError('断更方案接口返回结构异常')
    for item in response['items']:
        if item.get('schemeName') == scheme_name:
            return str(item['interruptId'])
    raise ValueError('平台断更方案列表中找不到配置方案：%s' % scheme_name)


def _timeliness_query_form(data_date, run_date, codes, zs_jsp='H'):
    data_day = _to_date(data_date)
    previous_month = (run_date.replace(day=1) - datetime.timedelta(days=1)).strftime('%Y%m')
    # 取执行日之前最近一个完整自然周；对应录制中 2026-09-24 → 09-14 至 09-20。
    week_end = run_date - datetime.timedelta(days=run_date.weekday() + 1)
    week_start = week_end - datetime.timedelta(days=6)
    continents = codes['continent_codes']
    countries = codes['country_codes']
    work_sects = codes['work_sect_codes']
    products = codes['product_codes']
    return {
        'workSect': ','.join(work_sects),
        'destContinentCode': ','.join(continents),
        'destCountryCode': ','.join(countries),
        'productCode': ','.join(products),
        'ecommerceNo': '',
        'destOrgCode': '',
        'typeStr': '1',
        'tjType': '0',
        'destContinentName': continents,
        'destCountryName': countries,
        'DWM': 'week',
        'beginDate': data_day.strftime('%Y%m%d'),
        'weekbeginDate': week_start.strftime('%Y%m%d'),
        'monthbeginDate': previous_month,
        'yearbeginDate': str(run_date.year - 1),
        'endDate': data_day.strftime('%Y%m%d'),
        'weekendDate': week_end.strftime('%Y%m%d'),
        'monthendDate': previous_month,
        'yearendDate': str(run_date.year - 1),
        'duiBiao': 'yanwen',
        'workSectName': work_sects,
        'product': products,
        'zsType': '1',
        'zsJsp': zs_jsp,
    }


def _interrupt_query_form(run_date, codes, interrupt_id):
    start = run_date - datetime.timedelta(days=codes['start_days'])
    end = run_date - datetime.timedelta(days=codes['end_days'])
    continents = codes['continent_codes']
    countries = codes['country_codes']
    work_sects = codes['work_sect_codes']
    products = codes['product_codes']
    return {
        'ecommerceNo': '',
        'workSectCode': ','.join(work_sects),
        'destCountryCode': ','.join(countries),
        'productCode': ','.join(products),
        'destContinentCode': ','.join(continents),
        'dimension': '2',
        'destContinentName': continents,
        'destCountryName': countries,
        'beginTime': start.strftime('%Y%m%d'),
        'endTime': end.strftime('%Y%m%d'),
        'workSectName': work_sects,
        'product': products,
        'senderName': '',
        'sender': '',
        'interruptId': interrupt_id,
    }


def _timeliness_query_form_for_rule(data_date, run_date, rule, zs_jsp='H'):
    data_day = _to_date(data_date)
    previous_month = (run_date.replace(day=1) - datetime.timedelta(days=1)).strftime('%Y%m')
    week_end = run_date - datetime.timedelta(days=run_date.weekday() + 1)
    week_start = week_end - datetime.timedelta(days=6)
    cont_code = rule['continent_code']
    country_code = rule['country_code']
    work_code = rule['work_sect_code']
    prod_code = rule.get('product_code', '')
    return {
        'workSect': work_code,
        'destContinentCode': cont_code,
        'destCountryCode': country_code,
        'productCode': prod_code,
        'ecommerceNo': '',
        'destOrgCode': '',
        'typeStr': '1',
        'tjType': '0',
        'destContinentName': cont_code,
        'destCountryName': country_code,
        'DWM': 'week',
        'beginDate': data_day.strftime('%Y%m%d'),
        'weekbeginDate': week_start.strftime('%Y%m%d'),
        'monthbeginDate': previous_month,
        'yearbeginDate': str(run_date.year - 1),
        'endDate': data_day.strftime('%Y%m%d'),
        'weekendDate': week_end.strftime('%Y%m%d'),
        'monthendDate': previous_month,
        'yearendDate': str(run_date.year - 1),
        'duiBiao': 'yanwen',
        'workSectName': work_code,
        'product': prod_code,
        'zsType': '1',
        'zsJsp': zs_jsp,
    }


def _interrupt_query_form_for_rule(run_date, rule, interrupt_id):
    start = run_date - datetime.timedelta(days=rule['start_days'])
    end = run_date - datetime.timedelta(days=rule['end_days'])
    cont_code = rule['continent_code']
    country_code = rule['country_code']
    work_code = rule['work_sect_code']
    prod_code = rule.get('product_code', '')
    return {
        'ecommerceNo': '',
        'workSectCode': work_code,
        'destCountryCode': country_code,
        'productCode': prod_code,
        'destContinentCode': cont_code,
        'dimension': '2',
        'destContinentName': cont_code,
        'destCountryName': country_code,
        'beginTime': start.strftime('%Y%m%d'),
        'endTime': end.strftime('%Y%m%d'),
        'workSectName': work_code,
        'product': prod_code,
        'senderName': '',
        'sender': '',
        'interruptId': interrupt_id,
    }


def _download_export(result_path, query_path, export_path, query_form,
                     form_id, label, save_html_path=None):
    last_error = None
    for attempt in range(1, _MAX_RETRIES + 1):
        try:
            slog.info('GJ-77 %s 查询/导出尝试 %d/%d', label, attempt, _MAX_RETRIES)
            result = page_request('POST', query_path, form=query_form)
            if save_html_path:
                try:
                    decoded = _decode_page(result, label)
                    parent = os.path.dirname(save_html_path)
                    if parent:
                        os.makedirs(parent, exist_ok=True)
                    with open(save_html_path, 'w', encoding='utf-8') as stream:
                        stream.write(decoded)
                except Exception as ex:
                    slog.warning('GJ-77 保存查询页面快照失败：%s', ex)
            export_form = _export_form(result, form_id, export_path, label)
            exported = page_request('POST', export_path, form=export_form)
            save_file(result_path, exported)
            return result
        except DownloadResponseError:
            raise
        except Exception as exc:
            last_error = exc
            slog.warning('GJ-77 %s 下载失败（%d/%d）：%s',
                           label, attempt, _MAX_RETRIES, exc)
            if attempt < _MAX_RETRIES:
                time.sleep(_RETRY_WAIT_SECONDS)
    raise RuntimeError('GJ-77 %s 下载失败（已尝试三次）：%s' % (label, result_path)) from last_error


def evaluate_timeliness(time_xlsx_path, time_codes):
    """解析出口leg3时限统计.xlsx，提取汇总指标并与阈值对比生成预警文字。"""
    wb = openpyxl.load_workbook(time_xlsx_path, data_only=True)
    ws = wb.active

    date_range = ''
    for r in list(ws.iter_rows(values_only=True))[:5]:
        text = ' '.join(str(c) for c in r if c is not None)
        m = re.search(r'(\d{4}年\d{2}月\d{2}日\s*至\s*\d{4}年\d{2}月\d{2}日)', text)
        if m:
            date_range = m.group(1)
            break

    header_map = {}
    summary_row = None
    for r in ws.iter_rows(values_only=True):
        r_vals = [str(c).strip() if c is not None else '' for c in r]
        if any('标准达成率' in c for c in r_vals):
            for idx, c in enumerate(r_vals):
                if '标准达成率' in c:
                    header_map['standard_rate'] = idx
                elif '达成率环比' in c:
                    header_map['mom_rate'] = idx
                elif '达成率同比' in c:
                    header_map['yoy_rate'] = idx
        elif r_vals and r_vals[0] == '汇总':
            summary_row = r_vals
            break

    def parse_percent(s):
        if not s or s == '-':
            return None, '-'
        clean = s.replace('%', '').strip()
        try:
            return float(clean), s if '%' in s else ('%s%%' % clean)
        except ValueError:
            return None, s

    std_val, std_str = (None, '-')
    mom_val, mom_str = (None, '-')
    yoy_val, yoy_str = (None, '-')

    if summary_row and header_map:
        if 'standard_rate' in header_map:
            std_val, std_str = parse_percent(summary_row[header_map['standard_rate']])
        if 'mom_rate' in header_map:
            mom_val, mom_str = parse_percent(summary_row[header_map['mom_rate']])
        if 'yoy_rate' in header_map:
            yoy_val, yoy_str = parse_percent(summary_row[header_map['yoy_rate']])

    th = time_codes.get('thresholds', {})
    th1 = th.get('th1')
    th2 = th.get('th2')
    th3 = th.get('th3')

    violations = []
    if th1 is not None and std_val is not None and std_val <= th1:
        violations.append('标准达成率')
    if th2 is not None and mom_val is not None and mom_val <= th2:
        violations.append('达成率环比')
    if th3 is not None and yoy_val is not None and yoy_val <= th3:
        violations.append('达成率同比')

    is_abnormal = bool(violations)

    route_text = '、'.join(time_codes.get('country_names', [])) + '路向' if time_codes.get('country_names') else ''
    prod_text = '、'.join(time_codes.get('product_names', [])) + '产品' if time_codes.get('product_names') else ''

    prefix_parts = [p for p in [route_text, prod_text] if p]
    target_desc = '，'.join(prefix_parts)
    if target_desc:
        target_desc = '，' + target_desc

    period_desc = ('%s期间' % date_range) if date_range else '本统计周期间'

    if is_abnormal:
        violated_text = '、'.join(violations)
        msg = ('出口leg3时限预警：%s%s，标准达成率为%s，达成率环比为%s，达成率同比为%s，'
               '其中%s已低于阈值预警，请检查分环节报表查找具体原因。'
               % (period_desc, target_desc, std_str, mom_str, yoy_str, violated_text))
    else:
        msg = ('出口leg3时限预警：%s%s，标准达成率为%s，达成率环比为%s，达成率同比为%s，'
               '本周各项指标均达标，一切正常。'
               % (period_desc, target_desc, std_str, mom_str, yoy_str))

    notifiers = time_codes.get('notifiers', [])
    if is_abnormal and notifiers:
        msg += '\n通知人员：' + ' '.join('@%s' % n for n in notifiers)

    return {
        'is_abnormal': is_abnormal,
        'standard_rate': std_val,
        'standard_rate_str': std_str,
        'mom_rate': mom_val,
        'mom_rate_str': mom_str,
        'yoy_rate': yoy_val,
        'yoy_rate_str': yoy_str,
        'date_range': date_range,
        'violated_items': violations,
        'message': msg,
    }


def evaluate_interrupt(html_content_or_path, interrupt_codes):
    """解析境外信息断更情况统计表（HTML），提取最后一行合计、倒数第3行方案1、倒数第5行方案2指标并对比阈值。"""
    if isinstance(html_content_or_path, str) and html_content_or_path.startswith('<'):
        html = html_content_or_path
    elif os.path.isfile(html_content_or_path):
        with open(html_content_or_path, 'r', encoding='utf-8', errors='ignore') as f:
            html = f.read()
    else:
        html = ''

    rows = re.findall(r'<tr[^>]*>([\s\S]*?)</tr>', html)
    data_rows = []
    for r in rows:
        tds = re.findall(r'<t[dh][^>]*>([\s\S]*?)</t[dh]>', r)
        cleaned = [re.sub(r'<[^>]+>', '', td).strip() for td in tds]
        if cleaned and any(cleaned):
            data_rows.append(cleaned)

    def parse_percent(s):
        if not s or s == '-':
            return None, '-'
        clean = s.replace('%', '').strip()
        try:
            return float(clean), s if '%' in s else ('%s%%' % clean)
        except ValueError:
            return None, s

    total_val, total_str = (None, '-')
    sch1_val, sch1_str = (None, '-')
    sch2_val, sch2_str = (None, '-')
    sch1_label = '方案1在途量'
    sch2_label = '方案2在途量'

    if len(data_rows) >= 6:
        last_pct_idx = -1
        while abs(last_pct_idx) <= len(data_rows) and data_rows[last_pct_idx][0] != '%':
            last_pct_idx -= 1

        if abs(last_pct_idx) <= len(data_rows):
            tot_row = data_rows[last_pct_idx]
            if len(tot_row) > 2:
                total_val, total_str = parse_percent(tot_row[2])

            sch1_pct_idx = last_pct_idx - 2
            sch1_name_idx = last_pct_idx - 3
            if abs(sch1_name_idx) <= len(data_rows):
                raw_name = data_rows[sch1_name_idx][0]
                m = re.match(r'^([\d\-–]+天(?:及以内|内|以上))', raw_name)
                sch1_label = m.group(1) if m else (re.split(r'[a-zA-Z]', raw_name)[0].strip() or '方案1')
                if len(data_rows[sch1_pct_idx]) > 2:
                    sch1_val, sch1_str = parse_percent(data_rows[sch1_pct_idx][2])

            sch2_pct_idx = last_pct_idx - 4
            sch2_name_idx = last_pct_idx - 5
            if abs(sch2_name_idx) <= len(data_rows):
                raw_name = data_rows[sch2_name_idx][0]
                m = re.match(r'^([\d\-–]+天(?:及以内|内|以上))', raw_name)
                sch2_label = m.group(1) if m else (re.split(r'[a-zA-Z]', raw_name)[0].strip() or '方案2')
                if len(data_rows[sch2_pct_idx]) > 2:
                    sch2_val, sch2_str = parse_percent(data_rows[sch2_pct_idx][2])

    th = interrupt_codes.get('thresholds', {})
    th1 = th.get('th1')
    th2 = th.get('th2')
    th3 = th.get('th3')

    violations = []
    if th1 is not None and total_val is not None and total_val >= th1:
        violations.append('合计在途量(%.2f%% >= 阈值%.2f%%)' % (total_val, th1))
    if th2 is not None and sch1_val is not None and sch1_val >= th2:
        violations.append('%s在途量(%.2f%% >= 阈值%.2f%%)' % (sch1_label, sch1_val, th2))
    if th3 is not None and sch2_val is not None and sch2_val >= th3:
        violations.append('%s在途量(%.2f%% >= 阈值%.2f%%)' % (sch2_label, sch2_val, th3))

    is_abnormal = bool(violations)

    route_text = '、'.join(interrupt_codes.get('country_names', [])) + '路向' if interrupt_codes.get('country_names') else ''
    prod_text = '、'.join(interrupt_codes.get('product_names', [])) + '产品' if interrupt_codes.get('product_names') else ''

    prefix_parts = [p for p in [route_text, prod_text] if p]
    target_desc = '，'.join(prefix_parts)
    if target_desc:
        target_desc = '，' + target_desc

    period_desc = interrupt_codes.get('period_desc', '监控期间')

    if is_abnormal:
        violated_text = '、'.join(violations)
        msg = ('境外信息断更异常预警：%s%s，合计断更在途量为%s，%s断更在途量为%s，%s断更在途量为%s，'
               '其中%s已达到或超过阈值预警，请检查境外断更报表查找具体原因。'
               % (period_desc, target_desc, total_str, sch1_label, sch1_str, sch2_label, sch2_str, violated_text))
    else:
        msg = ('境外信息断更异常预警：%s%s，合计断更在途量为%s，%s断更在途量为%s，%s断更在途量为%s，'
               '本周各项指标均达标，一切正常。'
               % (period_desc, target_desc, total_str, sch1_label, sch1_str, sch2_label, sch2_str))

    notifiers = interrupt_codes.get('notifiers', [])
    if is_abnormal and notifiers:
        msg += '\n通知人员：' + ' '.join('@%s' % n for n in notifiers)

    return {
        'is_abnormal': is_abnormal,
        'total_on_route': total_val,
        'total_on_route_str': total_str,
        'scheme1_on_route': sch1_val,
        'scheme1_on_route_str': sch1_str,
        'scheme1_label': sch1_label,
        'scheme2_on_route': sch2_val,
        'scheme2_on_route_str': sch2_str,
        'scheme2_label': sch2_label,
        'violated_items': violations,
        'message': msg,
    }


def evaluate_timeliness_rule(time_xlsx_path, rule):
    """解析单个时限规则对应的 Excel 报表，提取汇总行指标并与该规则的特定阈值比对。"""
    wb = openpyxl.load_workbook(time_xlsx_path, data_only=True)
    ws = wb.active

    date_range = ''
    for r in list(ws.iter_rows(values_only=True))[:5]:
        text = ' '.join(str(c) for c in r if c is not None)
        m = re.search(r'(\d{4}年\d{2}月\d{2}日\s*至\s*\d{4}年\d{2}月\d{2}日)', text)
        if m:
            date_range = m.group(1)
            break

    header_map = {}
    summary_row = None
    for r in ws.iter_rows(values_only=True):
        r_vals = [str(c).strip() if c is not None else '' for c in r]
        if any('标准达成率' in c for c in r_vals):
            for idx, c in enumerate(r_vals):
                if '标准达成率' in c:
                    header_map['standard_rate'] = idx
                elif '达成率环比' in c:
                    header_map['mom_rate'] = idx
                elif '达成率同比' in c:
                    header_map['yoy_rate'] = idx
        elif r_vals and r_vals[0] == '汇总':
            summary_row = r_vals
            break

    def parse_percent(s):
        if not s or s == '-':
            return None, '-'
        clean = s.replace('%', '').strip()
        try:
            return float(clean), s if '%' in s else ('%s%%' % clean)
        except ValueError:
            return None, s

    std_val, std_str = (None, '-')
    mom_val, mom_str = (None, '-')
    yoy_val, yoy_str = (None, '-')

    if summary_row and header_map:
        if 'standard_rate' in header_map:
            std_val, std_str = parse_percent(summary_row[header_map['standard_rate']])
        if 'mom_rate' in header_map:
            mom_val, mom_str = parse_percent(summary_row[header_map['mom_rate']])
        if 'yoy_rate' in header_map:
            yoy_val, yoy_str = parse_percent(summary_row[header_map['yoy_rate']])

    th = rule.get('thresholds', {})
    th1 = th.get('th1')
    th2 = th.get('th2')
    th3 = th.get('th3')

    violations = []
    if th1 is not None and std_val is not None and std_val <= th1:
        violations.append('标准达成率(%.2f%% <= 阈值%.2f%%)' % (std_val, th1))
    if th2 is not None and mom_val is not None and mom_val <= th2:
        violations.append('达成率环比(%.2f%% <= 阈值%.2f%%)' % (mom_val, th2))
    if th3 is not None and yoy_val is not None and yoy_val <= th3:
        violations.append('达成率同比(%.2f%% <= 阈值%.2f%%)' % (yoy_val, th3))

    is_abnormal = bool(violations)
    rule_name = rule.get('name') or ('%s - %s' % (rule.get('country'), rule.get('product')))
    period_desc = ('%s期间' % date_range) if date_range else '本统计周期间'

    if is_abnormal:
        violated_text = '、'.join(violations)
        msg = ('出口leg3时限预警：%s，%s，标准达成率为%s，达成率环比为%s，达成率同比为%s，'
               '其中%s已低于阈值预警，请检查分环节报表查找具体原因。'
               % (period_desc, rule_name, std_str, mom_str, yoy_str, violated_text))
    else:
        msg = ('出口leg3时限预警：%s，%s，标准达成率为%s，达成率环比为%s，达成率同比为%s，'
               '本周各项指标均达标，一切正常。'
               % (period_desc, rule_name, std_str, mom_str, yoy_str))

    notifiers = rule.get('notifiers', [])
    if is_abnormal and notifiers:
        msg += '\n通知人员：' + ' '.join('@%s' % n for n in notifiers)

    return {
        'rule': rule,
        'rule_name': rule_name,
        'tag': rule.get('tag'),
        'is_abnormal': is_abnormal,
        'standard_rate': std_val,
        'standard_rate_str': std_str,
        'mom_rate': mom_val,
        'mom_rate_str': mom_str,
        'yoy_rate': yoy_val,
        'yoy_rate_str': yoy_str,
        'date_range': date_range,
        'violated_items': violations,
        'violations': violations,
        'notifiers': notifiers,
        'message': msg,
    }


def evaluate_interrupt_rule(html_content_or_path, rule):
    """解析单个断更规则对应的 HTML/XLS 报表，提取指标并与该规则特定的 >= 阈值比对。"""
    if isinstance(html_content_or_path, str) and html_content_or_path.startswith('<'):
        html = html_content_or_path
    elif os.path.isfile(html_content_or_path):
        with open(html_content_or_path, 'r', encoding='utf-8', errors='ignore') as f:
            html = f.read()
    else:
        html = ''

    rows = re.findall(r'<tr[^>]*>([\s\S]*?)</tr>', html)
    data_rows = []
    for r in rows:
        tds = re.findall(r'<t[dh][^>]*>([\s\S]*?)</t[dh]>', r)
        cleaned = [re.sub(r'<[^>]+>', '', td).strip() for td in tds]
        if cleaned and any(cleaned):
            data_rows.append(cleaned)

    def parse_percent(s):
        if not s or s == '-':
            return None, '-'
        clean = s.replace('%', '').strip()
        try:
            return float(clean), s if '%' in s else ('%s%%' % clean)
        except ValueError:
            return None, s

    total_val, total_str = (None, '-')
    sch1_val, sch1_str = (None, '-')
    sch2_val, sch2_str = (None, '-')
    sch1_label = '方案1在途量'
    sch2_label = '方案2在途量'

    if len(data_rows) >= 6:
        last_pct_idx = -1
        while abs(last_pct_idx) <= len(data_rows) and data_rows[last_pct_idx][0] != '%':
            last_pct_idx -= 1

        if abs(last_pct_idx) <= len(data_rows):
            tot_row = data_rows[last_pct_idx]
            if len(tot_row) > 2:
                total_val, total_str = parse_percent(tot_row[2])

            sch1_pct_idx = last_pct_idx - 2
            sch1_name_idx = last_pct_idx - 3
            if abs(sch1_name_idx) <= len(data_rows):
                raw_name = data_rows[sch1_name_idx][0]
                m = re.match(r'^([\d\-–]+天(?:及以内|内|以上))', raw_name)
                sch1_label = m.group(1) if m else (re.split(r'[a-zA-Z]', raw_name)[0].strip() or '方案1')
                if len(data_rows[sch1_pct_idx]) > 2:
                    sch1_val, sch1_str = parse_percent(data_rows[sch1_pct_idx][2])

            sch2_pct_idx = last_pct_idx - 4
            sch2_name_idx = last_pct_idx - 5
            if abs(sch2_name_idx) <= len(data_rows):
                raw_name = data_rows[sch2_name_idx][0]
                m = re.match(r'^([\d\-–]+天(?:及以内|内|以上))', raw_name)
                sch2_label = m.group(1) if m else (re.split(r'[a-zA-Z]', raw_name)[0].strip() or '方案2')
                if len(data_rows[sch2_pct_idx]) > 2:
                    sch2_val, sch2_str = parse_percent(data_rows[sch2_pct_idx][2])

    th = rule.get('thresholds', {})
    th1 = th.get('th1')
    th2 = th.get('th2')
    th3 = th.get('th3')

    violations = []
    if th1 is not None and total_val is not None and total_val >= th1:
        violations.append('合计在途量(%.2f%% >= 阈值%.2f%%)' % (total_val, th1))
    if th2 is not None and sch1_val is not None and sch1_val >= th2:
        violations.append('%s在途量(%.2f%% >= 阈值%.2f%%)' % (sch1_label, sch1_val, th2))
    if th3 is not None and sch2_val is not None and sch2_val >= th3:
        violations.append('%s在途量(%.2f%% >= 阈值%.2f%%)' % (sch2_label, sch2_val, th3))

    is_abnormal = bool(violations)
    rule_name = rule.get('name') or ('%s - %s' % (rule.get('country'), rule.get('work_sect')))
    period_desc = rule.get('period_desc') or '监控期间'

    if is_abnormal:
        violated_text = '、'.join(violations)
        msg = ('境外信息断更异常预警：%s，%s，合计断更在途量为%s，%s断更在途量为%s，%s断更在途量为%s，'
               '其中%s已达到或超过阈值预警，请检查境外断更报表查找具体原因。'
               % (period_desc, rule_name, total_str, sch1_label, sch1_str, sch2_label, sch2_str, violated_text))
    else:
        msg = ('境外信息断更异常预警：%s，%s，合计断更在途量为%s，%s断更在途量为%s，%s断更在途量为%s，'
               '各项指标均达标，一切正常。'
               % (period_desc, rule_name, total_str, sch1_label, sch1_str, sch2_label, sch2_str))

    notifiers = rule.get('notifiers', [])
    if is_abnormal and notifiers:
        msg += '\n通知人员：' + ' '.join('@%s' % n for n in notifiers)

    return {
        'rule': rule,
        'rule_name': rule_name,
        'tag': rule.get('tag'),
        'is_abnormal': is_abnormal,
        'total_on_route': total_val,
        'total_on_route_str': total_str,
        'scheme1_on_route': sch1_val,
        'scheme1_on_route_str': sch1_str,
        'scheme1_label': sch1_label,
        'scheme2_on_route': sch2_val,
        'scheme2_on_route_str': sch2_str,
        'scheme2_label': sch2_label,
        'violated_items': violations,
        'violations': violations,
        'notifiers': notifiers,
        'message': msg,
    }


def export_monitoring_csv(csv_path, time_results, inter_results, data_date,
                          time_codes=None, interrupt_codes=None):
    """生成监控结果汇总 CSV，列出所有时限与断更监控项及其指标与研判结果。"""
    headers = [
        '序号',
        '监控分类',
        '监控规则',
        '大洲',
        '路向/国家',
        '业务/产品',
        '统计周期',
        '责任人',
        '联系电话',
        '研判状态',
        '超标预警说明',
        '指标1名称',
        '指标1实测值',
        '指标1阈值',
        '指标2名称',
        '指标2实测值',
        '指标2阈值',
        '指标3名称',
        '指标3实测值',
        '指标3阈值',
    ]
    rows = []
    seq = 1

    def _split_notifiers(notifiers_list):
        names, phones = [], []
        for n in (notifiers_list or []):
            if isinstance(n, dict):
                nm = n.get('name', '').strip()
                ph = str(n.get('phone', '')).strip()
            elif isinstance(n, str):
                m = re.match(r'^([^(（]+)[(（]([0-9]+)[)）]', n.strip())
                if m:
                    nm, ph = m.group(1).strip(), m.group(2).strip()
                else:
                    nm, ph = n.strip(), ''
            else:
                nm, ph = str(n), ''
            if nm and nm not in names:
                names.append(nm)
            if ph and ph not in phones:
                phones.append(ph)
        return '、'.join(names) or '-', '、'.join(phones) or '-'

    # 1. 写入时限规则
    for r_res in (time_results or []):
        rule = r_res.get('rule') or {}
        th = rule.get('thresholds') or (time_codes.get('thresholds') if time_codes else {}) or {}
        violations = r_res.get('violated_items') or r_res.get('violations') or []
        th1_str = ('<= %.2f%%' % th['th1']) if th.get('th1') is not None else '-'
        th2_str = ('<= %.2f%%' % th['th2']) if th.get('th2') is not None else '-'
        th3_str = ('<= %.2f%%' % th['th3']) if th.get('th3') is not None else '-'

        raw_notifiers = rule.get('raw', {}).get('notifiers') or r_res.get('notifiers') or rule.get('notifiers') or []
        person_str, phone_str = _split_notifiers(raw_notifiers)

        rule_name = r_res.get('rule_name') or rule.get('name') or (
            ('、'.join(time_codes.get('country_names', [])) + ' - ' + '、'.join(time_codes.get('product_names', [])))
            if time_codes else '时限监控汇总'
        )
        continent = rule.get('continent') or ('、'.join(time_codes.get('continent_names', [])) if time_codes else '-')
        country = rule.get('country') or ('、'.join(time_codes.get('country_names', [])) if time_codes else '-')
        product = rule.get('product') or rule.get('work_sect_code') or ('、'.join(time_codes.get('product_names', [])) if time_codes else '-')
        period = r_res.get('date_range') or '-'

        rows.append([
            seq,
            '出口leg3时限监控',
            rule_name,
            continent,
            country,
            product,
            period,
            person_str,
            phone_str,
            '预警' if r_res.get('is_abnormal') else '正常',
            '；'.join(violations) if violations else '无（达标）',
            '标准达成率',
            r_res.get('standard_rate_str', '-'),
            th1_str,
            '达成率环比',
            r_res.get('mom_rate_str', '-'),
            th2_str,
            '达成率同比',
            r_res.get('yoy_rate_str', '-'),
            th3_str,
        ])
        seq += 1

    # 2. 写入断更规则
    for r_res in (inter_results or []):
        rule = r_res.get('rule') or {}
        th = rule.get('thresholds') or (interrupt_codes.get('thresholds') if interrupt_codes else {}) or {}
        violations = r_res.get('violated_items') or r_res.get('violations') or []
        th1_str = ('>= %.2f%%' % th['th1']) if th.get('th1') is not None else '-'
        th2_str = ('>= %.2f%%' % th['th2']) if th.get('th2') is not None else '-'
        th3_str = ('>= %.2f%%' % th['th3']) if th.get('th3') is not None else '-'

        raw_notifiers = rule.get('raw', {}).get('notifiers') or r_res.get('notifiers') or rule.get('notifiers') or []
        person_str, phone_str = _split_notifiers(raw_notifiers)
        sch1_label = r_res.get('scheme1_label', '方案1')
        sch2_label = r_res.get('scheme2_label', '方案2')

        rule_name = r_res.get('rule_name') or rule.get('name') or (
            ('、'.join(interrupt_codes.get('country_names', [])) + ' - ' + '、'.join(interrupt_codes.get('work_sect_names', [])))
            if interrupt_codes else '断更监控汇总'
        )
        continent = rule.get('continent') or ('、'.join(interrupt_codes.get('continent_names', [])) if interrupt_codes else '-')
        country = rule.get('country') or ('、'.join(interrupt_codes.get('country_names', [])) if interrupt_codes else '-')
        work_or_prod = rule.get('work_sect') or rule.get('product') or rule.get('work_sect_code') or (
            ('、'.join(interrupt_codes.get('work_sect_names', []) or interrupt_codes.get('product_names', []))) if interrupt_codes else '-'
        )
        period = rule.get('period_desc') or r_res.get('period_desc') or (interrupt_codes.get('period_desc') if interrupt_codes else '-')

        rows.append([
            seq,
            '境外信息断更监控',
            rule_name,
            continent,
            country,
            work_or_prod,
            period,
            person_str,
            phone_str,
            '预警' if r_res.get('is_abnormal') else '正常',
            '；'.join(violations) if violations else '无（达标）',
            '合计在途量',
            r_res.get('total_on_route_str', '-'),
            th1_str,
            sch1_label + '在途量',
            r_res.get('scheme1_on_route_str', '-'),
            th2_str,
            sch2_label + '在途量',
            r_res.get('scheme2_on_route_str', '-'),
            th3_str,
        ])
        seq += 1

    os.makedirs(os.path.dirname(os.path.abspath(csv_path)), exist_ok=True)
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)
    slog.info('GJ-77 监控结果汇总 CSV 已生成：%s（共 %d 条记录）', csv_path, len(rows))
    return csv_path


def pack_raw_files_zip(zip_path, folder, data_date):
    """将时限主表、分环节明细表及断更原始报表打包成单一 ZIP 附件。"""
    os.makedirs(os.path.dirname(os.path.abspath(zip_path)), exist_ok=True)
    added = []
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        if os.path.isdir(folder):
            for file in sorted(os.listdir(folder)):
                if file.startswith('.') or file.startswith('~'):
                    continue
                # 排除本次打包的 ZIP 本身和汇总 CSV
                if file.endswith('.zip') or file.endswith('.csv'):
                    continue
                # 只打包下载的原始报表及快照
                if file.endswith(('.xlsx', '.xls', '.html')):
                    full_path = os.path.join(folder, file)
                    if os.path.isfile(full_path) and os.path.getsize(full_path) > 0:
                        zf.write(full_path, file)
                        added.append(file)
    slog.info('GJ-77 原始报表已打包成 ZIP：%s（共包含 %d 个原始文件）', zip_path, len(added))
    return zip_path


# =========================================================================
# GJ-77 内置上线写死配置（包含 14 项时限规则与 5 项断更规则，零外部文件依赖）
# =========================================================================
DEFAULT_CONFIG = {
    'meta': {
        'title': '中国邮政 · 境外时限与断更监控 RPA 内置配置',
        'version': '3.5',
        'source': '内置写死上线配置（14条时限规则 + 5条断更规则）',
    },
    'dictionaries': {
        'continents': [
            'ZD12_重点12国', 'OZ14_欧洲14国', 'AMERICA_美洲', 'EUROPE_欧洲',
            'ASIA_亚洲', 'OCEANIA_大洋洲', 'AFRICA_非洲', 'ANTARCTICA_南极洲', 'KHL_卡哈拉'
        ],
        'work_sects': [
            'EMS_国际（地区）EMS', 'EYB_国际（地区）e邮宝', 'PCL_国际（地区）包裹',
            'UR_国际（地区）航空挂号小包', 'UX_国际（地区）跟踪小包', 'UN_国际（地区）平常小包'
        ],
        'schemes': ['方案0825', '0-1-2-5-10-20', '1-3-5-7-10'],
        'countryMap': {
            '重点12国': ['巴西', '美国', '俄罗斯', '英国', '日本', '澳大利亚', '德国', '加拿大', '法国', '西班牙', '韩国', '意大利'],
            '欧洲14国': ['英国', '德国', '法国', '西班牙', '意大利', '俄罗斯', '荷兰', '波兰', '瑞典', '瑞士', '比利时', '爱尔兰', '葡萄牙', '奥地利'],
            '美洲': ['巴西', '美国', '加拿大', '墨西哥', '智利', '阿根廷', '秘鲁', '哥伦比亚'],
            '欧洲': ['英国', '德国', '法国', '俄罗斯', '西班牙', '意大利', '荷兰', '波兰', '瑞典', '瑞士', '比利时', '爱尔兰', '葡萄牙', '奥地利', '希腊', '挪威', '芬兰', '丹麦', '捷克', '匈牙利'],
        },
    },
    'productCodeMapping': {
        '国际(地区)EMS文件': '212105100000991',
        '国际(地区)EMS物品': '212105300000991',
        '国际(地区)E邮宝物品经济时限': '212105304600691',
        '国际(地区)航空挂号小包': '214115200000791',
        '国际(地区)航包物品': '214125309200791',
    },
    'configuration': {
        'timeliness': {
            'continents': ['欧洲', '美洲'],
            'countries': ['俄罗斯', '美国', '巴西', '德国', '比利时'],
            'workSects': ['国际（地区）EMS', '国际（地区）e邮宝', '国际（地区）包裹', '国际（地区）航空挂号小包'],
            'products': ['EMS', 'e邮宝', '国际EMS', '国际包裹', '国际小包'],
            'th1': 85.0,
            'th2': -10.0,
            'th3': -10.0,
            'notifiers': [
                {'name': '刘慧', 'phone': '13581542924'},
                {'name': '韩笑', 'phone': '13811580637'},
            ],
            'rules': [
                {
                    'continent': '欧洲',
                    'country': '俄罗斯',
                    'product': 'EMS',
                    'th1_standard_rate': 50.0,
                    'th2_mom_rate': -10.0,
                    'th3_yoy_rate': -10.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '欧洲',
                    'country': '俄罗斯',
                    'product': 'e邮宝',
                    'th1_standard_rate': 80.0,
                    'th2_mom_rate': -10.0,
                    'th3_yoy_rate': -10.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '美国',
                    'product': 'EMS',
                    'th1_standard_rate': 88.0,
                    'th2_mom_rate': -10.0,
                    'th3_yoy_rate': -10.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '美国',
                    'product': 'e邮宝',
                    'th1_standard_rate': 85.0,
                    'th2_mom_rate': -10.0,
                    'th3_yoy_rate': -10.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '巴西',
                    'product': 'EMS',
                    'th1_standard_rate': 60.0,
                    'th2_mom_rate': -10.0,
                    'th3_yoy_rate': -10.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '巴西',
                    'product': 'e邮宝',
                    'th1_standard_rate': 92.0,
                    'th2_mom_rate': -5.0,
                    'th3_yoy_rate': -5.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '欧洲',
                    'country': '德国',
                    'product': '国际EMS',
                    'th1_standard_rate': 71.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '德国',
                    'product': '国际包裹',
                    'th1_standard_rate': 71.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '德国',
                    'product': '国际小包',
                    'th1_standard_rate': 71.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '德国',
                    'product': 'e邮宝',
                    'th1_standard_rate': 71.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '比利时',
                    'product': '国际EMS',
                    'th1_standard_rate': 85.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '比利时',
                    'product': '国际包裹',
                    'th1_standard_rate': 85.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '比利时',
                    'product': '国际小包',
                    'th1_standard_rate': 85.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
                {
                    'continent': '欧洲',
                    'country': '比利时',
                    'product': 'e邮宝',
                    'th1_standard_rate': 85.0,
                    'th2_mom_rate': None,
                    'th3_yoy_rate': None,
                    'notifiers': [{'name': '韩笑', 'phone': '13811580637'}],
                },
            ],
        },
        'interrupt': {
            'continents': ['美洲', '欧洲'],
            'countries': ['美国', '巴西', '俄罗斯'],
            'workSects': ['EMS', 'e邮宝'],
            'products': [],
            'scheme': '1-3-5-7-10',
            'startDays': 21,
            'endDays': 14,
            'th1': 5.0,
            'th2': 3.0,
            'th3': 1.0,
            'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
            'rules': [
                {
                    'continent': '美洲',
                    'country': '美国',
                    'start_days': 21,
                    'end_days': 14,
                    'work_sect': 'EMS',
                    'product': '',
                    'scheme': '1-3-5-7-10',
                    'th1_total_on_route': 5.0,
                    'th2_scheme1_on_route': 3.0,
                    'th3_scheme2_on_route': 1.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '美国',
                    'start_days': 21,
                    'end_days': 14,
                    'work_sect': 'e邮宝',
                    'product': '',
                    'scheme': '1-3-5-7-10',
                    'th1_total_on_route': 5.0,
                    'th2_scheme1_on_route': 3.0,
                    'th3_scheme2_on_route': 1.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '美洲',
                    'country': '巴西',
                    'start_days': 21,
                    'end_days': 14,
                    'work_sect': 'e邮宝',
                    'product': '',
                    'scheme': '1-3-5-7-10',
                    'th1_total_on_route': 20.0,
                    'th2_scheme1_on_route': 15.0,
                    'th3_scheme2_on_route': None,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '欧洲',
                    'country': '俄罗斯',
                    'start_days': 21,
                    'end_days': 14,
                    'work_sect': 'e邮宝',
                    'product': '',
                    'scheme': '1-3-5-7-10',
                    'th1_total_on_route': 25.0,
                    'th2_scheme1_on_route': 20.0,
                    'th3_scheme2_on_route': 5.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
                {
                    'continent': '欧洲',
                    'country': '俄罗斯',
                    'start_days': 21,
                    'end_days': 14,
                    'work_sect': 'EMS',
                    'product': '',
                    'scheme': '1-3-5-7-10',
                    'th1_total_on_route': 10.0,
                    'th2_scheme1_on_route': 5.0,
                    'th3_scheme2_on_route': 5.0,
                    'notifiers': [{'name': '刘慧', 'phone': '13581542924'}],
                },
            ],
        },
    },
}


class Gj77Handler(HandlerBase):
    default_offset_days = 1
    scene_name = '境外时限与断更监控'
    message_keys = ('时限预警', '断更预警')

    def __init__(self, *args, config_path=None, **kwargs):
        super().__init__(*args, **kwargs)
        self.config_path = config_path

    def _config_path(self):
        if self.config_path:
            return self.config_path
        root = get_root_dir()
        current = os.path.join(root, self.task_id or DEMAND, 'config.json')
        if os.path.isfile(current):
            return current
        legacy = os.path.join(root, LEGACY_TASK_ID, 'config.json')
        if os.path.isfile(legacy):
            return legacy
        return current

    def _load_config(self):
        path = self._config_path()
        if path and os.path.isfile(path):
            try:
                with open(path, 'r', encoding='utf-8') as stream:
                    config = json.load(stream)
                time_codes, interrupt_codes = _config_codes(config)
                slog.info('GJ-77 已加载外部配置文件：%s', path)
                return time_codes, interrupt_codes
            except Exception as exc:
                slog.warning('GJ-77 读取外部配置文件失败(%s)：%s，将回退使用内置写死配置', path, exc)

        slog.info('GJ-77 使用内置写死配置上线运行（14项时限规则 + 5项断更规则）')
        return _config_codes(DEFAULT_CONFIG)

    def _paths(self, data_date):
        folder = self.scene_dir(data_date)
        stamp = _to_date(data_date).strftime('%Y%m%d')
        return (
            os.path.join(folder, '出口leg3时限统计_%s.xlsx' % stamp),
            os.path.join(folder, '境外信息断更情况统计表_%s.xls' % stamp),
        )

    def _segment_path(self, data_date):
        folder = self.scene_dir(data_date)
        stamp = _to_date(data_date).strftime('%Y%m%d')
        return os.path.join(folder, '出口leg3时限统计_分环节_%s.xlsx' % stamp)

    def _interrupt_html_path(self, data_date):
        folder = self.scene_dir(data_date)
        stamp = _to_date(data_date).strftime('%Y%m%d')
        return os.path.join(folder, '境外信息断更情况统计表_%s.html' % stamp)

    def _time_rule_path(self, folder, stamp, rule):
        safe_tag = re.sub(r'[^\w\-]', '_', rule['tag'])
        return os.path.join(folder, '出口leg3时限统计_%s_%s.xlsx' % (stamp, safe_tag))

    def _segment_rule_path(self, folder, stamp, rule):
        safe_tag = re.sub(r'[^\w\-]', '_', rule['tag'])
        return os.path.join(folder, '出口leg3时限统计_分环节_%s_%s.xlsx' % (stamp, safe_tag))

    def _interrupt_rule_path(self, folder, stamp, rule):
        safe_tag = re.sub(r'[^\w\-]', '_', rule['tag'])
        return os.path.join(folder, '境外信息断更情况统计表_%s_%s.xls' % (stamp, safe_tag))

    def _interrupt_rule_html_path(self, folder, stamp, rule):
        safe_tag = re.sub(r'[^\w\-]', '_', rule['tag'])
        return os.path.join(folder, '境外信息断更情况统计表_%s_%s.html' % (stamp, safe_tag))

    def _csv_path(self, data_date):
        folder = self.scene_dir(data_date)
        return os.path.join(folder, '境外时限与断更监控结果汇总.csv')

    def _zip_path(self, data_date):
        folder = self.scene_dir(data_date)
        return os.path.join(folder, '境外时限与断更监控原始报表.zip')

    def _download_files_complete(self, data_date):
        time_codes, interrupt_codes = self._load_config()
        time_rules = time_codes.get('enriched_rules') or []
        inter_rules = interrupt_codes.get('enriched_rules') or []
        folder = self.scene_dir(data_date)
        stamp = _to_date(data_date).strftime('%Y%m%d')

        if time_rules or inter_rules:
            for r in time_rules:
                if not is_valid_download_file(self._time_rule_path(folder, stamp, r)):
                    return False
            for r in inter_rules:
                xls_ok = is_valid_download_file(self._interrupt_rule_path(folder, stamp, r))
                html_ok = os.path.isfile(self._interrupt_rule_html_path(folder, stamp, r))
                if not (xls_ok or html_ok):
                    return False
            return True
        return all(is_valid_download_file(path) for path in self._paths(data_date))

    def is_download_complete(self, data_date):
        return self._download_files_complete(self._ensure_data_date(data_date))

    def download(self, data_date=None):
        data_date = self._ensure_data_date(data_date)
        time_codes, interrupt_codes = self._load_config()
        time_rules = time_codes.get('enriched_rules') or []
        inter_rules = interrupt_codes.get('enriched_rules') or []

        if self._download_files_complete(data_date):
            slog.info('GJ-77 下载跳过：源文件完整，data_date=%s', data_date)
            return 'skipped'

        folder = self.scene_dir(data_date)
        os.makedirs(folder, exist_ok=True)
        data_day = _to_date(data_date)
        run_date = data_day + datetime.timedelta(days=self.default_offset_days)
        stamp = data_day.strftime('%Y%m%d')
        downloaded = 0

        if time_rules or inter_rules:
            # === 多规则逐项循环查询与下载 ===
            # 1. 遍历时限监控规则（逐个路向/产品查询）
            for r in time_rules:
                r_path = self._time_rule_path(folder, stamp, r)
                if not is_valid_download_file(r_path):
                    _web().open(SERVER_BASE + _TIME_ENTRY)
                    form = _timeliness_query_form_for_rule(data_date, run_date, r, zs_jsp='H')
                    _download_export(
                        r_path, _TIME_RESULT, _TIME_EXPORT, form,
                        'exportForm', '时限-%s' % r['name']
                    )
                    downloaded += 1

                # 检查该规则是否超标，若超标自动下载对应的分环节明细表
                seg_path = self._segment_rule_path(folder, stamp, r)
                if is_valid_download_file(r_path) and not is_valid_download_file(seg_path):
                    try:
                        eval_res = evaluate_timeliness_rule(r_path, r)
                        if eval_res.get('is_abnormal'):
                            slog.info('GJ-77 时限规则【%s】触发预警，自动补充下载分环节明细表', r['name'])
                            _web().open(SERVER_BASE + _TIME_ENTRY)
                            seg_form = _timeliness_query_form_for_rule(data_date, run_date, r, zs_jsp='F')
                            _download_export(
                                seg_path, _TIME_RESULT, _TIME_EXPORT, seg_form,
                                'exportForm', '时限分环节-%s' % r['name']
                            )
                            downloaded += 1
                    except Exception as ex:
                        slog.warning('GJ-77 下载时限分环节表跳过或失败（%s）：%s', r['name'], ex)

            # 2. 遍历断更监控规则（逐个路向/业务种类查询）
            scheme_cache = {}
            for r in inter_rules:
                inter_path = self._interrupt_rule_path(folder, stamp, r)
                inter_html = self._interrupt_rule_html_path(folder, stamp, r)
                if not is_valid_download_file(inter_path) and not os.path.isfile(inter_html):
                    rule_scheme = r['scheme']
                    if rule_scheme not in scheme_cache:
                        _web().open(SERVER_BASE + _INTERRUPT_ENTRY)
                        scheme_resp = page_request('GET', _INTERRUPT_SCHEME)
                        scheme_cache[rule_scheme] = _scheme_id(scheme_resp, rule_scheme)
                    interrupt_id = scheme_cache[rule_scheme]

                    form = _interrupt_query_form_for_rule(run_date, r, interrupt_id)
                    _download_export(
                        inter_path, _INTERRUPT_RESULT, _INTERRUPT_EXPORT, form,
                        'exportresult', '断更-%s' % r['name'],
                        save_html_path=inter_html
                    )
                    downloaded += 1
        else:
            # === 单一配置单文件兼容回退 ===
            time_path, interrupt_path = self._paths(data_date)
            if not is_valid_download_file(time_path):
                _web().open(SERVER_BASE + _TIME_ENTRY)
                _download_export(
                    time_path, _TIME_RESULT, _TIME_EXPORT,
                    _timeliness_query_form(data_date, run_date, time_codes, zs_jsp='H'),
                    'exportForm', '时限',
                )
                downloaded += 1

            if not is_valid_download_file(interrupt_path):
                _web().open(SERVER_BASE + _INTERRUPT_ENTRY)
                scheme_response = page_request('GET', _INTERRUPT_SCHEME)
                interrupt_id = _scheme_id(scheme_response, interrupt_codes['scheme'])
                _download_export(
                    interrupt_path, _INTERRUPT_RESULT, _INTERRUPT_EXPORT,
                    _interrupt_query_form(run_date, interrupt_codes, interrupt_id),
                    'exportresult', '断更',
                    save_html_path=self._interrupt_html_path(data_date),
                )
                downloaded += 1

            segment_path = self._segment_path(data_date)
            if is_valid_download_file(time_path) and not is_valid_download_file(segment_path):
                try:
                    time_eval = evaluate_timeliness(time_path, time_codes)
                    if time_eval.get('is_abnormal'):
                        slog.info('GJ-77 时限指标触发预警，自动补充下载分环节明细表')
                        _web().open(SERVER_BASE + _TIME_ENTRY)
                        _download_export(
                            segment_path, _TIME_RESULT, _TIME_EXPORT,
                            _timeliness_query_form(data_date, run_date, time_codes, zs_jsp='F'),
                            'exportForm', '时限分环节',
                        )
                        downloaded += 1
                except Exception as exc:
                    slog.warning('GJ-77 时限分环节明细表下载跳过或异常：%s', exc)

        if not self._download_files_complete(data_date):
            raise DownloadResponseError('GJ-77 下载结束后源文件仍不完整或格式校验失败')
        status = 'success' if downloaded else 'skipped'
        slog.info('GJ-77 下载完成：status=%s downloaded=%d', status, downloaded)
        return status

    def _generate_report(self, folder, data_date):
        """解析时限与断更原始监控文件，提取指标并与阈值对比生成预警文字与各责任人专属通知。"""
        time_codes, interrupt_codes = self._load_config()
        time_rules = time_codes.get('enriched_rules') or []
        inter_rules = interrupt_codes.get('enriched_rules') or []
        stamp = _to_date(data_date).strftime('%Y%m%d')
        data_day = _to_date(data_date)
        run_date = data_day + datetime.timedelta(days=self.default_offset_days)
        legacy_time, legacy_inter = self._paths(data_date)
        legacy_inter_html = self._interrupt_html_path(data_date)

        if time_rules or inter_rules:
            # === 多规则逐项研判模式 ===
            time_results = []
            for r in time_rules:
                r_path = self._time_rule_path(folder, stamp, r)
                if not is_valid_download_file(r_path):
                    # 兼容回退：如果规则专属文件不存在但存在单一全局文件，尝试读取全局文件
                    if is_valid_download_file(legacy_time):
                        r_path = legacy_time
                    else:
                        raise FileNotFoundError('GJ-77 时限源文件缺失或格式无效：%s' % r_path)
                res = evaluate_timeliness_rule(r_path, r)
                time_results.append(res)

            inter_results = []
            for r in inter_rules:
                start_date = run_date - datetime.timedelta(days=r['start_days'])
                end_date = run_date - datetime.timedelta(days=r['end_days'])
                r['period_desc'] = '%s 至 %s期间' % (
                    start_date.strftime('%Y年%m月%d日'), end_date.strftime('%Y年%m月%d日'))

                r_path = self._interrupt_rule_path(folder, stamp, r)
                r_html = self._interrupt_rule_html_path(folder, stamp, r)
                r_source = r_html if os.path.isfile(r_html) else r_path
                if not (is_valid_download_file(r_path) or os.path.isfile(r_html)):
                    if os.path.isfile(legacy_inter_html):
                        r_source = legacy_inter_html
                    elif is_valid_download_file(legacy_inter):
                        r_source = legacy_inter
                    else:
                        raise FileNotFoundError('GJ-77 断更源文件缺失或格式无效：%s' % r_source)
                res = evaluate_interrupt_rule(r_source, r)
                inter_results.append(res)

            time_abnormal = [r for r in time_results if r['is_abnormal']]
            inter_abnormal = [r for r in inter_results if r['is_abnormal']]
            is_abnormal = bool(time_abnormal or inter_abnormal)

            # 1. 生成出口leg3时限监控总体概况
            if time_results:
                time_date_range = time_results[0].get('date_range') or ''
                period_str = ('（%s）' % time_date_range) if time_date_range else ''
                if time_abnormal:
                    lines = [
                        '出口leg3时限监控%s：共监控 %d 项，其中 %d 项指标低于阈值预警：'
                        % (period_str, len(time_results), len(time_abnormal))
                    ]
                    for idx, r in enumerate(time_abnormal, 1):
                        lines.append(
                            '%d. 【%s】：标准达成率%s，达成率环比%s，达成率同比%s（已低于阈值：%s）'
                            % (idx, r['rule_name'], r['standard_rate_str'],
                               r['mom_rate_str'], r['yoy_rate_str'],
                               '、'.join(r['violated_items']))
                        )
                    lines.append('请检查对应分环节报表查找具体原因。')
                    time_msg = '\n'.join(lines)
                else:
                    time_msg = (
                        '出口leg3时限监控%s：共监控 %d 项，本统计周期各项指标均达标，一切正常。'
                        % (period_str, len(time_results))
                    )
            else:
                time_msg = '未配置出口leg3时限监控规则。'

            # 2. 生成出口leg3断更监控总体概况
            if inter_results:
                inter_period_str = ('（%s）' % inter_results[0].get('rule', {}).get('period_desc', '')) if inter_results else ''
                if inter_abnormal:
                    lines = [
                        '境外信息断更监控%s：共监控 %d 项，其中 %d 项指标达到或超过阈值预警：'
                        % (inter_period_str, len(inter_results), len(inter_abnormal))
                    ]
                    for idx, r in enumerate(inter_abnormal, 1):
                        lines.append(
                            '%d. 【%s】：合计在途%s，%s在途%s，%s在途%s（超标项：%s）'
                            % (idx, r['rule_name'], r['total_on_route_str'],
                               r['scheme1_label'], r['scheme1_on_route_str'],
                               r['scheme2_label'], r['scheme2_on_route_str'],
                               '、'.join(r['violated_items']))
                        )
                    lines.append('请检查对应境外断更报表查找具体原因。')
                    inter_msg = '\n'.join(lines)
                else:
                    inter_msg = (
                        '境外信息断更监控%s：共监控 %d 项，各项指标均达标，一切正常。'
                        % (inter_period_str, len(inter_results))
                    )
            else:
                inter_msg = '未配置境外信息断更监控规则。'

            # 3. 按责任人分组聚合通知内容
            notifier_order = []
            for r in time_results + inter_results:
                for n in r.get('notifiers', []):
                    if n and n not in notifier_order:
                        notifier_order.append(n)

            notifier_messages = {}
            for n in notifier_order:
                n_time_rules = [r for r in time_results if n in r.get('notifiers', [])]
                n_time_abnormal = [r for r in n_time_rules if r['is_abnormal']]
                n_inter_rules = [r for r in inter_results if n in r.get('notifiers', [])]
                n_inter_abnormal = [r for r in n_inter_rules if r['is_abnormal']]
                n_has_abnormal = bool(n_time_abnormal or n_inter_abnormal)

                n_lines = [
                    '【@%s 专属监控通知】（数据日期：%s）' % (n, data_date),
                ]
                if n_time_rules:
                    if n_time_abnormal:
                        n_lines.append('▶ 出口leg3时限监控（负责 %d 项，%d 项预警）：' % (len(n_time_rules), len(n_time_abnormal)))
                        for r_res in n_time_abnormal:
                            n_lines.append('  · 【%s】：标准达成率%s，环比%s，同比%s（超标项：%s）' % (
                                r_res['rule_name'], r_res['standard_rate_str'], r_res['mom_rate_str'], r_res['yoy_rate_str'],
                                '、'.join(r_res['violated_items'])
                            ))
                    else:
                        n_lines.append('▶ 出口leg3时限监控（负责 %d 项）：各项指标均达标。' % len(n_time_rules))

                if n_inter_rules:
                    if n_inter_abnormal:
                        n_lines.append('▶ 境外信息断更监控（负责 %d 项，%d 项预警）：' % (len(n_inter_rules), len(n_inter_abnormal)))
                        for r_res in n_inter_abnormal:
                            n_lines.append('  · 【%s】：合计在途%s，%s在途%s，%s在途%s（超标项：%s）' % (
                                r_res['rule_name'], r_res['total_on_route_str'],
                                r_res['scheme1_label'], r_res['scheme1_on_route_str'],
                                r_res['scheme2_label'], r_res['scheme2_on_route_str'],
                                '、'.join(r_res['violated_items'])
                            ))
                    else:
                        n_lines.append('▶ 境外信息断更监控（负责 %d 项）：各项指标均达标。' % len(n_inter_rules))

                if n_has_abnormal:
                    n_lines.append('提示：您负责的路向/业务存在异常预警，请重点排查分析。')
                else:
                    n_lines.append('提示：您负责的所有监控项指标正常，运行稳定。')

                notifier_messages[n] = '\n'.join(n_lines)

            notifier_summary = '\n\n'.join(notifier_messages.values()) if notifier_messages else ''

            slog.info(
                'GJ-77 多规则监控指标研判完成：总时限规则=%d(异常=%d)，总断更规则=%d(异常=%d)，涉及责任人=%s',
                len(time_results), len(time_abnormal), len(inter_results), len(inter_abnormal),
                notifier_order,
            )

            # 4. 生成所有监控项与结果汇总 CSV
            csv_path = self._csv_path(data_date)
            export_monitoring_csv(
                csv_path, time_results, inter_results, data_date,
                time_codes=time_codes, interrupt_codes=interrupt_codes
            )

            # 5. 打包所有原始报表及明细表为单一 ZIP 文件
            zip_path = self._zip_path(data_date)
            pack_raw_files_zip(zip_path, folder, data_date)

            return {
                'output_path': csv_path,
                'zip_path': zip_path,
                'messages': {
                    '时限预警': time_msg,
                    '断更预警': inter_msg,
                    '责任人专属通知': notifier_messages,
                    '责任人汇总': notifier_summary,
                },
                'is_abnormal': is_abnormal,
                'timeliness_results': time_results,
                'interrupt_results': inter_results,
                'notifier_messages': notifier_messages,
            }

        # === 单一配置单文件兼容回退 ===
        time_path, interrupt_path = self._paths(data_date)
        interrupt_html = self._interrupt_html_path(data_date)

        if not is_valid_download_file(time_path):
            raise FileNotFoundError('GJ-77 时限源文件缺失或格式无效：%s' % time_path)
        if not is_valid_download_file(interrupt_path) and not os.path.isfile(interrupt_html):
            raise FileNotFoundError('GJ-77 断更源文件缺失或格式无效：%s' % interrupt_path)

        start_date = run_date - datetime.timedelta(days=interrupt_codes['start_days'])
        end_date = run_date - datetime.timedelta(days=interrupt_codes['end_days'])
        interrupt_codes['period_desc'] = '%s 至 %s期间' % (
            start_date.strftime('%Y年%m月%d日'), end_date.strftime('%Y年%m月%d日'))

        time_eval = evaluate_timeliness(time_path, time_codes)
        inter_source = interrupt_html if os.path.isfile(interrupt_html) else interrupt_path
        inter_eval = evaluate_interrupt(inter_source, interrupt_codes)
        is_abnormal = time_eval['is_abnormal'] or inter_eval['is_abnormal']

        slog.info(
            'GJ-77 单文件监控指标计算完成：时限异常=%s (超标项=%s)，断更异常=%s (超标项=%s)',
            time_eval['is_abnormal'], time_eval.get('violated_items', []),
            inter_eval['is_abnormal'], inter_eval.get('violated_items', []),
        )

        csv_path = self._csv_path(data_date)
        export_monitoring_csv(
            csv_path, [time_eval], [inter_eval], data_date,
            time_codes=time_codes, interrupt_codes=interrupt_codes
        )

        zip_path = self._zip_path(data_date)
        pack_raw_files_zip(zip_path, folder, data_date)

        return {
            'output_path': csv_path,
            'zip_path': zip_path,
            'messages': {
                '时限预警': time_eval['message'],
                '断更预警': inter_eval['message'],
            },
            'is_abnormal': is_abnormal,
            'timeliness_result': time_eval,
            'interrupt_result': inter_eval,
        }

    def _mail_attachments(self, folder, data_date):
        """邮件附件统一为两个：监控汇总 CSV 与所有原始报表打包压缩包 ZIP。"""
        csv_file = self._csv_path(data_date)
        zip_file = self._zip_path(data_date)
        if not os.path.isfile(zip_file):
            pack_raw_files_zip(zip_file, folder, data_date)

        paths = []
        if os.path.isfile(csv_file):
            paths.append(csv_file)
        if os.path.isfile(zip_file):
            paths.append(zip_file)

        if not paths:
            raise FileNotFoundError('GJ-77 邮件附件为空或缺失')
        return paths

    def _mail_title(self, data_date):
        return '境外时限与断更监控通报（数据日期 %s）' % data_date

    def _mail_body(self, data_date):
        rep = getattr(self, 'process_result', {}) or {}
        msgs = rep.get('messages', {})
        time_msg = msgs.get('时限预警', '')
        inter_msg = msgs.get('断更预警', '')
        notifier_summary = msgs.get('责任人汇总', '')

        body_parts = [
            '【境外时限与断更监控通报】（数据日期：%s）' % data_date,
            '',
            '1. 出口leg3时限监控：',
            time_msg,
            '',
            '2. 出口leg3断更监控：',
            inter_msg,
        ]

        if notifier_summary:
            body_parts.extend([
                '',
                '3. 各责任人指标明细及分发：',
                notifier_summary,
            ])

        body_parts.extend([
            '',
            '《境外时限与断更监控结果汇总.csv》与《境外时限与断更监控原始报表.zip》（包含各路向原始报表及分环节明细表）已作为邮件附件发送，请查收。',
        ])
        return '\n'.join(body_parts)


