# -*- coding: utf-8 -*-
"""GN-32（原 task 201 / 登记册 32-GN）· 国内部平台处业务通报自助取数。

模板：``scenarios/gn_32/templates/template_GN-32.xlsx``。
由旧 scenario201.py 迁入；业务口径保持不变。
"""

import datetime
import os
import re
import traceback
from collections import defaultdict
from copy import copy
from decimal import Decimal, InvalidOperation

from sudi_rpa import logger as slog

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string, get_column_letter

from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError, SERVER_BASE, is_valid_download_file,
    page_request, save_file,
)
def _web():
    from packages.webdriver import webClient
    return webClient

from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.handler_base import _to_date
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader, XlsxTemplate

# 端点（report-web2 寄递报告模块；IP 统一由 SERVER_BASE 拼接）
_ORG_ENTRY = '/report-web2/a/report/ltgl/orgCountReceiveProduct/list'
_ORG_RESULT = '/report-web2/a/report/ltgl/orgCountReceiveProduct/result'
_ORG_EXPORT = '/report-web2/a/report/ltgl/orgCountReceiveProduct/export'
_FARM_ENTRY = '/report-web2/a/report/ltgl/farmProduceStatistics/list'
_FARM_RESULT = '/report-web2/a/report/ltgl/farmProduceStatistics/result'
_FARM_EXPORT = '/report-web2/a/report/ltgl/farmProduceStatistics/export'

# 数据日期推导偏移：0（数据日期=运行日期；报告月另行推"上一自然月"，见 resolve_report_month）
_DEFAULT_OFFSET_DAYS = 0

# 模板文件名（人工放置到 数据根目录/template/）
TEMPLATE_NAME = 'template_GN-32.xlsx'

# P7 中现有模板的业务原名。优先使用标准文件名，同时兼容用户直接放入的原始模板，
# 避免因为二进制模板文件名不同而阻断运行。
_TEMPLATE_ALIASES = (
    TEMPLATE_NAME,
    'template_201.xlsx',
    '国内业务部平台合作处_业务通报自助取数需求场景_预付费月报模板.xlsx',
)

# 单个表格下载异常重试次数（需求书 4.1：每个表格下载异常后需要尝试三次）
_DOWNLOAD_RETRY = 3

# Excel 日期序列号基线（1900 日期系统）：date(1899,12,30) + N 天 = 序列号 N
_EXCEL_EPOCH = datetime.date(1899, 12, 30)

# 模板 sheet 名：数据区 sheet 名为 表1~表18（表号去掉前导零）
_SHEET_PREFIX = '表'

# 原始导出表的行数/列数及合计行位置可能变化，模板不作为源表版式的依据，
# 由运行时按每张原始导出表的合并结构同步。
_DYNAMIC_MERGE_SHEETS = frozenset('表%d' % no for no in range(1, 19))
_ORG_SHEETS = frozenset('表%d' % no for no in range(1, 15))


def resolve_report_month(data_date):
    """``data_date`` = 报告月1号 → (year, month)。

    例：2026-08-01 → (2026, 8)。系统当前月取运行当天所在月。
    """
    d = _to_date(data_date)
    if d.day != 1:
        raise ValueError(
            'GN-32 月报数据日必须是报告月1号，收到 %s' % d.isoformat())
    return d.year, d.month


def _month_vars(data_date):
    """生成两套报表月份口径所需的日期变量。

    ``data_date`` 为报告月1号；C 系变量按运行当天所在月计算：
        C / C-        系统当前月（运行日）
        M / M-        报告月
        M1 / M1-      报告月上月
        Y01 / Y-01    当年1月
        Y1_01/Y1-01   去年1月
        Y1_C / Y1-C   去年当前月
        Y1_M / Y1-M   去年报告月
    """
    report = _to_date(data_date)
    if report.day != 1:
        raise ValueError(
            'GN-32 月报数据日必须是报告月1号，收到 %s' % report.isoformat())
    pull = datetime.date.today()
    current = pull.replace(day=1)
    previous = report
    two_months_ago = previous.replace(day=1) - datetime.timedelta(days=1)

    current_year = pull.year
    previous_year = current_year - 1

    def compact(month_date):
        return '%04d%02d' % (month_date.year, month_date.month)

    def dashed(month_date):
        return '%04d-%02d' % (month_date.year, month_date.month)

    return {
        'C': compact(current), 'C-': dashed(current),
        'M': compact(previous), 'M-': dashed(previous),
        'M1': compact(two_months_ago), 'M1-': dashed(two_months_ago),
        'Y01': '%04d01' % current_year, 'Y-01': '%04d-01' % current_year,
        'Y1_01': '%04d01' % previous_year,
        'Y1_C': '%04d%02d' % (previous_year, current.month),
        'Y1_M': '%04d%02d' % (previous.year - 1, previous.month),
        'Y1-01': '%04d-01' % previous_year,
        'Y1-C': '%04d-%02d' % (previous_year, current.month),
        'Y1-M': '%04d-%02d' % (previous.year - 1, previous.month),
    }


def _render(spec_tuple, vars_dict):
    """把配置元组中的 '{键名}' 占位符替换为实际日期值，其余原样返回。"""
    return tuple(
        v.format(**vars_dict) if isinstance(v, str) else v
        for v in spec_tuple
    )


# 机构量收分析表（表1~表14）：
#   (表号, 报表名, baseProductNo, jsfs, statisticsDateStart, statisticsDateEnd, tjrqStart, tjrqEnd)
#   以报告月为“当月”：表1/2使用 M，表3/4使用 M1；当年及去年同期表的结束月
#   分别使用 M、Y1_M。这样表1~14与表15~18都围绕同一个报告月计算。
#   仅 3 个维度在变：基础产品、结算方式（空=全部，1,3=现结+预付费）、日期区间
_ORG_TABLE_SPECS = (
    ('01', '当月整体收入', '11312,11510', '', '{M}', '{M}', '{M-}', '{M-}'),
    ('02', '当月预付费收入', '11312,11510', '1,3', '{M}', '{M}', '{M-}', '{M-}'),
    ('03', '上月整体收入', '11312,11510', '', '{M1}', '{M1}', '{M1-}', '{M1-}'),
    ('04', '上月预付费收入', '11312,11510', '1,3', '{M1}', '{M1}', '{M1-}', '{M1-}'),
    ('05', '当年整体收入', '11312,11510', '', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('06', '当年预付费收入', '11312,11510', '1,3', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('07', '当年快包整体收入', '11312', '', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('08', '当年快包预付费收入', '11312', '1,3', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('09', '当年电标整体收入', '11510', '', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('10', '当年电标预付费收入', '11510', '1,3', '{Y01}', '{M}', '{Y-01}', '{M-}'),
    ('11', '去年同期整体收入', '11312,11510', '', '{Y1_01}', '{Y1_M}', '{Y1-01}', '{Y1-M}'),
    ('12', '去年同期预付费收入', '11312,11510', '1,3', '{Y1_01}', '{Y1_M}', '{Y1-01}', '{Y1-M}'),
    ('13', '去年同期快包整体收入', '11312', '', '{Y1_01}', '{Y1_M}', '{Y1-01}', '{Y1-M}'),
    ('14', '去年同期快包预付费收入', '11312', '1,3', '{Y1_01}', '{Y1_M}', '{Y1-01}', '{Y1-M}'),
)

# 农产品-预售面单客户量收统计（表15~表18）：
#   按需求书：表15的“当月”从当前系统月往前取一个月，表16再往前取一个月。
#   (表号, 报表名, tjrqStart, tjrqEnd, statisticsDateStart, statisticsDateEnd)
_FARM_TABLE_SPECS = (
    ('15', '当月预售面单收入', '{M-}', '{M-}', '{M}', '{M}'),
    ('16', '上月预售面单收入', '{M1-}', '{M1-}', '{M1}', '{M1}'),
    ('17', '当年预售面单收入', '{Y-01}', '{M-}', '{Y01}', '{M}'),
    ('18', '去年同期预售面单收入', '{Y1-01}', '{Y1-M}', '{Y1_01}', '{Y1_M}'),
)

# 机构量收分析表固定参数（14 张表全部相同；录制实测值，勿随意增删）
# 统计层级 03=按省、报表类型 2=月报、业务量单位 10000=万计、客户类型 1=协议客户、
# 邮件类型 5=全部、isBaseProduct=2（按基础产品统计）、discountRate1=0
_ORG_FIXED = {
    'businessUnit': '', 'provinceOrgCode': '', 'cityOrgCode': '',
    'districtOrgCode': '', 'code': '',
    'statisticsLevel': '03', 'statisticsType': '2', 'reportType': '2',
    'productReachArea': '', 'delivery': '', 'deliveryCode1': '',
    'deliveryCode2': '', 'deliveryCode3': '',
    'isBaseProduct': '2', 'bizProductNo': '',
    'ywldw': '10000', 'senderType': '1', 'mailType': '5',
    'discountRate1': '0', 'discountRate2': '', 'postagePaid1': '', 'postagePaid2': '',
    'isCustomerNo': '', 'isWlsx': '', 'isqqj': '', 'whiteList': '',
    'projectType': '', 'projectLevel': '', 'oneProjectTypeCode': '',
    'twoProjectTypeCode': '', 'keynoteProjectCode': '',
    'senderNo': '', 'valueAddedServicesCode': '', 'parentOrgCode': '',
    'isListDrillDown': '', 'firstDrillDownLevel': '',
    'revertBusinessUnit': '', 'revertProvinceOrgCode': '', 'revertCityOrgCode': '',
    'revertDistrictOrgCode': '', 'drillDownBusinessUnit': '',
    'drillDownProvinceOrgCode': '', 'drillDownCityOrgCode': '',
    'drillDownDistrictOrgCode': '', 'drillDownCode': '',
    'drillDownBaseProductNo': '', 'drillDownBizProductNo': '', 'drillDownEmployeeCode': '',
}

# 机构代码（集团寄递事业部国内业务部口径，需求书指定 00003500）
_BU_ORG_CODE = '00003500'

# 农产品固定参数（4 张表全部相同）
# result 页面是 HTML multi-select，当前先按录制中的候选值发送重复字段；
# exportForm 则在 _download_farm() 中转换为逗号字符串。产品值待业务确认后只改此处。
_FARM_BASE_PRODUCT_NOS = ('11312', '11510')

_FARM_FIXED = {
    'customerType': '2',       # 预售面单
    'statisticsType': '2',     # 行政区划
    'statisticsLevel': '03',   # 按省
    'reportType': '2',         # 月报表
    'baseProductNo': ','.join(_FARM_BASE_PRODUCT_NOS),
    'buOrgCode': _BU_ORG_CODE,
}

# 农产品 export URL 的完整参数壳（源自 result 页 exportForm action，多为服务端按位
# 解析的空壳字段；保留完整模板以防服务端校验，有效参数只占其中 7 个）
_FARM_EXPORT_SHELL = (
    'currentCode', 'currentEmployeeCode', 'orgLevel', 'businessUnit',
    'buOrgCode', 'buOrgName', 'provinceOrgCode', 'provinceOrgName',
    'cityOrgCode', 'districtOrgCode', 'districtOrgName', 'code', 'nameCn',
    'employeeCode', 'employeeName', 'dlvRoadseg', 'countryCode', 'countryName',
    'isCountry', 'ecommerceNo', 'ecommerceName', 'isEcommerce',
    'customerNo', 'customerName', 'isCustomer', 'baseProductName',
    'isBaseProduct', 'bizProductNo', 'bizProductName', 'isBizProduct',
    'mailsProductCode', 'mailsProductName', 'isMailsProduct',
    'userName', 'userId', 'cuserName',
)


class Gn32Handler(HandlerBase):
    """继承 HandlerBase 统一契约，仅实现业务差异。

    注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）由 registry.py 绑定表登记并在装配时注入实例，
    本类不声明注册元数据；下列仅为业务配置常量。
    """

    # ---- 业务配置常量 ----
    default_offset_days = _DEFAULT_OFFSET_DAYS  # 数据日期=运行日期（月度场景按日核对用）
    scene_name = '国内部平台处业务通报自助取数'   # 场景中文名称（邮件标题/正文展示，不体现需求代码编码）
    message_keys = ('summary_message',)   # process() 交付 messages 中用于邮件正文的消息键
    # 落盘命名：表<序号>_<报表名>_<报告月YYYYMM>.xls（与模板 sheet 表1~表18 一一对应）
    raw_file_prefix = '表'

    def _download_files_complete(self, data_date):
        """兼容历史目录：18 张源 xls 全部存在时视为下载已完成。"""
        folder = self.scene_dir(data_date)
        ym = '%04d%02d' % resolve_report_month(data_date)
        vars_dict = _month_vars(data_date)
        filenames = []
        for spec in _ORG_TABLE_SPECS:
            no, name, _, _, _, _, _, _ = _render(spec, vars_dict)
            filenames.append('%s%s_%s_%s.xls' % (self.raw_file_prefix, no, name, ym))
        for spec in _FARM_TABLE_SPECS:
            no, name, _, _, _, _ = _render(spec, vars_dict)
            filenames.append('%s%s_%s_%s.xls' % (self.raw_file_prefix, no, name, ym))
        return bool(filenames) and all(
            is_valid_download_file(os.path.join(folder, filename))
            for filename in filenames)

    # ================= 下载 =================

    def download(self, data_date=None):
        """增量下载（P3）：按数据日期目录，目标文件已存在则跳过，不重复下载。

        18 张表逐个走 result → export 两段请求（result 建立导出依赖的会话状态，
        未查询直接 export 可能拿到空表）；单表失败重试 _DOWNLOAD_RETRY 次，
        仍失败则向上抛出（供调度层邮件预警，需求书 4.1）。

        返回 'success'（本次有实际下载）或 'skipped'（全部文件已存在，未下载）。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info(f'201 下载跳过：18 张文件均已存在且有效，data_date={data_date}')
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        ym = '%04d%02d' % resolve_report_month(data_date)
        vars_dict = _month_vars(data_date)
        downloaded = False

        slog.info(
            f'201 下载开始：data_date={data_date} report_month={ym} folder={folder}')
        slog.info(f'201 打开机构量收分析入口页：{_ORG_ENTRY}')
        _web().open(SERVER_BASE + _ORG_ENTRY)
        for spec in _ORG_TABLE_SPECS:
            no, name, base, jsfs, sd_start, sd_end, tjrq_start, tjrq_end = _render(spec, vars_dict)
            target = os.path.join(folder, '表%s_%s_%s.xls' % (no, name, ym))
            if is_valid_download_file(target):
                slog.info(f'201 机构表跳过：表{no} {name}')
                continue
            slog.info(
                f'201 机构表开始：表{no} {name} '
                f'statisticsDate={sd_start}~{sd_end} '
                f'tjrq={tjrq_start}~{tjrq_end}')
            form = dict(_ORG_FIXED)
            form.update({
                'baseProductNo': base,
                'baseProductName': _base_product_name(base),
                'jsfs': jsfs,
                'statisticsDateStart': sd_start, 'statisticsDateEnd': sd_end,
                'tjrqStart': tjrq_start, 'tjrqEnd': tjrq_end,
            })
            result_extra = _org_result_extra(data_date, tjrq_start, tjrq_end)
            self._download_two_step(_ORG_RESULT, _ORG_EXPORT, form, target,
                                   '表%s（%s）' % (no, name),
                                   result_extra=result_extra)
            slog.info(f'201 机构表完成：表{no} {name} -> {target}')
            downloaded = True

        slog.info(f'201 打开农产品统计入口页：{_FARM_ENTRY}')
        _web().open(SERVER_BASE + _FARM_ENTRY)
        for spec in _FARM_TABLE_SPECS:
            no, name, tjrq_start, tjrq_end, sd_start, sd_end = _render(spec, vars_dict)
            target = os.path.join(folder, '表%s_%s_%s.xls' % (no, name, ym))
            if is_valid_download_file(target):
                slog.info(f'201 农产品表跳过：表{no} {name}')
                continue
            slog.info(
                f'201 农产品表开始：表{no} {name} '
                f'statisticsDate={sd_start}~{sd_end} '
                f'tjrq={tjrq_start}~{tjrq_end}')
            form = dict(_FARM_FIXED)
            form.update({
                'statisticsDateStart': sd_start, 'statisticsDateEnd': sd_end,
                'tjrqStart': tjrq_start, 'tjrqEnd': tjrq_end,
            })
            # 农产品导出参数走 query string（result 页 exportForm 原样），POST body 为空
            self._download_farm(form, target, '表%s（%s）' % (no, name))
            slog.info(f'201 农产品表完成：表{no} {name} -> {target}')
            downloaded = True

        status = 'success' if downloaded else 'skipped'
        slog.info(f'201 下载完成：status={status}')
        return status

    def _download_two_step(self, result_path, export_path, form, target, label,
                           result_extra=None):
        """通用两段式导出：POST result（查询）→ POST export（导出），失败重试。

        机构量收模块：result 与 export 参数基本一致。result 额外带 buOrgCode、
        页面查询用的日/月/年日期字段，并按 HTML multi-select 发送重复字段；
        export 额外带 count，且多选值使用逗号字符串。
        """
        result_form = dict(form)
        result_form.update(result_extra or {})
        result_form['buOrgCode'] = _BU_ORG_CODE
        result_form['baseProductNo'] = _as_repeated_form_value(
            result_form.get('baseProductNo'))
        result_form['jsfs'] = _as_repeated_form_value(result_form.get('jsfs'))
        export_form = dict(form)
        export_form.update({'count': '31'})
        for attempt in range(1, _DOWNLOAD_RETRY + 1):
            try:
                slog.info(
                    f'{label} 下载尝试：attempt={attempt}/{_DOWNLOAD_RETRY}，'
                    f'步骤1 POST result={result_path}')
                page_request('POST', result_path, form=result_form)
                slog.info(f'{label} 步骤2 POST export={export_path}')
                content = page_request('POST', export_path, form=export_form)
                save_file(target, content)
                slog.info(f'{label} 下载保存成功：{target}')
                return
            except DownloadResponseError as exc:
                # 已确认是登录页/无效文件，不属于临时网络异常；整个场景立即失败，
                # 不再重试当前表，也不继续下载后续表。
                slog.error(
                    f'{label} 发现无效下载响应，立即终止：{exc}\n'
                    f'{traceback.format_exc()}')
                raise RuntimeError(
                    '%s 下载响应无效，已终止后续下载：%s' % (label, exc)) from exc
            except Exception as exc:
                slog.warning(
                    f'{label} 下载异常：attempt={attempt}/{_DOWNLOAD_RETRY} '
                    f'error={exc}')
                if attempt >= _DOWNLOAD_RETRY:
                    slog.error(
                        f'{label} 下载最终失败：{exc}\n{traceback.format_exc()}')
                    raise RuntimeError(
                        '%s 下载失败（已重试 %d 次）：%s' % (label, _DOWNLOAD_RETRY, exc))
        raise RuntimeError('%s 下载失败：未知异常' % label)

    def _download_farm(self, form, target, label):
        """农产品导出：result 走 POST body，export 参数放在 query string（body 为空）。"""
        result_form = dict(form)
        # result 页还会提交与统计月份同步的 monthdate 区间；export URL 不带该字段。
        result_form.update({
            'monthdateStart': form['tjrqStart'],
            'monthdateEnd': form['tjrqEnd'],
        })
        # 录制中的 queryForm 是多选框，真实 result 请求体为两个同名字段：
        # baseProductNo=11312&baseProductNo=11510；page_request(doseq=True)负责展开。
        result_form['baseProductNo'] = list(_FARM_BASE_PRODUCT_NOS)
        for attempt in range(1, _DOWNLOAD_RETRY + 1):
            try:
                slog.info(
                    f'{label} 下载尝试：attempt={attempt}/{_DOWNLOAD_RETRY}，'
                    f'步骤1 POST result={_FARM_RESULT}')
                page_request('POST', _FARM_RESULT, form=result_form)
                params = {k: form.get(k, '') for k in _FARM_EXPORT_SHELL}
                params.update({
                    'baseProductNo': form['baseProductNo'],
                    'tjrqStart': form['tjrqStart'], 'tjrqEnd': form['tjrqEnd'],
                    'statisticsDateStart': form['statisticsDateStart'],
                    'statisticsDateEnd': form['statisticsDateEnd'],
                    'statisticsLevel': form['statisticsLevel'],
                    'statisticsType': form['statisticsType'],
                    'reportType': form['reportType'],
                    'customerType': form['customerType'],
                })
                slog.info(
                    f'{label} 步骤2 POST export={_FARM_EXPORT}（参数走 query string）')
                content = page_request('POST', _FARM_EXPORT, params=params)
                save_file(target, content)
                slog.info(f'{label} 下载保存成功：{target}')
                return
            except DownloadResponseError as exc:
                # 已确认是登录页/无效文件，不属于临时网络异常；整个场景立即失败，
                # 不再重试当前表，也不继续下载后续表。
                slog.error(
                    f'{label} 发现无效下载响应，立即终止：{exc}\n'
                    f'{traceback.format_exc()}')
                raise RuntimeError(
                    '%s 下载响应无效，已终止后续下载：%s' % (label, exc)) from exc
            except Exception as exc:
                slog.warning(
                    f'{label} 下载异常：attempt={attempt}/{_DOWNLOAD_RETRY} '
                    f'error={exc}')
                if attempt >= _DOWNLOAD_RETRY:
                    slog.error(
                        f'{label} 下载最终失败：{exc}\n{traceback.format_exc()}')
                    raise RuntimeError(
                        '%s 下载失败（已重试 %d 次）：%s' % (label, _DOWNLOAD_RETRY, exc))
        raise RuntimeError('%s 下载失败：未知异常' % label)

    # ================= 报表（模板填充） =================

    def _generate_report(self, folder, data_date):
        """报表钩子：18 张表数据填入模板，产出通报 xlsx。

        输出：<数据目录>/国内部平台处业务通报_<Y>年<M>月.xlsx；
        返回 {'output_path', 'messages'}，由基类 process() 写入 processed.flag
        并与 send_mail 交接。
        """
        year, month = resolve_report_month(data_date)
        template_dir = default_template_dir(self.task_id)
        return generate_report(data_folder=folder, template_dir=template_dir,
                               data_year=year, data_month=month)

    def _mail_title(self, data_date):
        """邮件标题：业务通报 + 报告月。"""
        y, m = resolve_report_month(data_date)
        return '%d年%d月份国内部平台处业务通报' % (y, m)

    def _mail_attachments(self, folder, data_date):
        """只发送最终通报模板，避免幂等重试时退化成18张原始表。"""
        output = (self.process_result or {}).get('output_path')
        if output and os.path.isfile(output):
            return [output]
        year, month = resolve_report_month(data_date)
        expected = os.path.join(
            folder, '%s_%d年%d月.xlsx' % (Gn32HandlerReport.OUTPUT_PREFIX, year, month))
        if os.path.isfile(expected):
            return [expected]
        if os.path.isdir(folder):
            candidates = sorted(
                filename for filename in os.listdir(folder)
                if filename.startswith('%s_' % Gn32HandlerReport.OUTPUT_PREFIX)
                and filename.endswith('.xlsx'))
            if candidates:
                return [os.path.join(folder, candidates[0])]
        return []


def _base_product_name(base_product_no):
    """基础产品编码 → 平台期望的 baseProductName 文本（录制实测值）。

    '11312,11510' → '国内快递包裹(11312)国内电商标快(11510)'
    """
    names = {'11312': '国内快递包裹', '11510': '国内电商标快'}
    return ''.join('%s(%s)' % (names.get(code, code), code)
                   for code in base_product_no.split(',') if code)


def _as_repeated_form_value(value):
    """把逗号分隔的多选值转换为 HTML form 的重复字段值。

    page_request() 使用 urlencode(..., doseq=True)，因此返回列表后会生成：
    ``baseProductNo=11312&baseProductNo=11510``。空值仍保持单个空字段，
    与录制中的“未选择”表单行为一致。
    """
    if isinstance(value, (list, tuple)):
        return list(value)
    if not value:
        return ''
    return [item for item in str(value).split(',') if item]


def _org_result_extra(data_date, tjrq_start, tjrq_end):
    """生成机构 result 请求中的页面查询专用字段。

    0903 录制显示：result 额外提交前一日 dateStart/dateEnd、与 tjrq 同步的
    monthdateStart/monthdateEnd，以及上一年度 yeardateStart/yeardateEnd；
    这些字段不进入 export 请求体。
    """
    data_day = _to_date(data_date)
    previous_day = data_day - datetime.timedelta(days=1)
    previous_year = str(data_day.year - 1)
    return {
        'dateStart': previous_day.strftime('%Y-%m-%d'),
        'dateEnd': previous_day.strftime('%Y-%m-%d'),
        'monthdateStart': tjrq_start,
        'monthdateEnd': tjrq_end,
        'yeardateStart': previous_year,
        'yeardateEnd': previous_year,
        # 0903 录制中的 result 表单保留这两个未选择控件的空格值；
        # export 表单则仍使用 _ORG_FIXED 中的空字符串。
        'isWlsx': ' ',
        'isqqj': ' ',
    }


# ============================================================
# 通报生成（模板填充）
#
# 读数据目录下 18 个落盘文件（表<序号>_<报表名>_<报告月>.xls），写入干净模板
# template_GN-32.xlsx 的 表1~表18 sheet，再把「通报呈现」的报告月时间改为
# 上一个自然月（A2=报告月月初 Excel 序列号，C3='<M>月总体'），另存为通报文件。
#
# 中介表 C~P 列是 '=表N!D行' 公式，表1~表14 填数后由Excel自动同步；
# 中介表 Q~T 列由代码按表15~18的省份和总资费直接汇总填值。
#
# 依赖：xlrd / openpyxl（经 scenarios/excel_tool.py 引入，XlsReader 按 magic
# bytes 自动路由 OLE2 真 xls 与 OOXML 伪 xls）。
# ============================================================

class Gn32HandlerReport:
    """18 表 → 模板填充（模板路径按 数据根目录/template/ 契约传入）。"""

    TEMPLATE_NAME = TEMPLATE_NAME
    OUTPUT_PREFIX = '国内部平台处业务通报'

    def __init__(self, template_dir=None, output_dir=None):
        # 缺省模板目录 = 数据根目录/template/：正常路径由 handler（Gn32Handler.
        # _generate_report）按 registry 装配注入的 self.task_id 推导后显式传入；
        # 此处兜底使用本业务自身标识 task_id='201'，「数据根目录」为空时报错。
        self.template_dir = template_dir or default_template_dir('201')
        self.output_dir = output_dir          # None → 业务自行决定默认值
        self.reader = XlsReader()

    def build(self, data_folder, data_year, data_month):
        """填充模板并另存，返回 (输出路径, 汇总消息)。

        18 张源表必须全部存在后才打开并保存模板。表15~18填入原始数据后，
        再按省份汇总总资费并写入中介表 Q~T，确保 processed.flag 不会因为半成品
        报告而被写入。
        """
        sources = {}
        missing = []
        for no in range(1, 19):
            src = _find_table_file(data_folder, no)
            if not src:
                missing.append('表%d' % no)
            else:
                sources[no] = src
        if missing:
            raise FileNotFoundError(
                '201 报告生成中止：18 张源表不完整，缺少 %s；请下载完成后重试。'
                % '、'.join(missing))

        template_path = _resolve_template_path(self.template_dir)
        tpl = XlsxTemplate(template_path).load()

        filled = []
        org_layouts = {}
        for no in range(1, 19):
            sheet_name = '%s%d' % (_SHEET_PREFIX, no)
            layout = _fill_sheet(tpl, sheet_name, sources[no], self.reader)
            if layout is not None:
                org_layouts[no] = layout
            filled.append('表%d' % no)

        _refresh_org_intermediate_formulas(tpl, org_layouts)
        farm_summary = _fill_farm_intermediate(
            tpl, [sources[no] for no in range(15, 19)], self.reader)

        # 通报呈现：报告月时间（A2=报告月月初序列号，C3='<M>月总体'）
        _set_report_month(tpl, data_year, data_month)
        _enable_formula_recalculation(tpl)

        output_dir = self.output_dir or data_folder
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(
            output_dir, '%s_%d年%d月.xlsx' % (self.OUTPUT_PREFIX, data_year, data_month))
        tpl.save(output_path)

        message = '报告月 %d年%d月：已填 %d 张表；表15~18已按省份汇总总资费并写入中介表Q~T（%s）' % (
            data_year, data_month, len(filled), farm_summary)
        return output_path, message


def default_template_dir(task_id=None):
    """模板随包 ``scenarios/gn_32/templates/``。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")



def _resolve_template_path(template_dir):
    """解析201模板路径，兼容标准文件名和P7现有业务原名。"""
    for filename in _TEMPLATE_ALIASES:
        path = os.path.join(template_dir, filename)
        if os.path.isfile(path):
            return path
    expected = '、'.join(os.path.join(template_dir, name) for name in _TEMPLATE_ALIASES)
    raise FileNotFoundError(
        '201 模板文件缺失：请将模板放入模板目录，支持以下任一文件名：%s' % expected)


def _find_table_file(folder, table_no):
    """在目录内找 表<两位序号>_*.xls/.xlsx。"""
    if not os.path.isdir(folder):
        return None
    prefix = '表%02d_' % table_no
    for filename in sorted(os.listdir(folder)):
        if filename.startswith(prefix) and filename.lower().endswith(('.xls', '.xlsx')):
            return os.path.join(folder, filename)
    return None


def _fill_sheet(tpl, sheet_name, src_path, reader):
    """把下载的报表写入模板 sheet，并以源表版式为准同步动态结构。

    模板由人工维护为底表，每次 build 都从该模板重新加载。源表的行列范围、合并
    区域和（OOXML 源表可取得的）单元格样式/行高/列宽均动态同步；源表范围之外
    的模板残留值、样式行列会被移除，避免出现没有表头/没有边框的空白行列。
    表1~14另返回动态表头布局，用于更新中介表 C~P 的公式引用。
    """
    src = reader.open_sheet(src_path, 0)
    ws = tpl.sheet(sheet_name)
    source_ws = getattr(src, '_ws', None)

    # 原始表不是固定版式：先去掉模板可能残留的旧合并，再按本次源表的合并
    # 范围写值，最后恢复源表合并。这样合计行或扩展字段位置变化时不会遮挡数据。
    source_merges = _source_merged_ranges(src) if sheet_name in _DYNAMIC_MERGE_SHEETS else ()
    if sheet_name in _DYNAMIC_MERGE_SHEETS:
        _clear_dynamic_sheet_artifacts(ws)
        for merged_range in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged_range))

    # 清掉模板中超出本次源表范围的旧单元格和行列尺寸。不能用 delete_rows/
    # delete_cols，因为它们会移动通报模板中其它区域；这里仅删除当前数据 sheet
    # 的多余存储单元格，保留源表范围内的模板格式作为真 xls 的兜底样式。
    _clear_sheet_extras(ws, src.nrows, src.ncols)

    for row in range(src.nrows):
        for col in range(src.ncols):
            target = ws.cell(row=row + 1, column=col + 1)
            if isinstance(target, MergedCell):
                continue
            target.value = src.cell_value(row, col)
            if source_ws is not None:
                # 表15~18是 OOXML 伪 .xls，能够直接取得原始单元格样式。跨工作簿
                # 赋值不能直接复用 StyleArray（其中保存的是源工作簿的样式索引），
                # 必须逐项 copy 样式对象，避免样式索引错指到目标工作簿的其它样式。
                source_cell = source_ws.cell(row=row + 1, column=col + 1)
                if source_cell.has_style:
                    _copy_cell_style(target, source_cell)

    if source_ws is not None:
        _copy_source_dimensions(ws, source_ws, src.nrows, src.ncols)

    if sheet_name in _DYNAMIC_MERGE_SHEETS:
        for merged_range in source_merges:
            ws.merge_cells(merged_range)

    if sheet_name in _ORG_SHEETS:
        return _find_org_layout(src, src_path)
    return None


def _clear_dynamic_sheet_artifacts(ws):
    """清除数据页模板中的透视表、筛选器和图形等非源表内容。"""
    # 这些对象属于模板历史遗留，不是下载源表的一部分；如果不清除，openpyxl
    # 可能在保存时继续保留旧的透视缓存或筛选范围，即使单元格已经被覆盖。
    ws._pivots = []
    ws._charts = []
    ws._images = []
    ws.tables.clear()
    ws.auto_filter.ref = None
    ws.auto_filter.filterColumn = []


def _clear_sheet_extras(ws, source_rows, source_cols):
    """删除目标 sheet 超出源表范围的单元格和尺寸定义。"""
    for key, cell in list(ws._cells.items()):
        if cell.row > source_rows or cell.column > source_cols:
            del ws._cells[key]

    for row in list(ws.row_dimensions):
        if row > source_rows:
            del ws.row_dimensions[row]

    for key, dimension in list(ws.column_dimensions.items()):
        try:
            column = column_index_from_string(key)
        except (TypeError, ValueError):
            continue
        if column > source_cols:
            del ws.column_dimensions[key]


def _copy_source_dimensions(ws, source_ws, source_rows, source_cols):
    """复制 OOXML 源表的行高、列宽，保证动态表头的视觉版式一致。"""
    for row in range(1, source_rows + 1):
        source_dimension = source_ws.row_dimensions.get(row)
        if source_dimension is None:
            continue
        target_dimension = ws.row_dimensions[row]
        for attribute in ('height', 'hidden', 'outlineLevel', 'collapsed'):
            if hasattr(source_dimension, attribute):
                setattr(target_dimension, attribute,
                        getattr(source_dimension, attribute))

    # 源表的列宽通常按单列保存；按列逐个复制，避免把模板中超出源表的列宽带过来。
    for col in range(1, source_cols + 1):
        letter = get_column_letter(col)
        source_dimension = source_ws.column_dimensions.get(letter)
        if source_dimension is None:
            continue
        target_dimension = ws.column_dimensions[letter]
        for attribute in (
                'width', 'hidden', 'bestFit', 'outlineLevel', 'collapsed'):
            if hasattr(source_dimension, attribute):
                setattr(target_dimension, attribute,
                        getattr(source_dimension, attribute))


def _copy_cell_style(target, source):
    """跨工作簿复制单元格样式，避免直接复制 StyleArray 的索引。"""
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.protection = copy(source.protection)
    target.number_format = source.number_format
    if hasattr(source, 'quotePrefix'):
        target.quotePrefix = source.quotePrefix
    if hasattr(source, 'pivotButton'):
        target.pivotButton = source.pivotButton


def _source_merged_ranges(src):
    """读取 xlrd/openpyxl 两种源表对象的合并范围，统一转为 Excel 坐标。"""
    merged_cells = getattr(src, 'merged_cells', None)
    if merged_cells is None:
        # XlsReader 对 OOXML 伪 .xls 的适配对象保留底层 worksheet。
        source_ws = getattr(src, '_ws', None)
        merged_cells = getattr(source_ws, 'merged_cells', ()) if source_ws else ()

    ranges = []
    for merged in merged_cells or ():
        if hasattr(merged, 'coord'):
            ranges.append(str(merged.coord))
            continue
        # xlrd: (row_low, row_high, col_low, col_high)，上界为开区间。
        row_low, row_high, col_low, col_high = merged
        start = '%s%d' % (get_column_letter(col_low + 1), row_low + 1)
        end = '%s%d' % (get_column_letter(col_high), row_high)
        ranges.append('%s:%s' % (start, end))
    return tuple(ranges)


def _find_org_layout(sheet, filepath):
    """动态识别表1~14的表头、收入列、省份行和合计行。"""
    aliases = {
        'province': ('省份名称', '省公司名称'),
        'income': ('业务收入(万元)', '业务收入'),
    }
    header_row = None
    columns = {}
    for row in range(min(sheet.nrows, 40)):
        found = {}
        for col in range(sheet.ncols):
            header = _normalise_text(sheet.cell_value(row, col))
            for key, names in aliases.items():
                if header in names and key not in found:
                    found[key] = col
        if len(found) == len(aliases):
            header_row = row
            columns = found
            break
    if header_row is None:
        raise ValueError(
            '201 机构量收表缺少必要表头（省份名称、业务收入(万元)）：%s' % filepath)

    province_rows = defaultdict(list)
    total_row = None
    total_names = {'合计', '总计', '全国'}
    for row in range(header_row + 1, sheet.nrows):
        raw_province = sheet.cell_value(row, columns['province'])
        province_text = _normalise_text(raw_province)
        province_key = _normalise_province(raw_province)
        if province_text in total_names or province_key in total_names:
            total_row = row + 1  # Excel 行号
            continue
        if province_key:
            province_rows[province_key].append(row + 1)  # Excel 行号
    if not province_rows:
        raise ValueError('201 机构量收表未找到省份数据行：%s' % filepath)
    if total_row is None:
        raise ValueError('201 机构量收表未找到合计行：%s' % filepath)
    return {
        'header_row': header_row + 1,
        'income_col': get_column_letter(columns['income'] + 1),
        'province_rows': dict(province_rows),
        'total_row': total_row,
    }


def _org_formula(sheet_no, income_col, source_rows):
    """按实际源表行号生成中介表公式；同省多行时自动 SUM。"""
    refs = ["'表%d'!%s%d" % (sheet_no, income_col, row) for row in source_rows]
    if not refs:
        return '=0'
    if len(refs) == 1:
        return '=%s' % refs[0]
    return '=SUM(%s)' % ','.join(refs)


def _refresh_org_intermediate_formulas(tpl, layouts):
    """按动态源表布局刷新中介表 C~P 公式，避免固定 D 列/固定行号。"""
    if set(layouts) != set(range(1, 15)):
        missing = sorted(set(range(1, 15)) - set(layouts))
        raise ValueError('201 中介表公式刷新缺少表%d布局' % missing[0])
    ws = tpl.sheet('中介表')
    target_provinces, total_row = _find_intermediate_provinces(ws)
    for no in range(1, 15):
        layout = layouts[no]
        source_provinces = layout['province_rows']
        unknown = sorted(key for key in source_provinces if key not in target_provinces)
        if unknown:
            raise ValueError(
                '201 表%d存在模板未配置的省份：%s' % (no, '、'.join(unknown)))
        target_col = 2 + no  # 表1→C，表14→P
        for province_key, target_row in target_provinces.items():
            ws.cell(row=target_row, column=target_col).value = _org_formula(
                no, layout['income_col'], source_provinces.get(province_key, ()))
        ws.cell(row=total_row, column=target_col).value = _org_formula(
            no, layout['income_col'], (layout['total_row'],))


def _set_report_month(tpl, year, month):
    """「通报呈现」报告月时间：A2 = 报告月月初（Excel 序列号），C3 = '<M>月总体'。

    需求书：sheet「通报呈现」第 2 行和第 3 行的时间改为上个月（本月 202606 → 5 月）。
    """
    ws = tpl.sheet('通报呈现')
    ws['A2'].value = _to_excel_serial(datetime.date(year, month, 1))
    ws['C3'].value = '%d月总体' % month


def _enable_formula_recalculation(tpl):
    """要求Excel打开结果文件时重算模板公式。"""
    calculation = getattr(tpl.wb, 'calculation', None)
    if calculation is None:
        return
    calculation.calcMode = 'auto'
    calculation.fullCalcOnLoad = True
    calculation.forceFullCalc = True


def _normalise_text(value):
    """清除表头/名称中的空白及全角括号差异。"""
    if value is None:
        return ''
    return re.sub(r'\s+', '', str(value)).replace('（', '(').replace('）', ')')


def _normalise_province(value):
    """把省份全称归一为可与模板匹配的名称。"""
    text = _normalise_text(value)
    for suffix in ('特别行政区', '维吾尔自治区', '壮族自治区', '回族自治区', '自治区', '省', '市'):
        if text.endswith(suffix):
            text = text[:-len(suffix)]
            break
    return text


def _parse_amount(value, filepath, row_no):
    """解析总资费，兼容数值、千分位文本和空值。"""
    if value is None:
        return Decimal('0')
    text = str(value).strip().replace(',', '').replace('，', '')
    if not text or text in ('-', '—', '--'):
        return Decimal('0')
    try:
        amount = Decimal(text)
    except (InvalidOperation, ValueError):
        raise ValueError(
            '201 农产品表金额无法解析：文件=%s，第%d行，值=%r' %
            (filepath, row_no, value))
    if not amount.is_finite():
        return Decimal('0')
    return amount


def _find_farm_columns(sheet, filepath):
    """从农产品导出表中识别表头行和关键列，不依赖固定列号。"""
    aliases = {
        'province': ('省公司名称', '省份名称'),
        'province_code': ('省公司编号', '省公司编码', '省份编码'),
        'product': ('基础产品名称',),
        'product_code': ('基础产品编码',),
        'amount': ('总资费(元)', '总资费'),
    }
    scan_rows = min(sheet.nrows, 30)
    for row in range(scan_rows):
        found = {}
        for col in range(sheet.ncols):
            header = _normalise_text(sheet.cell_value(row, col))
            for key, names in aliases.items():
                if header in names and key not in found:
                    found[key] = col
        if 'province' in found and 'product' in found and 'amount' in found:
            return row, found
    raise ValueError(
        '201 农产品表缺少必要表头（省公司名称、基础产品名称、总资费(元)）：%s' % filepath)


def _farm_product_key(product_name, product_code=''):
    """只保留需求指定的两个基础产品。"""
    name = _normalise_text(product_name)
    code = _normalise_text(product_code)
    if re.match(r'^\d+\.0+$', code):
        code = code.split('.', 1)[0]
    if '国内快递包裹' in name or code == '11312':
        return '11312'
    if '国内电商标快' in name or code == '11510':
        return '11510'
    return ''


def _read_farm_totals(filepath, reader):
    """读取一张农产品表，按省份合并两产品总资费。"""
    sheet = reader.open_sheet(filepath, 0)
    header_row, columns = _find_farm_columns(sheet, filepath)
    totals = defaultdict(lambda: Decimal('0'))
    province_names = {}
    total_names = {'合计', '总计', '全国'}
    for row in range(header_row + 1, sheet.nrows):
        province_name = sheet.cell_value(row, columns['province'])
        product_name = sheet.cell_value(row, columns['product'])
        province_text = _normalise_text(province_name)
        province_key = _normalise_province(province_name)
        if not province_key or province_text in total_names:
            continue
        product_code = (
            sheet.cell_value(row, columns['product_code'])
            if 'product_code' in columns else '')
        product_key = _farm_product_key(product_name, product_code)
        if not product_key:
            continue
        province_names[province_key] = str(province_name).strip()
        totals[province_key] += _parse_amount(
            sheet.cell_value(row, columns['amount']), filepath, row + 1)
    return totals, province_names


def _find_intermediate_provinces(ws):
    """读取中介表省份行，返回 {归一化省名: 行号} 和全国合计行。"""
    rows = {}
    total_row = None
    data_start = 5
    for row in range(1, ws.max_row + 1):
        header = _normalise_text(ws.cell(row=row, column=2).value)
        if header in ('省份名称', '省公司名称'):
            data_start = row + 1
            break
    for row in range(data_start, ws.max_row + 1):
        first = _normalise_text(ws.cell(row=row, column=1).value)
        second = _normalise_text(ws.cell(row=row, column=2).value)
        if first in ('全国', '合计', '总计') or second in ('全国', '合计', '总计'):
            total_row = row
            continue
        province = second or first
        key = _normalise_province(province)
        if key:
            rows[key] = row
    if total_row is None:
        raise ValueError('201 模板中介表缺少“全国/合计”行')
    if not rows:
        raise ValueError('201 模板中介表缺少省份数据行')
    return rows, total_row


def _fill_farm_intermediate(tpl, farm_paths, reader):
    """将表15~18总资费汇总后写入中介表 Q~T，返回汇总说明。"""
    if len(farm_paths) != 4:
        raise ValueError('201 表15~18源文件数量错误：期望4张，实际%d张' % len(farm_paths))
    ws = tpl.sheet('中介表')
    province_rows, total_row = _find_intermediate_provinces(ws)
    column_totals = []
    for filepath in farm_paths:
        totals, province_names = _read_farm_totals(filepath, reader)
        unknown = sorted(key for key in totals if key not in province_rows)
        if unknown:
            display = [province_names.get(key, key) for key in unknown]
            raise ValueError(
                '201 农产品表存在模板未配置的省份：%s；文件=%s' %
                ('、'.join(display), filepath))
        total = Decimal('0')
        column = 17 + len(column_totals)  # Q、R、S、T分别对应表15~表18
        for province_key, row in province_rows.items():
            raw_amount = totals.get(province_key, Decimal('0'))
            ws.cell(row=row, column=column).value = float(raw_amount / Decimal('10000'))
            total += raw_amount
        ws.cell(row=total_row, column=column).value = float(total / Decimal('10000'))
        column_totals.append(total)
    ws.cell(row=total_row, column=2).value = '全国'
    return 'Q～T四列已写入，合计行=全国'


def _to_excel_serial(d):
    """date → Excel 日期序列号（1900 日期系统，基线 1899-12-30）。"""
    return (d - _EXCEL_EPOCH).days


def generate_report(data_folder, template_dir=None, data_year=None, data_month=None):
    """报表生成入口：18 张表填入模板并另存（模板目录缺省按 default_template_dir 兜底推导）。

    Args:
        data_folder: 数据文件夹（数据根目录/<task_id>/<数据日期>/，含 18 个 xls 源文件）。
        template_dir: 可选模板目录；缺省按 数据根目录/template/ 契约推导
            （数据根目录 为空时 default_template_dir 抛出指明该参数缺失的错误）。
        data_year / data_month: 报告月（= 数据日期的上一自然月）。

    Returns:
        dict: {
            'output_path': 输出 xlsx 绝对路径（<data_folder>/国内部平台处业务通报_<Y>年<M>月.xlsx），
            'messages':    生成消息文本 dict（summary_message，供 send_mail 正文组装），
        }
    """
    scene = Gn32HandlerReport(template_dir=template_dir, output_dir=data_folder)
    output_path, message = scene.build(data_folder, data_year, data_month)
    return {'output_path': output_path, 'messages': {'summary_message': message}}


# ============================================================
# 待办（TODO / 待验证清单）
#
# 1. [待验证] 表③⑤⑪（跨月区间）请求体中日期字段的实际形状（推断为 202601 形式）。
# 2. [待验证] 农产品 export 的 baseProductNo：保存 HTML 快照残留 11210，正确为 11312。
# 3. [待验证] 农产品 export 参数放 query string（本实现）与放 POST body 是否都可用。
# 4. [待验证] 机构量收表不同日期口径下返回列数是否稳定为 5 列（模板存量为 8 列）。
# ============================================================
