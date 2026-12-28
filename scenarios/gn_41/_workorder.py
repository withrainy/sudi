# -*- coding: utf-8 -*-
"""GN-41（原 task 209 / 登记册 41-GN）· 滞留邮件通报。

每周五；统计窗：结束=数据日−1，开始=数据日−30（含两端 30 天）。
手工「数据日期」必须填目标周五；留空取最近周五并幂等。
由旧 scenario209.py 迁入。
"""


import base64
import datetime
from html.parser import HTMLParser
import json
import os
import re
import traceback
from urllib.parse import urlencode

import openpyxl

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError, SERVER_BASE, is_valid_download_file,
    page_request, save_file,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date


def _web():
    from packages.webdriver import webClient
    return webClient


# 端点（report-web2 滞留邮件情况统计模块；IP 统一由 SERVER_BASE 拼接）
_BASE = '/report-web2/a/report/tdgl/bedetainedMailStatistical'
_ENTRY = _BASE + '/list'
_RESULT = _BASE + '/result'
_DETAIL = _BASE + '/detailedMail'
_EXPORT = _BASE + '/detailMailExport'

# 数据日期推导偏移：0（数据日期=运行日期；统计区间由 resolve_stat_range 另行推导）
_DEFAULT_OFFSET_DAYS = 0

# 统计区间：结束 = 数据日期 − 1 天，开始 = 数据日期 − 30 天（含两端共 30 天）
_STAT_END_OFFSET = 1
_STAT_SPAN_DAYS = 30

# 单个表格下载异常重试次数（需求书 4.1：每个表格下载异常后需要尝试三次）
_DOWNLOAD_RETRY = 3

# 项目组合：(文件标签, projectType, projectLevel, oneProjectTypeCode, twoProjectTypeCode)
#   签证          —— 录制实测（2026-09-01）：统签/总部/政务/签证
#   身份证+出入境 —— 录制实测（2026-09-03）：普通/总部/政务/出入境,身份证
_PROJECTS = (
    ('签证', '1', '98', 'XMLX01ZW', 'XMLX01ZW008'),
    ('身份证+出入境', '4', '98', 'XMLX01ZW', ('XMLX01ZW001', 'XMLX01ZW002')),
)

# /result 专用参数（2026-09-03 两个查询条件均已录制）。
# 注意：/result 的表单和 detailedMail/detailMailExport 的表单不是同一组字段。
_RESULT_COMMON = {
    'buOrgCode': '', 'statisticsType': '2', 'specialSigns': '2',
    'statisticsLevel': '00', 'sfxy': '0', 'jdfw': '0',
    'valueAddedServicesCode': '', 'bizProductName': '', 'tctj': '',
    'sfaxm': '1', 'isSeenSign': '0', 'isQuestion': '0', 'reportType': '1',
}

# detailedMail/detailMailExport 共用参数（录制实测值，空串字段按模板原样带，勿随意删除）
_COMMON = {
    'provinceOrgCode': '', 'cityOrgCode': '', 'districtOrgCode': '',
    'statisticsType': '2',        # 固定
    'statisticsLevel': '00',      # 总部
    'drillDownCode': '', 'bizProductNo': '', 'baseProductNo': '', 'sfxy': '',
    'jdfw': '0', 'tctj': '', 'breakType': '', 'valueAddedServicesCode': '',
    'sign': 'Y',
    'oneAbnormalTypeCode': '', 'twoAbnormalTypeCode': '',
    'isSeenSign': '0', 'isQuestion': '0',
    'downKeynoteProjectCode': '', 'drillDownAggreementCustomerNo': '',
}

# 落盘文件名模板（需求书命名）：签证加前缀，身份证+加后缀；{D} = 数据日期 8 位
_FILE_NAME_VISA = '签证-滞留邮件情况统计详情{D}.xls'
_FILE_NAME_IDCIO = '滞留邮件情况统计详情{D}身份证+出入境.xls'

# 加工后的交付文件必须使用 xlsx；原始接口返回仍保留为真 xls，便于重跑和排查。
_RESULT_FILE_NAME_VISA = '签证-滞留邮件情况统计详情{D}.xlsx'
_RESULT_FILE_NAME_IDCIO = '滞留邮件情况统计详情{D}身份证+出入境.xlsx'

# 联调诊断文件：保存查询/详情 HTML 及每次接口的 URL、参数、响应文件和异常。
_REQUEST_LOG_NAME = 'GN-41-请求记录{D}.json'

# 需求和样例均没有给拆分列正式标题，按样例保留空表头；列位置和内容是固定的：
# 原始 Q「滞留机构」、新增 R「机构名称」、新增 S「机构编码」。
_INSTITUTION_NAME_HEADER = ''
_INSTITUTION_CODE_HEADER = ''

# 查询页中用于给明细前 N 行打项目标签的业务名称。查询结果可能使用“出入境”或
# “出入境项目”，解析时两种写法都接受，最终输出统一为需求示例中的标签。
_PROJECT_LABELS = {
    '签证': (('美签', '美签'), ('非美签', '非美签')),
    '身份证+出入境': (('身份证项目', '身份证项目'), ('出入境', '出入境项目')),
}


class _ResultTableParser(HTMLParser):
    """提取 /result 返回 HTML 中的表格单元格。"""

    def __init__(self):
        super(_ResultTableParser, self).__init__(convert_charrefs=True)
        self.tables = []
        self._table_depth = 0
        self._table_id = None
        self._rows = []
        self._row = None
        self._cell = None
        self._cell_colspan = 1

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag == 'table':
            if self._table_depth == 0:
                self._rows = []
                self._table_id = dict(attrs).get('id', '')
            self._table_depth += 1
        elif self._table_depth and tag == 'tr':
            self._row = []
        elif self._table_depth and tag in ('td', 'th') and self._row is not None:
            self._cell = []
            try:
                self._cell_colspan = max(1, int(dict(attrs).get('colspan', '1')))
            except (TypeError, ValueError):
                self._cell_colspan = 1

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ('td', 'th') and self._cell is not None and self._row is not None:
            self._row.append(''.join(self._cell).strip())
            # HTML 表格的合计行用 colspan=3 合并了“序号/项目名称/全国”三列。
            # 展开合并列后，后续“滞留总量”列才能与表头保持同一索引。
            self._row.extend([''] * (self._cell_colspan - 1))
            self._cell = None
            self._cell_colspan = 1
        elif tag == 'tr' and self._row is not None and self._table_depth:
            if self._row:
                self._rows.append(self._row)
            self._row = None
        elif tag == 'table' and self._table_depth:
            self._table_depth -= 1
            if self._table_depth == 0 and self._rows:
                self.tables.append({
                    'id': self._table_id,
                    'rows': self._rows,
                })
                self._table_id = None


def _normalise_text(value):
    """压缩 HTML/Excel 文本中的空白，便于跨页面版本匹配中文字段。"""
    return re.sub(r'\s+', '', str(value or ''))


def _parse_int(value):
    """从查询单元格取非负整数，兼容 1,234、浮点型和带单位文本。"""
    if value is None:
        return None
    text = str(value).replace(',', '').replace('，', '').strip()
    match = re.search(r'(?<!\d)(\d+)(?:\.0+)?(?!\d)', text)
    return int(match.group(1)) if match else None


def _project_code_value(value):
    """将项目编码配置转为详情/导出接口使用的逗号分隔值。"""
    if isinstance(value, (list, tuple)):
        return ','.join(str(item) for item in value)
    return '' if value is None else str(value)


def _decode_page(base64_content):
    """解码 page_request 返回的 Base64 HTML。"""
    if not base64_content:
        return ''
    raw = base64.b64decode(base64_content)
    for encoding in ('utf-8', 'gb18030', 'gbk'):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode('utf-8', errors='replace')


def _split_institution(value):
    """拆出机构名称和末尾括号内的 8 位机构编码。

    例如：福州市化工路揽投部(投递)(35000495) →
    福州市化工路揽投部(投递)、35000495。
    非标准值不猜编码：名称仍保留原值，编码留空。
    """
    raw = '' if value is None else str(value).strip()
    match = re.search(r'[（(](\d{6,12})[）)]\s*$', raw)
    if not match:
        return raw, ''
    return raw[:match.start()].strip(), match.group(1)


def _looks_like_data_row(row, email_col):
    """判断行是否是明细行，避免把空行/合计/尾注消耗项目计数。"""
    if not row:
        return False
    if email_col is not None and email_col < len(row):
        return bool(str(row[email_col]).strip())
    return any(str(value).strip() for value in row)


def _query_summary_from_rows(table_rows, label):
    """从二维表格单元格中解析项目滞留总量。"""
    expected = _PROJECT_LABELS.get(label, ())
    expected_text = tuple((query, output) for query, output in expected)
    header_index = None
    total_col = None
    project_col = None
    for index, row in enumerate(table_rows):
        normalised = [_normalise_text(cell) for cell in row]
        for col, cell in enumerate(normalised):
            if cell == '项目名称' and project_col is None:
                project_col = col
            if '滞留总量' in cell or cell == '滞留量':
                header_index = index
                total_col = col
                break
        if total_col is not None:
            break
    if header_index is None:
        return None

    counts = {}
    total = None
    for row in table_rows[header_index + 1:]:
        normalised = [_normalise_text(cell) for cell in row]
        row_text = ''.join(normalised)
        if '合计' in row_text and total_col < len(row):
            total = _parse_int(row[total_col])
            continue

        # 用“项目名称”这一列匹配，并优先匹配更长的名称，避免“美签”
        # 同时命中“非美签”。只有找不到项目列时才退回整行匹配。
        project_text = (
            normalised[project_col]
            if project_col is not None and project_col < len(normalised)
            else row_text
        )
        for query_name, output_name in sorted(
                expected_text, key=lambda item: len(item[0]), reverse=True):
            if query_name in project_text and total_col < len(row):
                count = _parse_int(row[total_col])
                if count is not None:
                    counts[output_name] = count
                break
    if counts or total is not None:
        # 合计必须来自“合计”行本身；不能用子项目数量之和冒充接口要求的总量。
        return {'total': total, 'labels': counts}
    return None


def _query_summary_from_html(html_text, label):
    """解析 /result POST 返回 HTML 中的合计和项目数量。"""
    parser = _ResultTableParser()
    parser.feed(html_text or '')
    for table in parser.tables:
        if _normalise_text(table.get('id')) != 'contentTable':
            continue
        summary = _query_summary_from_rows(table['rows'], label)
        if summary:
            return summary
    return None


def _summary_error(summary, label):
    """检查查询汇总是否可用于制表；可用返回空串，否则返回原因。"""
    if not summary:
        return '%s /result 返回 HTML 中没有可解析的结果表格' % label
    labels = summary.get('labels') or {}
    names = [output_name for _, output_name in _PROJECT_LABELS.get(label, ())]
    lacking = [] if summary.get('total') is not None else ['合计滞留总量']
    lacking.extend(name for name in names if labels.get(name) is None)
    if lacking:
        return '%s 查询结果表格缺少：%s' % (label, '、'.join(lacking))
    label_total = sum(labels[name] for name in names)
    if summary['total'] != label_total:
        return '%s 查询结果中合计滞留总量与指定项目行数量不一致：合计=%d，项目行合计=%d' % (
            label, summary['total'], label_total)
    return ''


def resolve_stat_range(data_date):
    """数据日期 → 统计日期区间 (start, end)，date 对象。

    口径：结束 = 数据日期 − 1 天（UI 选不了当日），开始 = 数据日期 − 30 天，
    含两端共 30 天。例：数据日期 2026-09-04 →
    (2026-08-05, 2026-09-03)。
    """
    d = _to_date(data_date)
    end = d - datetime.timedelta(days=_STAT_END_OFFSET)
    start = d - datetime.timedelta(days=_STAT_SPAN_DAYS)
    return start, end


class Gn41Handler(HandlerBase):
    """继承 HandlerBase 统一契约，仅实现业务差异。

    注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）由 registry.py 绑定表登记并在装配时注入实例，
    本类不声明注册元数据；下列仅为业务配置常量。
    """

    # ---- 业务配置常量 ----
    default_offset_days = _DEFAULT_OFFSET_DAYS  # 数据日期=运行日期
    scene_name = '滞留邮件通报'   # 场景中文名称（邮件标题/正文展示，不体现需求代码编码）
    message_keys = ('summary_message',)   # process() 交付 messages 中用于邮件正文的消息键

    def _download_files_complete(self, data_date):
        """两个项目的详情 xls 和配套查询结果页都在盘上，才视为下载已完成。"""
        folder = self.scene_dir(data_date)
        D = _to_date(data_date).strftime('%Y%m%d')
        return all(
            self._saved_summary(folder, label, D)
            for label, _, _, _, _ in _PROJECTS
        )

    def is_download_complete(self, data_date):
        """有 downloaded.flag 也要核对文件：制表同时依赖 xls 和查询结果页。"""
        data_date = self._ensure_data_date(data_date)
        return (super(Gn41Handler, self).is_download_complete(data_date)
                and self._download_files_complete(data_date))

    @staticmethod
    def _summary_html_name(label, D):
        return 'GN-41-查询结果-%s-%s.html' % (label, D)

    def _saved_summary(self, folder, label, D):
        """从已落盘的查询结果页恢复项目数量；xls 或查询页缺失、无效时返回 None。

        重跑时用下载当时的数量，不重新查询：平台数据会变，新数量可能与旧 xls 行数不符。
        """
        html_path = os.path.join(folder, self._summary_html_name(label, D))
        if not is_valid_download_file(os.path.join(folder, self._file_name(label, D))):
            return None
        if not os.path.isfile(html_path):
            return None
        with open(html_path, 'r', encoding='utf-8', errors='replace') as stream:
            summary = _query_summary_from_html(stream.read(), label)
        return None if _summary_error(summary, label) else summary

    def __init__(self, *args, **kwargs):
        super(Gn41Handler, self).__init__(*args, **kwargs)
        # download() 解析的查询页结果交给 process() 使用；每次下载开始时重置，
        # 防止注册表中的长生命周期 handler 串用上一次运行的计数。
        self._project_summaries = {}
        self._processing_warnings = []
        self._request_records = []
        self._request_log_path = None

    def _write_request_records(self):
        """立即保存本次运行的接口现场，便于目标环境失败后排查。"""
        if not self._request_log_path:
            return
        with open(self._request_log_path, 'w', encoding='utf-8') as stream:
            json.dump(self._request_records, stream, ensure_ascii=False, indent=2)

    def _record_request(self, folder, D, method, path, params=None, form=None):
        """记录接口请求；form 同时保存结构化字段和实际 urlencode 后的 body。"""
        if not self._request_log_path:
            self._request_log_path = os.path.join(
                folder, _REQUEST_LOG_NAME.format(D=D))
        url = path if str(path).startswith('http') else SERVER_BASE + path
        params = dict(params or {})
        form = dict(form or {})
        if params:
            separator = '&' if '?' in url else '?'
            url = url + separator + urlencode(params, doseq=True)
        record = {
            'method': method.upper(),
            'url': url,
            'params': params,
            'form': form or None,
            'form_body': urlencode(form, doseq=True) if form else None,
            'status': 'started',
            'time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        }
        self._request_records.append(record)
        self._write_request_records()
        slog.info('209 请求开始：%s %s', method.upper(), path)
        return record

    def _finish_request(self, record, response_file=None, response_size=None,
                        response_html_chars=None, error=None):
        """补充请求结果并立即落盘；response_file 保存为绝对路径。"""
        if response_file:
            record['response_file'] = os.path.abspath(response_file)
        if response_size is not None:
            record['response_size_bytes'] = response_size
        if response_html_chars is not None:
            record['response_html_chars'] = response_html_chars
        if error:
            record['status'] = 'failed'
            record['error'] = str(error)
            slog.error('209 请求失败：%s %s error=%s',
                         record['method'], record['url'], error)
        else:
            record['status'] = 'success'
            slog.info('209 请求完成：%s %s', record['method'], record['url'])
        self._write_request_records()

    @staticmethod
    def _save_debug_text(folder, filename, content):
        """保存接口返回的原始文本，不改写 HTML 内容。"""
        path = os.path.join(folder, filename)
        with open(path, 'w', encoding='utf-8', newline='') as stream:
            stream.write(content or '')
        return path

    # ================= 下载 =================

    def download(self, data_date=None):
        """增量下载（P3）：按数据日期目录，目标文件已存在则跳过，不重复下载。

        每个项目走 POST result → GET detailedMail → POST detailMailExport 三段请求；
        详情页 GET 会向会话写入导出所需状态，勿跳过。单份失败重试 _DOWNLOAD_RETRY 次，
        仍失败则向上抛出（供调度层邮件预警，需求书 4.1）。每次运行同时在数据目录
        保存 `209-查询结果-*.html`、`209-详情页-*.html` 和 `209-请求记录*.json`，
        记录实际访问 URL、参数、form body、响应文件和异常。

        返回 'success'（本次有实际下载）或 'skipped'（全部文件已存在，未下载）。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('209 下载跳过：两份项目文件均已存在且有效，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        D = _to_date(data_date).strftime('%Y%m%d')
        self._request_records = []
        self._request_log_path = os.path.join(folder, _REQUEST_LOG_NAME.format(D=D))
        self._write_request_records()
        start, end = resolve_stat_range(data_date)
        slog.info(
            '209 下载开始：data_date=%s statisticsDate=%s~%s folder=%s',
            data_date, start.strftime('%Y-%m-%d'), end.strftime('%Y-%m-%d'), folder)
        common = dict(_COMMON)
        common.update({
            'statisticsDateStart': start.strftime('%Y%m%d'),
            'statisticsDateEnd': end.strftime('%Y%m%d'),
            'tjrqStart': start.strftime('%Y-%m-%d'),
            'tjrqEnd': end.strftime('%Y-%m-%d'),
        })
        result_common = dict(_RESULT_COMMON)
        result_common.update({
            'statisticsDateStart': start.strftime('%Y%m%d'),
            'statisticsDateEnd': end.strftime('%Y%m%d'),
            'tjrqStart': start.strftime('%Y-%m-%d'),
            'tjrqEnd': end.strftime('%Y-%m-%d'),
            'dateStart': start.strftime('%Y-%m-%d'),
            'dateEnd': end.strftime('%Y-%m-%d'),
            # 0903 录制中两个 monthdate 字段均为起始月份；后续月份按同一页面字段口径生成。
            'monthdateStart': start.strftime('%Y-%m'),
            'monthdateEnd': start.strftime('%Y-%m'),
        })

        self._project_summaries = {}
        self._processing_warnings = []
        downloaded = False
        for label, ptype, plevel, one_code, two_code in _PROJECTS:
            slog.info('209 开始处理项目：%s', label)
            target = os.path.join(folder, self._file_name(label, D))
            saved = self._saved_summary(folder, label, D)
            if saved:
                self._project_summaries[label] = saved
                slog.info('209 项目文件跳过：%s -> %s', label, target)
                continue
            # xls 与查询结果页必须是同一次取数；重新查询前先删旧 xls，避免新旧混用。
            if os.path.isfile(target):
                os.remove(target)
            result_form = dict(result_common)
            result_form.update({
                'projectType': ptype, 'projectLevel': plevel,
                'oneProjectTypeCode': one_code, 'twoProjectTypeCode': two_code,
            })
            form = dict(common)
            form.update({
                'projectType': ptype, 'projectLevel': plevel,
                'oneProjectTypeCode': one_code,
                'twoProjectTypeCode': _project_code_value(two_code),
            })
            # 查询页结果用于两个目的：拿真实总量传给导出接口、按项目行数给明细
            # 第一列打标签。查询结果表格读取失败直接中止本次场景。
            # 每个项目都重新打开查询页：第一个项目提交后浏览器已进入 result，
            # 第二个项目不能继续复用上一轮结果页的 queryForm。
            list_record = self._record_request(folder, D, 'GET', _ENTRY)
            try:
                slog.info('209 %s 步骤1：打开查询入口页 %s', label, _ENTRY)
                _web().open(SERVER_BASE + _ENTRY)
                self._finish_request(list_record)
            except Exception as exc:
                self._finish_request(list_record, error=exc)
                slog.error('209 %s 打开查询入口页失败：%s\n%s',
                             label, exc, traceback.format_exc())
                raise RuntimeError('%s /list 页面打开失败：%s' % (label, exc)) from exc
            summary = self._query_project_summary(result_form, label, folder, D)
            self._project_summaries[label] = summary
            slog.info('209 %s 查询完成：total=%s，进入明细导出',
                        label, summary.get('total'))
            self._download_detail(form, target, label, summary=summary,
                                  folder=folder, D=D)
            slog.info('209 项目下载完成：%s -> %s', label, target)
            downloaded = True
        status = 'success' if downloaded else 'skipped'
        slog.info('209 下载完成：status=%s', status)
        return status

    def _file_name(self, label, D):
        """按项目标签取落盘文件名（服务端两份同名，必须按项目区分命名）。"""
        if label == '签证':
            return _FILE_NAME_VISA.format(D=D)
        return _FILE_NAME_IDCIO.format(D=D)

    def _result_file_name(self, label, D):
        """按需求命名取加工后的 xlsx 文件名。"""
        if label == '签证':
            return _RESULT_FILE_NAME_VISA.format(D=D)
        return _RESULT_FILE_NAME_IDCIO.format(D=D)

    def _query_project_summary(self, form, label, folder, D):
        """POST /result 并解析返回的 HTML 汇总表，失败立即中止。"""
        request_record = self._record_request(folder, D, 'POST', _RESULT, form=form)
        html_path = None
        try:
            slog.info('209 %s 步骤2：POST /result 并解析查询结果', label)
            content = page_request('POST', _RESULT, form=form)
            html_text = _decode_page(content)
            html_path = self._save_debug_text(
                folder, self._summary_html_name(label, D), html_text)
            summary = _query_summary_from_html(html_text, label)
        except Exception as exc:
            self._finish_request(request_record, response_file=html_path, error=exc)
            slog.error('209 %s /result 解析失败：%s\n%s',
                         label, exc, traceback.format_exc())
            raise RuntimeError('%s /result HTML 读取或解析失败：%s' % (label, exc)) from exc
        error = _summary_error(summary, label)
        if error:
            self._finish_request(request_record, response_file=html_path, error=error)
            raise RuntimeError(error)
        self._finish_request(
            request_record, response_file=html_path,
            response_size=len(base64.b64decode(content)),
            response_html_chars=len(html_text))
        slog.info('209 %s /result 解析成功：total=%s labels=%s',
                    label, summary['total'], summary.get('labels', {}))
        return summary

    def _download_detail(self, form, target, label, summary=None, folder=None, D=None):
        """两段式导出：GET detailedMail（读取 HTML，不解析）→ POST detailMailExport（响应即 xls）。

        失败重试 _DOWNLOAD_RETRY 次（需求书 4.1）。
        """
        folder = folder or os.path.dirname(target) or '.'
        D = D or 'unknown'
        if not summary or summary.get('total') is None:
            raise RuntimeError('%s 缺少查询结果中的合计滞留总量' % label)
        total_num = summary['total']
        detail_params = dict(form)
        detail_params['count'] = str(total_num)
        export_form = dict(form)
        export_form.update({'reportType': '', 'totalNum': str(total_num)})
        for attempt in range(1, _DOWNLOAD_RETRY + 1):
            slog.info('209 %s 明细下载尝试：attempt=%d/%d totalNum=%s',
                        label, attempt, _DOWNLOAD_RETRY, total_num)
            detail_record = self._record_request(
                folder, D, 'GET', _DETAIL, params=detail_params)
            export_record = None
            detail_path = None
            try:
                slog.info('209 %s 步骤3：GET detailedMail', label)
                detail_content = page_request('GET', _DETAIL, params=detail_params)
                detail_html = _decode_page(detail_content)
                detail_path = self._save_debug_text(
                    folder, 'GN-41-详情页-%s-%s-%d.html' % (label, D, attempt), detail_html)
                if not detail_html.strip():
                    error = 'detailedMail 返回空 HTML'
                    self._finish_request(
                        detail_record, response_file=detail_path, error=error)
                    raise RuntimeError('detailedMail 返回空 HTML')
                self._finish_request(
                    detail_record, response_file=detail_path,
                    response_size=len(base64.b64decode(detail_content)),
                    response_html_chars=len(detail_html))
                export_record = self._record_request(
                    folder, D, 'POST', _EXPORT, form=export_form)
                slog.info('209 %s 步骤4：POST detailMailExport', label)
                content = page_request('POST', _EXPORT, form=export_form)
                saved_path = save_file(target, content)
                self._finish_request(
                    export_record, response_file=saved_path,
                    response_size=len(base64.b64decode(content)))
                slog.info('209 %s 明细文件保存成功：%s', label, saved_path)
                return
            except Exception as exc:
                if detail_record.get('status') == 'started':
                    self._finish_request(
                        detail_record, response_file=detail_path, error=exc)
                if export_record and export_record.get('status') == 'started':
                    self._finish_request(export_record, error=exc)
                if isinstance(exc, DownloadResponseError):
                    # 已确认是登录页/无效文件，不属于临时网络异常；整个场景立即失败，
                    # 不再重试当前项目，也不继续下载后续项目。
                    slog.error('209 %s 发现无效下载响应，立即终止：%s\n%s',
                                 label, exc, traceback.format_exc())
                    raise RuntimeError(
                        '%s 下载响应无效，已终止后续下载：%s' % (label, exc)) from exc
                slog.warning('209 %s 明细下载异常：attempt=%d/%d error=%s',
                               label, attempt, _DOWNLOAD_RETRY, exc)
                if attempt >= _DOWNLOAD_RETRY:
                    slog.error('209 %s 明细下载最终失败：%s\n%s',
                                 label, exc, traceback.format_exc())
                    raise RuntimeError(
                        '%s 下载失败（已重试 %d 次）：%s' % (label, _DOWNLOAD_RETRY, exc))
        raise RuntimeError('%s 下载失败：未知异常' % label)

    # ================= 报表 / 附件 =================

    def _generate_report(self, folder, data_date):
        """把两份原始 xls 加工成需求要求的两份 xlsx 结果表。

        每份结果表均为一个 sheet，保留平台原始标题/表头/数据；表头前新增“项目”
        列，且在原“滞留机构”后新增两个空表头列，分别写入机构名称和机构编码。
        项目行数使用查询结果表格读取的汇总；没有查询汇总时直接报错。
        """
        D = _to_date(data_date).strftime('%Y%m%d')
        start, end = resolve_stat_range(data_date)
        result_paths = []
        processed_names = []
        for label, _, _, _, _ in _PROJECTS:
            raw_name = self._file_name(label, D)
            raw_path = os.path.join(folder, raw_name)
            if not os.path.isfile(raw_path):
                raise FileNotFoundError('209 缺少%s原始导出文件：%s' % (label, raw_path))
            result_name = self._result_file_name(label, D)
            result_path = os.path.join(folder, result_name)
            # 本次没走下载（重跑）时内存里没有数量，从落盘的查询结果页恢复
            summary = (self._project_summaries.get(label)
                       or self._saved_summary(folder, label, D))
            if not summary or summary.get('total') is None:
                raise RuntimeError('%s 没有可用的查询结果汇总，无法生成报表' % label)
            stats = self._process_export(raw_path, result_path, label, summary)
            result_paths.append(result_path)
            processed_names.append('%s（%d 行）' % (result_name, stats['data_rows']))
            if stats['unlabelled_rows']:
                self._processing_warnings.append(
                    '%s 有 %d 行未能写入项目标签；请确认目标环境 list 查询结果结构' % (
                        label, stats['unlabelled_rows']))

        message = '滞留邮件明细已生成 %d 份：%s（统计日期 %s~%s）' % (
            len(result_paths), '、'.join(processed_names),
            start.strftime('%Y-%m-%d'), end.strftime('%Y-%m-%d'))
        if self._processing_warnings:
            message += '\n\n联调提示：' + '；'.join(dict.fromkeys(self._processing_warnings))
        return {'output_path': None, 'messages': {'summary_message': message}}

    def _process_export(self, raw_path, result_path, label, summary):
        """读取一个真 xls 并写入一个可交付 xlsx，返回加工统计。"""
        sheet = XlsReader.open_sheet(raw_path, 0)
        rows = [[sheet.cell_value(row, col) for col in range(sheet.ncols)]
                for row in range(sheet.nrows)]
        header_row, headers = self._find_header_row(rows)
        institution_col = self._find_column(headers, '滞留机构')
        if institution_col is None:
            raise ValueError('%s 原始导出找不到“滞留机构”列：%s' % (label, raw_path))
        project_col = self._find_column(headers, '项目')
        email_col = self._find_column(headers, '邮件号')

        # 以原始表为基准生成输出行：标题和空行整体右移一列，表头/数据按规则插列。
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '滞留邮件明细'
        output_headers = self._output_headers(headers, institution_col, project_col)
        label_plan = self._build_label_plan(label, summary, rows, header_row, email_col)
        data_row_no = 0
        unlabelled_rows = 0
        for row_index, source_row in enumerate(rows):
            if row_index < header_row:
                output_row = source_row if project_col == 0 else [''] + source_row
            elif row_index == header_row:
                output_row = output_headers
            else:
                is_data = _looks_like_data_row(source_row, email_col)
                project_value = self._existing_project_value(source_row, project_col)
                if is_data:
                    project_value = project_value or label_plan.get(data_row_no, '')
                    data_row_no += 1
                    if not project_value:
                        unlabelled_rows += 1
                output_row = self._output_data_row(
                    source_row, headers, institution_col, project_col, project_value)
            for col_index, value in enumerate(output_row, start=1):
                header = output_headers[col_index - 1] if col_index <= len(output_headers) else ''
                ws.cell(row=row_index + 1, column=col_index,
                        value=self._excel_output_value(value, header))

        ws.freeze_panes = 'A%d' % (header_row + 2)
        ws.auto_filter.ref = 'A%d:%s%d' % (
            header_row + 1, openpyxl.utils.get_column_letter(ws.max_column), ws.max_row)
        expected_total = summary.get('total')
        if expected_total is not None and data_row_no != expected_total:
            # 留着这份 xls，重跑会一直跳过下载并在这里失败；删掉让下次重新取数
            os.remove(raw_path)
            raise ValueError(
                '%s 原始 xls 明细行数与 /result 合计不一致：xls=%d，HTML=%d' % (
                    label, data_row_no, expected_total))
        for cell in ws[header_row + 1]:
            cell.font = openpyxl.styles.Font(bold=True)
            cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
        os.makedirs(os.path.dirname(result_path), exist_ok=True)
        wb.save(result_path)
        return {'data_rows': data_row_no, 'unlabelled_rows': unlabelled_rows}

    @staticmethod
    def _find_header_row(rows):
        """定位同时含邮件号和滞留机构的表头，兼容标题前行数变化。"""
        for index, row in enumerate(rows[:20]):
            normalised = [_normalise_text(cell) for cell in row]
            if '滞留机构' in normalised and ('邮件号' in normalised or '项目' in normalised):
                return index, list(row)
        raise ValueError('209 原始导出找不到明细表头（需要“邮件号/项目”和“滞留机构”）')

    @staticmethod
    def _find_column(headers, name):
        target = _normalise_text(name)
        for index, header in enumerate(headers):
            if _normalise_text(header) == target:
                return index
        return None

    @staticmethod
    def _existing_project_value(row, project_col):
        if project_col is None or project_col >= len(row):
            return ''
        value = row[project_col]
        return '' if value is None else str(value).strip()

    @staticmethod
    def _output_headers(headers, institution_col, project_col):
        """构造输出表头；已有项目列时仍只输出一个项目列。"""
        if project_col == 0:
            output = list(headers)
        else:
            output = ['项目'] + list(headers)
        shift = 0 if project_col == 0 else 1
        output_institution_col = institution_col + shift
        output[output_institution_col + 1:output_institution_col + 1] = [
            _INSTITUTION_NAME_HEADER, _INSTITUTION_CODE_HEADER]
        return output

    @staticmethod
    def _output_data_row(source_row, headers, institution_col, project_col, project_value):
        """构造数据行，源“项目”列会被覆盖成按查询计数得到的规范标签。"""
        row = list(source_row)
        if project_col == 0:
            if row:
                row[0] = project_value
            else:
                row = [project_value]
            output_institution_col = institution_col
            output = row
        else:
            output_institution_col = institution_col + 1
            output = [project_value] + row
        raw_institution = output[output_institution_col] if output_institution_col < len(output) else ''
        name, code = _split_institution(raw_institution)
        output[output_institution_col + 1:output_institution_col + 1] = [name, code]
        return output

    @staticmethod
    def _excel_output_value(value, header):
        """将 Excel 日期序列还原为 xlsx 日期，普通数值/文本原样保留。"""
        if value in ('', None):
            return None if value is None else ''
        if _normalise_text(header) in ('收寄时间', '异常环节物流节点时间'):
            if isinstance(value, (int, float)) and 20000 <= value <= 80000:
                return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=value)
        return value

    def _build_label_plan(self, label, summary, rows, header_row, email_col):
        """按查询返回的各项目滞留总量生成“前 N 行”标签计划。"""
        if not summary:
            return {}
        counts = summary.get('labels') or {}
        if not counts:
            return {}
        data_count = sum(
            1 for row in rows[header_row + 1:] if _looks_like_data_row(row, email_col))
        plan = {}
        cursor = 0
        for query_name, output_name in _PROJECT_LABELS.get(label, ()):
            count = counts.get(output_name)
            if count is None:
                continue
            for index in range(count):
                if cursor >= data_count:
                    break
                plan[cursor] = output_name
                cursor += 1
        return plan

    def _mail_attachments(self, folder, data_date):
        """附件优先发送加工后的两份 xlsx，缺失时退回原始 xls 便于排查。"""
        D = _to_date(data_date).strftime('%Y%m%d')
        attachments = []
        for label, _, _, _, _ in _PROJECTS:
            path = os.path.join(folder, self._result_file_name(label, D))
            if os.path.isfile(path):
                attachments.append(path)
        if attachments:
            return attachments
        for label, _, _, _, _ in _PROJECTS:
            path = os.path.join(folder, self._file_name(label, D))
            if os.path.isfile(path):
                attachments.append(path)
        return attachments or super(Gn41Handler, self)._mail_attachments(folder, data_date)

    def _mail_title(self, data_date):
        """邮件标题：滞留邮件通报 + 统计日期区间。"""
        start, end = resolve_stat_range(data_date)
        return '滞留邮件通报（统计日期 %s~%s）' % (
            start.strftime('%Y-%m-%d'), end.strftime('%Y-%m-%d'))


# ============================================================
# 目标环境联调项
#
# 已完成：第一列插入「项目」列；按查询结果表格的各项目滞留总量顺序填充，
#    - 签证：按查询页「美签」「非美签」两行的滞留总量，前 N 条填「美签」，其余填
#      「非美签」（需求书示例：总量 615 条，前 112 条美签）；
#    - 身份证+出入境：按「身份证项目」「出入境」两行的滞留总量同理；表格读取失败
#      直接报错。
# 已完成：「滞留机构」列后插入两列，把「揽投部(号码)」拆为机构名和号码。
#    拆为机构名「武汉市武昌余家头揽投部(投递)」与号码「43007709」。
#    需求/样例列头为空，输出按位置增加 R/S 两列；Q 列保留原始完整值。
# 3. [已补录] 身份证+出入境的 projectType / twoProjectTypeCode 编码
#    （2026-09-03 实测：projectType=4，twoProjectTypeCode=
#    XMLX01ZW001,XMLX01ZW002）。
# 4. [已调整] 总量只从 POST /result 返回的 HTML 结果表解析；HTML 或必需字段读取失败
#    直接抛错，不再使用 99999 或其它查询降级。
# 5. 已完成：保留接口返回的真 xls，同时生成需求命名的 xlsx 交付附件。
# 6. [已确认] 0529、0901、0903 批次均符合“上一自然月同日~数据日前一天”；代码按该口径生成。
#    monthdateStart/monthdateEnd 当前按起始月份生成，已有 0903 请求实测，其他月份待复核。
# 7. [待确认] 运行频率：需求清单表标「每日」、登录信息表标「每周五 14:00」，
#    现按每周五注册（2026-09-02 与业务确认）。
# ============================================================
