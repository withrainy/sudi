# -*- coding: utf-8 -*-
"""GJ-9（原 task 108 / 登记册 9-GJ）· 出口LEG2延误总包（滚存预警）下载 + 规范文件整理 handler（"一个场景 = 一个文件"）。

与 scenario107 同构：继承 base.HandlerBase 统一契约，仅实现场景专属差异——
download 两套（EMS/EYB）请求链（复用 infrastructure/download.py 的
page_request/save_file 在已登录页面内发起同源 fetch）与 _generate_report
（读 10 个导出的 CDFV2 真 xls → 用 openpyxl 输出 2 个规范多 sheet xlsx
（Sheet0 留空占位 + Sheet1~5 明细，不引入 xlwt）→ 读规范 xlsx 套模板
template_GJ-9.xlsx（人工放置到 数据根目录/template/）生成通报
预警{MMDD}.xlsx；取值口径移植自外部 场景七八-国际网路处/通报生成.py，>100 标红
FFC7CE/930005）。注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）唯一来源是 registry.py 绑定表，
装配时以构造参数注入实例，本文件不声明任何注册元数据。

请求链（依据外部只读文档 场景八下载说明.md，端点前缀
/report-intl-web/a/reportIntl/importantpackwarn/，SERVER_BASE 由 download.py 提供）：
  GET  /list                          ← 入口页（1 次，两套共用；仅建立会话，不落盘）
  → 按套循环（先 EMS 后 EYB）：
       POST /result                   ← 触发本套查询（导出依赖的会话状态）；仅建立
                                         会话，响应内容不落盘（数据目录只落明细 xls）
       → 5 组明细各：GET 明细页（建立导出状态，HTML 不落盘）+ POST 导出端点
         （CDFV2 真 xls，base64 取回），下载完成立即按套命名落盘
         （两套导出文件名服务端完全相同且不带 EMS/EYB 标识，不能依赖服务端文件名）。

无日期查询参数（滚存口径=查询当下存量）；数据日期 default_offset_days=0 →
为空按基类推导=运行当天，非空即指定；{D}=数据日期 8 位；
目录=数据根目录/<task_id>/<数据日期>/（复用 scene_dir）。
"""

import os
import time
import traceback
import zipfile

import openpyxl

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.download import (
    DownloadResponseError, SERVER_BASE, is_valid_download_file,
    page_request, save_file,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader, XlsxTemplate
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date

def _web():
    from packages.webdriver import webClient
    return webClient

# 默认数据日期推导偏移：T−0（数据日期为空按基类推导=运行当天；无日期参数）
_DEFAULT_OFFSET_DAYS = 0

# 端点前缀（相对路径，IP 统一由 SERVER_BASE 拼接）
_PREFIX = '/report-intl-web/a/reportIntl/importantpackwarn'

# 12 个寄达国家/地区（顺序即 destCountryCode / destCountryName 的一一对应）
_DEST_COUNTRIES = ['AU', 'BR', 'CA', 'DE', 'ES', 'FR', 'GB', 'IT', 'JP', 'KR', 'RU', 'US']
_DEST_COUNTRY_CODE = ','.join(_DEST_COUNTRIES)

# 两套参数：workSect=workSectCode=套名，warnStandard 不同（EMS 12 小时 / EYB 24 小时）
_SETS = (
    ('EMS', '12'),
    ('EYB', '24'),
)

# 5 组明细：明细名（sheet/文件名用）/ GET 明细页端点 / POST 导出端点
_DETAILS = (
    ('互换局未发运', 'exorgwarnnosenddetail', 'exportExOrgWarnNoSenddetail'),
    ('交换站未发运', 'orgwarnnosenddetail', 'exportorgWarnNoSenddetail'),
    ('承运商未接收', 'cysnorecedetail', 'exportcysNoReceDetail'),
    ('承运商未启运', 'cysnoqydetail', 'exportcysNoQyDetail'),
    ('运输未抵达', 'transnoarridetail', 'exporttransNoArriDetail'),
)

# 文件/Sheet 名前缀与 Sheet0 名（下游 通报生成.py 按 Sheet1~5 索引读取，Sheet0 仅空占位）
_FILE_PREFIX = '国际及台港澳重点发运环节滚存预警'
_SHEET0_NAME = _FILE_PREFIX

# 约定：单表下载失败重试 3 次，间隔 1 秒
_MAX_RETRIES = 3
_RETRY_WAIT_SECONDS = 1


class Gj9Handler(HandlerBase):
    """继承 HandlerBase 统一契约，仅实现场景专属差异（download 请求链 + 规范文件整理钩子）。

    注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）由 registry.py 绑定表登记并在装配时注入实例，
    本类不声明注册元数据；下列仅为场景业务配置常量。
    """

    # ---- 业务配置常量 ----
    default_offset_days = _DEFAULT_OFFSET_DAYS   # T−0：数据日期为空按基类推导=运行当天（无日期查询参数）
    scene_name = '出口LEG2延误总包预警通报'   # 场景中文名称（邮件标题/正文展示，不体现需求代码编码）
    # process() 交付 messages 中用于邮件正文的消息键（本文件 _generate_report 保留的消息文本）
    message_keys = ('proc_message',)
    raw_zip_prefix = '原始数据'   # 原始 xls 打包 zip 文件名前缀（zip=原始数据-<8位数据日期>.zip）

    def _download_files_complete(self, data_date):
        """兼容历史目录：EMS/EYB 两套 10 个明细 xls 全部存在时视为下载已完成。"""
        folder = self.scene_dir(data_date)
        D = _to_date(data_date).strftime('%Y%m%d')
        return all(
            is_valid_download_file(
                os.path.join(folder, _raw_filename(D, set_key, detail_name)))
            for set_key, _ in _SETS
            for detail_name, _, _ in _DETAILS
        )

    # ---- 通报文件生成配置（口径移植自外部 场景七八-国际网路处/通报生成.py，已验证勿改）----
    template_name = 'template_GJ-9.xlsx'   # 随包 templates/
    output_prefix = '预警'                    # 通报 xlsx 输出前缀（预警{MMDD}.xlsx，MMDD=8 位数据日期后 4 位）
    # 规范 xlsx Sheet1~5 → 通报取值配置：明细名 / 口岸列(0起) / 取值列(0起) / 口岸名清洗词
    # （sheet1 互换局未发运=件数列，其余=袋数列；互换局表口岸无"交换"后缀用"国际"，其余去"交换"）
    sheet_config = {
        1: {'name': '互换局未发运', 'port_col': 2, 'val_col': 6, 'remove_str': '国际'},
        2: {'name': '交换站未发运', 'port_col': 2, 'val_col': 8, 'remove_str': '交换'},
        3: {'name': '承运商未接收', 'port_col': 2, 'val_col': 8, 'remove_str': '交换'},
        4: {'name': '承运商未启运', 'port_col': 2, 'val_col': 8, 'remove_str': '交换'},
        5: {'name': '运输未抵达',   'port_col': 2, 'val_col': 8, 'remove_str': '交换'},
    }
    # 明细名 → 通报输出列（1 起，D~H；模板表头同列序）
    col_map = {'互换局未发运': 4, '交换站未发运': 5, '承运商未接收': 6,
               '承运商未启运': 7, '运输未抵达': 8}
    # 模板预置口岸顺序（与 template_GJ-9.xlsx Sheet1/Sheet2 的 C 列 R4 起逐行对应）
    ems_ports = ['北京', '成都', '大连', '福州', '广州', '杭州', '哈市', '青岛', '南京',
                 '宁波', '上海', '沈阳', '厦门', '深圳', '威海', '温州', '武汉', '烟台',
                 '义乌', '郑州', '珠海', '长沙', '石庄', '天津', '西安', '苏州', '延吉', '长春']
    eyb_ports = ['北京', '成都', '大连', '东莞', '福州', '广州', '杭州', '宁波', '青岛',
                 '厦门', '上海', '深圳', '沈阳', '威海', '温州', '郑州', '泉州', '武汉',
                 '烟台', '义乌', '长沙', '珠海', '石庄', '黑河', '满洲', '济南', '南京',
                 '重庆', '珲春', '霍尔', '哈市', '二连', '长春']

    # ---- 邮件标题/正文覆写：标题与正文保持一致（不拼接 process messages）----
    def _mail_title(self, data_date):
        """邮件标题：'<场景中文名称>（数据日期 <数据日期>）'，与 _mail_body 返回相同文本。"""
        return '%s（数据日期 %s）' % (self.scene_name, data_date)

    def _mail_body(self, data_date):
        """邮件正文：与 _mail_title 返回相同文本，不再拼接 process messages（proc_message）。"""
        return '%s（数据日期 %s）' % (self.scene_name, data_date)

    def download(self, data_date=None):
        """增量下载（P3）：按数据日期目录，逐文件"已存在则跳过"，不重复下载。

        EMS/EYB 两套各自「POST /result（仅建立导出会话，响应不落盘）→ 5 组明细
        GET 明细页 + POST 导出」；GET 入口页 1 次两套共用；单表下载失败重试 3 次
        （每次重做该明细的 GET 明细页 + POST 导出，/result 已成功建立本套会话状态）；
        数据目录只落 10 个明细 xls。

        返回 'success'（本次有实际下载）或 'skipped'（全部文件已存在，未下载任何文件）。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('108 下载跳过：文件已完整存在，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        D = _to_date(data_date).strftime('%Y%m%d')
        slog.info('108 下载开始：data_date=%s folder=%s', data_date, folder)

        # 入口页（1 次，两套共用；仅建立会话状态，HTML 不落盘；同 107 webClient.open 入口页模式）
        slog.info('108 打开入口页：%s/list', _PREFIX)
        _web().open(SERVER_BASE + _PREFIX + '/list')

        downloaded = 0
        skipped = 0
        for set_key, warn_standard in _SETS:
            slog.info('108 开始处理套：set=%s warnStandard=%s', set_key, warn_standard)
            detail_paths = {
                detail_name: os.path.join(folder, _raw_filename(D, set_key, detail_name))
                for detail_name, _, _ in _DETAILS
            }
            missing = [n for n, p in detail_paths.items()
                       if not is_valid_download_file(p)]
            if not missing:
                # 本套 5 明细全部已存在 → 整套跳过（增量幂等；数据目录只保留 10 个明细 xls，无 HTML）
                slog.info('108 跳过套：set=%s，5 个明细文件均已存在且有效', set_key)
                skipped += len(_DETAILS)
                continue

            # POST /result：触发本套查询并建立导出所需会话状态（两套各自查询导出，
            # 不能查一次导两套）；仅建立会话，响应内容不落盘
            slog.info('108 查询开始：set=%s，POST /result', set_key)
            page_request('POST', _PREFIX + '/result', form=_result_form(set_key, warn_standard))
            slog.info('108 查询完成：set=%s', set_key)

            for detail_name, get_endpoint, export_endpoint in _DETAILS:
                path = detail_paths[detail_name]
                if is_valid_download_file(path):
                    slog.info('108 跳过明细：set=%s detail=%s', set_key, detail_name)
                    skipped += 1
                    continue
                slog.info('108 开始下载明细：set=%s detail=%s', set_key, detail_name)
                _download_detail_with_retry(
                    path, set_key, warn_standard, get_endpoint, export_endpoint)
                downloaded += 1
        status = 'skipped' if (downloaded == 0 and skipped > 0) else 'success'
        slog.info('108 下载完成：status=%s downloaded=%d skipped=%d',
                    status, downloaded, skipped)
        return status

    def _generate_report(self, folder, data_date):
        """报表钩子：先整理 2 个规范 xlsx（Sheet0 空占位 + Sheet1~5 明细），
        再读规范 xlsx → 套模板 → 生成通报 预警{MMDD}.xlsx。

        模板取包内 ``scenarios/gj_9/templates/template_GJ-9.xlsx``；
        明细/规范文件缺失等异常向上抛出（process() 不写 processed.flag 以便重试）。
        返回 {'output_path', 'messages'}，由基类 process() 写入 processed.flag 并与 send_mail 交接。
        """
        D = _to_date(data_date).strftime('%Y%m%d')
        built = []
        for set_key, _ in _SETS:
            built.append(_build_set_xlsx(folder, D, set_key))
        if not built:
            return {'output_path': None, 'messages': {
                'proc_message': '%s：数据目录无可用源文件，未生成规范文件与通报。' % self.scene_name}}
        template_path = os.path.join(
            _default_template_dir(self.task_id), self.template_name)
        notice_path = _generate_notice_xlsx(
            folder, D, template_path,
            self.sheet_config, self.ems_ports, self.eyb_ports,
            self.col_map, self.output_prefix)
        msg = '%s：已生成规范文件 %s，并生成通报文件 %s。' % (
            self.scene_name,
            '、'.join(os.path.basename(p) for p in built),
            os.path.basename(notice_path))
        return {'output_path': notice_path, 'messages': {'proc_message': msg}}

    def _mail_attachments(self, folder, data_date):
        """附件口径：通报 xlsx + 规范 xlsx（两套，存在时）+ 原始数据 zip（10 个 xls 打包，已存在则复用）。

        通报 xlsx = process() 交接的 output_path（存在且 isfile 优先附上，即
        数据目录/预警{MMDD}.xlsx）；再补数据目录前缀扫描
        （'国际及台港澳重点发运环节滚存预警' + '_{D}.xlsx' 后缀）的 2 个规范 xlsx
        （两套同名段不同、均以 8 位日期做后缀，扫描口径精确不误收原始 .xls）。
        zip = 数据目录/原始数据-<8位数据日期>.zip，与 107 同模式：
        已存在直接复用，不存在时打包数据目录内全部 .xls（arcname=basename 平铺，
        标准库 zipfile）；数据目录内无 .xls 或打包失败则不生成 zip 也不加入附件。
        """
        attachments = []
        D = _to_date(data_date).strftime('%Y%m%d')
        included = set()
        output = (self.process_result or {}).get('output_path')
        if output and os.path.isfile(output):
            attachments.append(output)
            included.add(os.path.basename(output))
        if os.path.isdir(folder):
            for f in sorted(os.listdir(folder)):
                if f in included:
                    continue
                if (f.startswith(_FILE_PREFIX)
                        and f.endswith('_%s.xlsx' % D)):
                    attachments.append(os.path.join(folder, f))
        zip_path = os.path.join(
            folder, '%s-%s.zip' % (self.raw_zip_prefix, D))
        if os.path.isfile(zip_path) or self._build_raw_zip(folder, zip_path):
            attachments.append(zip_path)
        return attachments

    def _build_raw_zip(self, folder, zip_path):
        """把数据目录内全部 .xls 平铺打包为 zip（arcname=basename），成功返回 True。

        数据目录不存在或目录内无 .xls 时不生成 zip 并返回 False；
        打包异常时清理半成品 zip 并返回 False（zip 生成成功才允许进入附件列表）。
        与 107 _build_raw_zip 同构（原始文件均为按套命名的 .xls，平铺于数据目录）。
        """
        if not os.path.isdir(folder):
            return False
        xls_files = sorted(f for f in os.listdir(folder)
                           if f.endswith('.xls') and os.path.isfile(os.path.join(folder, f)))
        if not xls_files:
            return False
        try:
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for filename in xls_files:
                    zf.write(os.path.join(folder, filename), arcname=filename)
        except Exception:
            if os.path.isfile(zip_path):
                os.remove(zip_path)
            return False
        return os.path.isfile(zip_path)


# ============================================================
# 下载请求链（两套各自 POST /result → 5 明细 GET+POST 导出）
# ============================================================

def _result_form(set_key, warn_standard):
    """POST /result 的 form body（application/x-www-form-urlencoded）。

    destCountryName 用 list 使 urlencode 重复键：12 个国家逐行重复提交，
    与 destCountryCode 一一对应（同 107 _interface3 的 workSectName list 模式）。
    """
    return {
        'provinceCode': '',
        'workSect': set_key,
        'destCountryCode': _DEST_COUNTRY_CODE,
        'transClass': '',
        'monitorType': '2',
        'destCountryName': list(_DEST_COUNTRIES),
        'workSectCode': set_key,
        'warnStandard': warn_standard,
        'statisticsType': '1',
    }


def _detail_query(set_key, warn_standard):
    """GET 明细页 query 参数（只建立导出所需会话状态；响应 HTML 不落盘）。"""
    return {
        'monitorType': '2',
        'provinceCode': '',
        'workSect': set_key,
        'destCountryCode': _DEST_COUNTRY_CODE,
        'warnStandard': warn_standard,
        'statisticsType': '1',
        'transClass': '',
    }


def _export_form(set_key, warn_standard):
    """POST 导出端点 form body（比 /result 少 destCountryName/workSectCode，多 destOrgCode）。"""
    return {
        'monitorType': '2',
        'provinceCode': '',
        'destCountryCode': _DEST_COUNTRY_CODE,
        'workSect': set_key,
        'warnStandard': warn_standard,
        'statisticsType': '1',
        'transClass': '',
        'destOrgCode': '',
    }


def _download_detail_with_retry(path, set_key, warn_standard, get_endpoint, export_endpoint):
    """下载单个明细：GET 明细页 + POST 导出 → 按套命名立即落盘；失败重试 3 次。

    每次尝试重做「GET 明细页 + POST 导出」（/result 已成功建立本套会话状态，
    不重查）；3 次均失败抛出最后一次异常，由调度层记录（整体运行异常 → 发邮件预警）。
    """
    last_error = None
    for attempt in range(1, _MAX_RETRIES + 1):
        try:
            slog.info('108 明细下载尝试：set=%s detail=%s attempt=%d/%d',
                        set_key, os.path.basename(path), attempt, _MAX_RETRIES)
            # GET 明细页：建立本明细导出所需会话状态（返回 HTML，不落盘）
            slog.info('108 明细步骤1：GET %s', get_endpoint)
            page_request('GET', _PREFIX + '/' + get_endpoint,
                         params=_detail_query(set_key, warn_standard))
            # POST 导出端点：返回 CDFV2 真 xls 的 base64
            slog.info('108 明细步骤2：POST %s', export_endpoint)
            base64_content = page_request(
                'POST', _PREFIX + '/' + export_endpoint,
                form=_export_form(set_key, warn_standard))
            # 下载完成立即按套命名落盘（服务端两套导出文件名相同，不依赖服务端文件名）
            save_file(path, base64_content)
            slog.info('108 明细下载成功：set=%s detail=%s',
                        set_key, os.path.basename(path))
            return
        except DownloadResponseError as e:
            # 登录失效/响应格式错误不是临时网络异常；立即终止整个场景，
            # 不再重试当前表，也不继续后面的明细。
            slog.error('108 明细下载立即终止：set=%s detail=%s error=%s',
                         set_key, os.path.basename(path), e)
            raise RuntimeError(
                '下载响应无效，已终止后续下载：%s' % e) from e
        except Exception as e:
            last_error = e
            slog.warning(
                '108 明细下载异常：set=%s detail=%s attempt=%d/%d error=%s',
                set_key, os.path.basename(path), attempt, _MAX_RETRIES, e)
            if attempt < _MAX_RETRIES:
                time.sleep(_RETRY_WAIT_SECONDS)
    slog.error(
        '108 明细下载最终失败：detail=%s\n%s',
        os.path.basename(path),
        ''.join(traceback.format_exception(
            type(last_error), last_error, last_error.__traceback__))
        if last_error else 'unknown error')
    raise last_error


def _raw_filename(D, set_key, detail_name):
    """原始明细落盘命名：国际及台港澳重点发运环节滚存预警{套}_{明细名}{D}.xls。

    服务端两套导出文件名完全相同（国际及台港澳重点发运环节滚存预警-{明细名}{D}.xls，
    不带 EMS/EYB 标识），故客户端下载完成立即按套加前缀命名落盘，不依赖服务端文件名。
    """
    return '%s%s_%s%s.xls' % (_FILE_PREFIX, set_key, detail_name, D)


def _canonical_filename(D, set_key):
    """规范 xlsx 落盘命名：国际及台港澳重点发运环节滚存预警{套}_{D}.xlsx。"""
    return '%s%s_%s.xlsx' % (_FILE_PREFIX, set_key, D)


# ============================================================
# 规范 xlsx 整理（openpyxl 输出；零新增依赖）
# ============================================================

def _build_set_xlsx(folder, D, set_key):
    """整理单套规范 xlsx：Sheet0 空占位 + Sheet1~5 明细（真 xls 整表复制）。

    Returns:
        str: 输出 xlsx 绝对路径。
    """
    out_path = os.path.join(folder, _canonical_filename(D, set_key))
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = _SHEET0_NAME  # 留空占位：Sheet0 不做汇总，使 5 个明细稳定落在索引 1~5
    for detail_name, _, _ in _DETAILS:
        raw_path = os.path.join(folder, _raw_filename(D, set_key, detail_name))
        _write_detail_sheet(wb, raw_path, '%s-%s' % (_SHEET0_NAME, detail_name))
    wb.save(out_path)
    return out_path


def _write_detail_sheet(wb, path, sheet_name):
    """明细 sheet：读取导出的 CDFV2 真 xls（XlsReader 按内容 magic 路由），整 sheet 逐格复制。

    保留源结构（R1 标题、R2-R3 空、R4 表头、R5 合计、R6 起数据行），
    空单元格不写入，数值保留原样。
    """
    sh = XlsReader.open_sheet(path, 0)
    ws = wb.create_sheet(title=sheet_name)
    for r in range(sh.nrows):
        for c in range(sh.ncols):
            value = sh.cell_value(r, c)
            if value in ('', b'', None):
                continue
            ws.cell(row=r + 1, column=c + 1, value=value)
    return ws


# ============================================================
# 通报文件生成（读规范 xlsx → 套模板 → 预警{MMDD}.xlsx）
# 口径移植自外部 场景七八-国际网路处/通报生成.py Scenario8（已验证，勿改取数）
# ============================================================

def _default_template_dir(task_id=None):
    """模板目录：随 ``sudi_rpa`` 包分发（``scenarios/gj_9/templates/``）。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")


def _aggregate_suite(filepath, sheet_config, col_map):
    """读一个套的规范 xlsx（Sheet1~5 明细）按 口岸×明细名 聚合。

    与既有验证口径一致：明细 sheet 结构 R1 标题 / R4 表头 / R5 合计 / R6 起数据行
    （数据从 index5 起），跳过口岸为 空/'-'/'合计'/'汇总' 的行；
    口岸名按 remove_str 清洗（'国际'/'交换'），值取 件数/袋数 列按口岸累加。
    Returns:
        dict: {口岸名: {明细名: 汇总值, ...}, ...}
    """
    result = {}
    for idx in range(1, 6):
        cfg = sheet_config[idx]
        sh = XlsReader.open_sheet(filepath, idx)
        for r in range(5, sh.nrows):
            port_raw = str(sh.cell_value(r, cfg['port_col'])).strip()
            if not port_raw or port_raw in ('-', '合计', '汇总'):
                continue
            port = XlsReader.clean_port_name(port_raw, cfg['remove_str'])
            val = XlsReader.parse_number(sh.cell_value(r, cfg['val_col']))
            result.setdefault(port, {})
            result[port][cfg['name']] = result[port].get(cfg['name'], 0) + val
    return result


def _fill_ports(tpl, ws, ports, data, col_map, start_row):
    """按模板预置口岸顺序（C 列 R4 起）逐口岸把聚合值 >0 写入对应 D~H 列，无数据留空。"""
    for i, port in enumerate(ports):
        row = start_row + i
        port_data = data.get(port, {})
        for name, col_idx in col_map.items():
            val = port_data.get(name)
            if val is not None and val > 0:
                tpl.write_cell(ws, row, col_idx, val)


def _generate_notice_xlsx(folder, D, template_path, sheet_config,
                          ems_ports, eyb_ports, col_map, output_prefix):
    """生成通报文件：读 EMS/EYB 两个规范 xlsx → 套 template_GJ-9.xlsx。

    模板含 Sheet1（国际EMS，口岸 R4 起）+ Sheet2（国际e邮宝，口岸 R4 起）：
    按模板预置口岸把聚合值填入 D~H 列，值 >100 的单元格标红
    （背景 FFC7CE / 字体 930005，范围=数据区 D~H 列，不动 R3 合计公式行）。
    输出：数据目录/<output_prefix>{MMDD}.xlsx（MMDD = D 后 4 位，对齐 预警0814/0828 命名）。
    Returns:
        str: 通报 xlsx 绝对路径。
    """
    mmdd = D[4:]
    tpl = XlsxTemplate(template_path).load()
    for sheet_name, set_key, ports in (
            ('Sheet1', 'EMS', ems_ports), ('Sheet2', 'EYB', eyb_ports)):
        ws = tpl.sheet(sheet_name)
        filepath = os.path.join(folder, _canonical_filename(D, set_key))
        data = _aggregate_suite(filepath, sheet_config, col_map)
        _fill_ports(tpl, ws, ports, data, col_map, start_row=4)
        tpl.apply_red_marking(ws, 4, 4 + len(ports) - 1, 4, 8, threshold=100)
    out_path = os.path.join(folder, '%s%s.xlsx' % (output_prefix, mmdd))
    tpl.save(out_path)
    return out_path
