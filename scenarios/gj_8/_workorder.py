# -*- coding: utf-8 -*-
"""国际业务部 · 国内段时限质量通报：数据下载 + 报表生成 handler（"一个场景 = 一个文件"）。

在已登录页面内用 webClient.execute_script 发起同源 fetch 直连，按文档
docs/场景七-数据下载实现方案.md 的请求链与标准命名下载三界面 9 个报表文件；
报表生成读取已下载 xls 源文件，套 数据根目录/template/ 下人工放置的
模板 xlsx，产出 {'output_path', 'messages'}，与下载逻辑同驻本文件
（跨场景通用 Excel 工具收敛为 scenarios/excel_tool.py）。

统一契约（方案 §4）frequency_hit / resolve_data_date / download / process /
mark_ready / is_ready / send_mail 已由 base.HandlerBase 固化：日期/目录推导、
process→send_mail 交接（self.process_result）与邮件组装均走基类，本文件只实现
场景专属差异——download 三界面请求链 与 _generate_report。
注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）唯一来源是 registry.py 绑定表，装配时以构造参数
注入实例，本文件不声明任何注册元数据。
"""

import datetime
import fnmatch
import os
import zipfile

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.download import (
    SERVER_BASE,
    is_valid_download_file,
    page_request,
    save_file,
)
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader, XlsxTemplate
from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase, _to_date


def _web():
    from packages.webdriver import webClient

    return webClient


# 界面一的入口与导出端点（相对路径，IP 统一由 SERVER_BASE 拼接）
_ENTRY1 = '/kpi-web/a/transquality/kpicountpkpdeparttimelinessinternational/tolist'
_EXPORT1 = '/kpi-web/a/transquality/kpicountpkpdeparttimelinessinternational/exportCity'

# 界面二的入口与两个端点（先 toorg2 再 exportorg3）
_ENTRY2 = '/kpi-web/a/transquality/intimedelivered3gj/tolist'
_TOORG2 = '/kpi-web/a/transquality/intimedelivered3gj/toorg2'
_EXPORTB = '/kpi-web/a/transquality/intimedelivered3gj/exportorg3'

# 界面三的入口与两个端点（先 result 再 export）
_ENTRY3 = '/report-intl-web/a/reportIntl/mailinnerlimit/list'
_RESULT = '/report-intl-web/a/reportIntl/mailinnerlimit/result'
_EXPORTX = '/report-intl-web/a/reportIntl/mailinnerlimit/export'

# 默认数据日期推导偏移：T−2（运行日期 - 2 天，见 base.resolve_data_date）
_DEFAULT_OFFSET_DAYS = 2


def default_template_dir(task_id=None):
    """模板目录：随 ``sudi_rpa`` 包分发（``scenarios/gj_8/templates/``），避免前置机另放丢失。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")


class Gj8Handler(HandlerBase):
    """继承 HandlerBase 统一契约，仅实现场景专属差异（download 请求链 + 报表钩子）。

    注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）由 registry.py 绑定表登记并在装配时注入实例，
    本类不声明注册元数据；下列仅为场景业务配置常量。
    """

    # ---- 业务配置常量 ----
    default_offset_days = _DEFAULT_OFFSET_DAYS   # T−2：数据日期推导偏移
    scene_name = '国内段时限质量通报'   # 场景中文名称（邮件标题/正文展示，不体现需求代码编码）
    # process() 交付 messages 中用于邮件正文的消息键（本文件 generate_report 保留的消息文本）
    message_keys = ('proc_message', 'shouji_message', 'tuotou_message', 'tuotou_final_message')
    raw_zip_prefix = '原始数据'   # 原始 xls 打包 zip 文件名前缀（zip=原始数据-<8位数据日期>.zip，沿用 OUTPUT_PREFIX 类属性写法，非注册信息）

    def _download_files_complete(self, data_date):
        """兼容历史目录：9 个源 xls 全部存在时视为下载已完成。"""
        folder = self.scene_dir(data_date)
        D = _to_date(data_date).strftime('%Y%m%d')
        filenames = (
            *(f'收寄及时率_{D}_{name}.xls' for name in ('总体逾限', '国际特快', '普通邮件')),
            *(f'及时妥投率(按机构汇总)_{D}_{name}.xls'
              for name in ('总体逾限', '国际特快', '普通邮件')),
            *(f'国际邮件国内处理局时限_{D}_{name}.xls'
              for name in ('总体逾限', '国际特快', '普通邮件')),
        )
        return all(
            is_valid_download_file(os.path.join(folder, filename))
            for filename in filenames
        )

    def download(self, data_date=None):
        """增量下载（P3）：按数据日期目录，逐文件"已存在则跳过"，不重复下载。

        返回 'success'（本次有实际下载）或 'skipped'（全部文件已存在，未下载任何文件）。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('107 下载跳过：文件已完整存在，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        d = _to_date(data_date)
        D = d.strftime('%Y%m%d')      # 8 位：下载 xls 文件名与界面三 query 用（保持原样）
        D_ = d.strftime('%Y-%m-%d')   # yyyy-MM-dd：界面一/二 query 用
        prev_monday = d - datetime.timedelta(days=d.weekday() + 7)
        week_start = prev_monday.strftime('%Y%m%d')
        week_end = (prev_monday + datetime.timedelta(days=6)).strftime('%Y%m%d')
        last_month = (d.replace(day=1) - datetime.timedelta(days=1)).strftime('%Y%m')

        slog.info('107 下载开始：data_date=%s folder=%s', data_date, folder)
        downloaded_1, skipped_1 = _interface1(folder, D, D_)
        slog.info('107 界面1完成：downloaded=%d skipped=%d', downloaded_1, skipped_1)
        downloaded_2, skipped_2 = _interface2(folder, D, D_)
        slog.info('107 界面2完成：downloaded=%d skipped=%d', downloaded_2, skipped_2)
        downloaded_3, skipped_3 = _interface3(folder, D, week_start, week_end, last_month)
        slog.info('107 界面3完成：downloaded=%d skipped=%d', downloaded_3, skipped_3)
        downloaded = downloaded_1 + downloaded_2 + downloaded_3
        skipped = skipped_1 + skipped_2 + skipped_3
        status = 'skipped' if (downloaded == 0 and skipped > 0) else 'success'
        slog.info('107 下载完成：status=%s downloaded=%d skipped=%d',
                    status, downloaded, skipped)
        return status

    def _generate_report(self, folder, data_date):
        """报表钩子：按 数据根目录/template/ 推导模板目录并调用 generate_report。

        模板目录 = 流程参数「数据根目录」+ 'template'；
        「数据根目录」为空时 default_template_dir 抛出明确指出该参数缺失的错误。
        输出：数据目录内 国内段指标通报-<8位数据日期>.xlsx；
        返回 {'output_path', 'messages'}，由基类 process() 写入 processed.flag 并与 send_mail 交接。
        """
        template_dir = default_template_dir(self.task_id)
        return generate_report(data_folder=folder, template_dir=template_dir)

    def _mail_attachments(self, folder, data_date):
        """附件口径：通报 xlsx（存在时）+ 原始数据 zip（9 个 xls 打包，已存在则复用）。

        通报 xlsx 定位优先级保持现状：process() 交接的 output_path 存在且 isfile 用之；
        否则按前缀 '国内段指标通报-' + '.xlsx' 扫描数据目录取排序第 1 个；仍不存在则
        不附通报（允许附件只有 zip）。zip = 数据目录/原始数据-<8位数据日期>.zip，与通报
        xlsx 同目录、同一 8 位日期（_to_date(data_date).strftime('%Y%m%d')，与 download()
        内 xls 文件名、报表 resolve_date 的 yyyy-MM-dd→8 位归一化同源）；zip 已存在直接
        复用，不存在时打包数据目录内全部 .xls（arcname=basename 平铺，标准库 zipfile）；
        数据目录内无 .xls 或打包失败则不生成 zip 也不加入附件。
        不再回退基类"全部 xls 清单"逻辑（base.HandlerBase._mail_attachments 保留不动）。
        """
        attachments = []
        output = (self.process_result or {}).get('output_path')
        if not (output and os.path.isfile(output)) and os.path.isdir(folder):
            candidates = sorted(f for f in os.listdir(folder)
                                if f.startswith('国内段指标通报-') and f.endswith('.xlsx'))
            if candidates:
                output = os.path.join(folder, candidates[0])
        if output and os.path.isfile(output):
            attachments.append(output)

        zip_path = os.path.join(
            folder, '%s-%s.zip' % (self.raw_zip_prefix,
                                   _to_date(data_date).strftime('%Y%m%d')))
        if os.path.isfile(zip_path) or self._build_raw_zip(folder, zip_path):
            attachments.append(zip_path)
        return attachments

    def _build_raw_zip(self, folder, zip_path):
        """把数据目录内全部 .xls 平铺打包为 zip（arcname=basename），成功返回 True。

        数据目录不存在或目录内无 .xls 时不生成 zip 并返回 False；
        打包异常时清理半成品 zip 并返回 False（zip 生成成功才允许进入附件列表）。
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


def _save(folder, filename, base64_content):
    """把 base64 写到 目录/文件名（调用前已确认目标文件不存在）。"""
    save_file(os.path.join(folder, filename), base64_content)


def _interface1(folder, D, D_):
    """收寄及时率：exportCity 导出；逐文件已存在则跳过（P3），返回 (下载数, 跳过数)。"""
    slog.info('107 界面1开始：收寄及时率，date=%s', D_)
    _web().open(SERVER_BASE + _ENTRY1)
    base = {
        'provinceCode': '', 'cityCode': '', 'countyCode': '', 'orgCode': '',
        'baseProductCode': '', 'postExpress': '', 'countWeek': '', 'week': '',
        'countYear': '', 'countMonth': '', 'count_cycle': '3',
        'serviceScope': '', 'pkpCollFrequency': '',
        'count_date_start': D_, 'count_date_end': D_,
        'countType': '2', 'isEliminate': '0', 'pkpSource': '',
    }
    combos = [
        ('EYB,PCL,LET,EMS', '总体逾限'),
        ('EMS', '国际特快'),
        ('EYB,PCL,LET', '普通邮件'),
    ]
    downloaded = 0
    skipped = 0
    for combo, name in combos:
        filename = f'收寄及时率_{D}_{name}.xls'
        if is_valid_download_file(os.path.join(folder, filename)):
            slog.info('107 界面1跳过：%s（文件已存在且有效）', filename)
            skipped += 1
            continue
        params = dict(base)
        params['kpiTypeCode'] = combo
        slog.info('107 界面1下载开始：%s，kpiTypeCode=%s', filename, combo)
        base64_content = page_request('GET', _EXPORT1, params=params)
        _save(folder, filename, base64_content)
        slog.info('107 界面1下载成功：%s', filename)
        downloaded += 1
    return downloaded, skipped


def _interface2(folder, D, D_):
    """及时妥投：每组先 toorg2 再 exportorg3；逐文件已存在则跳过（P3），返回 (下载数, 跳过数)。"""
    slog.info('107 界面2开始：及时妥投率，date=%s', D_)
    _web().open(SERVER_BASE + _ENTRY2)
    toorg2_base = {
        'provinceCode': '', 'cityCode': '', 'countyCode': '', 'orgCode': '',
        'count_cycle': '3', 'countDate': D_, 'reservedFields4': D_,
        'countLevel': '1', 'kpiTypeCode': '',
        'dlvCollFrequency': '', 'dlvServiceScope': '', 'dlvType': '2',
        'isFrequencyStatic': '0', 'baseProductCode': '', 'postExpress': '',
        'isEliminate': '0', 'pkp_service_scope': '', 'isForward': '0',
    }
    export_base = {
        'pageNo': '1', 'pageSize': '100',
        'provinceCode': '', 'cityCode': '', 'countyCode': '', 'orgCode': '',
        'countMonth': '', 'countYear': '', 'countWeek': '',
        'countDate': D_, 'reservedFields4': D_, 'kpiTypeCode': '',
        'dlvCollFrequency': '', 'dlvServiceScope': '', 'dlvType': '2',
        'isFrequencyStatic': '0', 'baseProductCode': '', 'postExpress': '',
        'isEliminate': '0', 'pkp_service_scope': '', 'isForward': '0',
    }
    combos = [
        # 总体 = EMS,EYB,PCL,LET（业务方更正，勿用留空）
        ('EMS,EYB,PCL,LET', '总体逾限'),
        ('EMS', '国际特快'),
        ('EYB,PCL,LET', '普通邮件'),
    ]
    downloaded = 0
    skipped = 0
    for combo, name in combos:
        filename = f'及时妥投率(按机构汇总)_{D}_{name}.xls'
        if is_valid_download_file(os.path.join(folder, filename)):
            slog.info('107 界面2跳过：%s（文件已存在且有效）', filename)
            skipped += 1
            continue
        toorg2_params = dict(toorg2_base)
        toorg2_params['kpiTypeCode'] = combo
        slog.info('107 界面2查询开始：%s，kpiTypeCode=%s', filename, combo)
        page_request('POST', _TOORG2, params=toorg2_params)
        export_params = dict(export_base)
        export_params['kpiTypeCode'] = combo
        slog.info('107 界面2导出开始：%s', filename)
        base64_content = page_request('POST', _EXPORTB, params=export_params)
        _save(folder, filename, base64_content)
        slog.info('107 界面2下载成功：%s', filename)
        downloaded += 1
    return downloaded, skipped


def _interface3(folder, D, week_start, week_end, last_month):
    """国际邮件国内处理局时限：每组先 result（带 workSectName）再 export（不带）；逐文件已存在则跳过（P3），返回 (下载数, 跳过数)。"""
    slog.info('107 界面3开始：国际邮件国内处理局时限，date=%s', D)
    _web().open(SERVER_BASE + _ENTRY3)
    combos = [
        ('EMS,EYB,PCL,UX,UR', '总体逾限', '1'),
        ('EMS', '国际特快', None),
        ('EYB,PCL,UX,UR', '普通邮件', None),
    ]
    downloaded = 0
    skipped = 0
    for combo, name, isAll in combos:
        filename = f'国际邮件国内处理局时限_{D}_{name}.xls'
        if is_valid_download_file(os.path.join(folder, filename)):
            slog.info('107 界面3跳过：%s（文件已存在且有效）', filename)
            skipped += 1
            continue
        result_form = {
            'workSect': combo,
            'workSect1': '',
            'provinceCode': '', 'cityCode': '', 'countyCode': '', 'orgCode': '',
            'routeLevel': '', 'ieType': 'E', 'DWM': 'day',
            'beginDate': D, 'endDate': D,
            'weekbeginDate': week_start, 'weekendDate': week_end,
            'monthbeginDate': last_month, 'monthendDate': last_month,
            # workSectName 用 list 以便 urlencode 重复键，行数 = 组合.split(',') 个数
            'workSectName': combo.split(','),
        }
        slog.info('107 界面3查询开始：%s，workSect=%s', filename, combo)
        page_request('POST', _RESULT, form=result_form)

        export_form = {
            'provinceCode': '', 'cityCode': '', 'countyCode': '', 'orgCode': '',
            'workSect': combo, 'DWM': 'day',
            'beginDate': D, 'endDate': D,
            'weekbeginDate': week_start, 'weekendDate': week_end,
            'monthbeginDate': last_month, 'monthendDate': last_month,
            'ieType': 'E', 'workSect1': '', 'routeLevel': '',
        }
        if isAll:
            export_form['isAll'] = isAll  # 总体必带 isAll=1，特快/普通不带
        slog.info('107 界面3导出开始：%s', filename)
        base64_content = page_request('POST', _EXPORTX, form=export_form)
        _save(folder, filename, base64_content)
        slog.info('107 界面3下载成功：%s', filename)
        downloaded += 1
    return downloaded, skipped


# ============================================================
# 报表生成
#
# 读取5个xls源文件（时限表×3 + 收寄表×1 + 妥投表×1），计算处理逾限、
# 解车封车缺失、收寄逾限、投递逾限共6类排名，生成通报消息，填入
# 数据根目录/template/ 下人工放置的模板 xlsx，输出
# <数据目录>/国内段指标通报-<8位数据日期>.xlsx。
#
# 依赖：xlrd、openpyxl（经 scenarios/excel_tool.py 引入）。
# ============================================================

class Gj8Report:
    """
    国内段时限质量通报（报表生成类，RPA 集成入口 generate_report 使用）。

    同文件 handler 侧为 `Scenario107`（数据下载/调度 handler），本类仅负责
    报表生成。不依赖 scenarios/report/base.py 的 ScenarioBase/ScenarioRegistry
    装饰器框架：路径管理/文件发现/日期解析/输出命名等可选工具方法按原语义
    内联（文件发现 fnmatch、日期解析 XlsReader、模板路径按
    数据根目录/template/ 契约由调用方传入，缺省按 default_template_dir
    兜底推导），场景内部逻辑（读什么、算什么、怎么填模板）不变。
    """

    name = 'GJ-8：国内段时限质量通报'
    file_patterns = {
        'shixian_all': '*时限*总体逾限*',
        'shixian_ems': '*时限*国际特快*',
        'shixian_gen': '*时限*普通邮件*',
        'shouji':     '*收寄及时率*总体逾限*',
        'tuotou':     '*及时妥投率*总体逾限*',
    }

    # 时限表列索引
    COL_PROVINCE = 1
    COL_ORG = 4
    COL_12_24H = 12
    COL_OVER_24H = 14
    COL_JIECHE_RATE = 17
    COL_JIECHE_MISSING = 18
    COL_FENGCHE_RATE = 19
    COL_FENGCHE_MISSING = 20

    # 收寄表列索引
    COL_CITY = 1
    COL_YULAN_TOTAL = 13
    COL_TIMELINESS = 14

    # 妥投率表列索引
    COL_PROV = 0
    COL_CITY2 = 1
    COL_COUNTY = 2
    COL_ORG_CODE = 3
    COL_ORG_NAME = 4
    COL_TOTAL_DENOM = 11
    COL_YULAN = 16

    THRESHOLD = 10
    SHOUJI_TIMELINESS_MAX = 0.98  # 收寄及时率≥98%不展示
    MUNICIPALITIES = {'北京市', '上海市'}
    TEMPLATE_NAME = 'template_GJ-8.xlsx'
    OUTPUT_PREFIX = '国内段指标通报'

    def __init__(self, template_dir=None, output_dir=None):
        # 缺省用包内 templates/；也可显式传入 template_dir 覆盖
        self.template_dir = template_dir or default_template_dir()
        self.output_dir = output_dir          # None → 场景自行决定默认值
        self.reader = XlsReader()             # 可用可不用
        self.date_str = ''
        self.date_cn = '日期未知'
        self.date_dash = '日期未知'            # yyyy-MM-dd：邮件正文消息日期（xlsx 单元格仍用 date_cn 中文）
        self._cell_messages = {}              # xlsx 合并单元格消息（日期保留中文业务原样）

    # ====== 原 report/base.py 可选工具方法（内联，不再依赖报表框架） ======

    @classmethod
    def discover(cls, file_list):
        """
        按 file_patterns 匹配文件列表。
        返回 {逻辑名: 文件名} 或 None（匹配不完整）。
        """
        matched = {}
        for key, pattern in cls.file_patterns.items():
            for f in file_list:
                if fnmatch.fnmatch(f, pattern):
                    matched[key] = f
                    break
        return matched if len(matched) == len(cls.file_patterns) else None

    def resolve_files(self, data_folder):
        """
        发现文件并拼绝对路径。
        返回 {逻辑名: 绝对路径}，匹配失败抛 FileNotFoundError。
        """
        file_list = os.listdir(data_folder)
        matched = self.discover(file_list)
        if not matched:
            raise FileNotFoundError(
                f"[{self.name}] 未匹配到所需文件。模式={self.file_patterns}\n"
                f"文件夹内容={file_list}")
        return {k: os.path.join(data_folder, v) for k, v in matched.items()}

    def resolve_date(self, folder_name, fallback_filename=None):
        """从文件夹名提取日期，回退到源文件名。结果存 self.date_str（8位）/ date_cn / date_dash。"""
        ds = XlsReader.extract_date_from_folder(folder_name)
        if (not ds or len(ds) != 8) and fallback_filename:
            fd = XlsReader.extract_date_from_filename(fallback_filename)
            if len(fd) == 8:
                ds = fd
        self.date_str = ds
        self.date_cn = XlsReader.format_date_cn(ds) if ds and len(ds) == 8 else '日期未知'
        self.date_dash = XlsReader.format_date_dash(ds) if ds and len(ds) == 8 else self.date_cn

    def build_output_path(self, filename, fallback_dir=None):
        """
        拼输出文件完整路径。
        output_dir 优先；为 None 时用 fallback_dir；都没有取当前目录。
        """
        out_dir = self.output_dir or fallback_dir or os.getcwd()
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir, exist_ok=True)
        return os.path.join(out_dir, filename)

    def template_path(self, template_name=None):
        """拼模板完整路径。"""
        return os.path.join(self.template_dir, template_name or self.template_name)

    # ==================================================
    # 场景主逻辑（框架不约束内部结构，全部自行编写）
    # ==================================================
    def run(self, data_folder):
        print("=" * 60)
        print(f"{self.name}")
        print("=" * 60)
        print(f"数据文件夹: {data_folder}")

        files = self.resolve_files(data_folder)
        for k, v in files.items():
            print(f"  {k}: {os.path.basename(v)}")
        print()

        self.resolve_date(os.path.basename(data_folder),
                         fallback_filename=os.path.basename(next(iter(files.values()))))

        print("[1/3] 读取源数据...")
        data = self._read_data(files)

        print("[2/3] 计算处理...")
        results = self._process(data)
        # [RPA 集成] 保留生成结果（proc_message 等消息文本），供 send_mail 正文组装
        self.last_results = results

        if self.date_str and len(self.date_str) == 8:
            out_name = f"{self.OUTPUT_PREFIX}-{self.date_str}.xlsx"
        else:
            out_name = f"{self.OUTPUT_PREFIX}.xlsx"
        # [RPA 集成] 输出到数据文件夹内（原脚本为数据文件夹父目录）：
        # 便于 send_mail 附件定位与状态 file_path 记录（见 R6 任务对接说明）
        output_path = self.build_output_path(out_name,
                                             fallback_dir=data_folder)

        print("[3/3] 填充模板...")
        self._fill_template(results, output_path)

        print(f"\n输出文件: {output_path}")
        print("=" * 60)
        return output_path

    # ---------- 内部：数据读取 ----------
    def _read_data(self, files):
        shixian_all = self._read_shixian(files['shixian_all'])
        shixian_ems = self._read_shixian(files['shixian_ems'])
        shixian_gen = self._read_shixian(files['shixian_gen'])
        shouji = self._read_shouji(files['shouji'])
        tuotou, total_yulan = self._read_tuotou(files['tuotou'])
        print(f"  全网投递逾限总量: {int(total_yulan)} 件")
        return {
            'shixian_all': shixian_all, 'shixian_ems': shixian_ems,
            'shixian_gen': shixian_gen, 'shouji': shouji,
            'tuotou': tuotou, 'total_yulan': total_yulan,
        }

    def _read_shixian(self, filepath):
        """时限表：数据从R4(index4)起，跳过末行汇总。"""
        sh = self.reader.open_sheet(filepath, 0)
        rows = []
        for r in range(4, sh.nrows - 1):
            org_raw = str(sh.cell_value(r, self.COL_ORG)).strip()
            if not org_raw or org_raw == '-':
                continue
            rows.append({
                'province': str(sh.cell_value(r, self.COL_PROVINCE)).strip(),
                'org': XlsReader.clean_org_name(org_raw),
                'over_12h': XlsReader.parse_number(sh.cell_value(r, self.COL_12_24H))
                            + XlsReader.parse_number(sh.cell_value(r, self.COL_OVER_24H)),
                'jieche_missing': XlsReader.parse_number(sh.cell_value(r, self.COL_JIECHE_MISSING)),
                'jieche_rate': XlsReader.parse_percent(sh.cell_value(r, self.COL_JIECHE_RATE)),
                'fengche_missing': XlsReader.parse_number(sh.cell_value(r, self.COL_FENGCHE_MISSING)),
                'fengche_rate': XlsReader.parse_percent(sh.cell_value(r, self.COL_FENGCHE_RATE)),
            })
        return rows

    def _read_shouji(self, filepath):
        """收寄表：数据从R6(index6)起。"""
        sh = self.reader.open_sheet(filepath, 0)
        rows = []
        for r in range(6, sh.nrows):
            city = str(sh.cell_value(r, self.COL_CITY)).strip()
            if not city or city == '合计':
                continue
            rows.append({
                'city': city,
                'yulan': XlsReader.parse_number(sh.cell_value(r, self.COL_YULAN_TOTAL)),
                'timeliness': XlsReader.parse_percent(sh.cell_value(r, self.COL_TIMELINESS)),
            })
        return rows

    def _read_tuotou(self, filepath):
        """妥投率表：合计行R5(index4)，数据从R6(index5)起。"""
        sh = self.reader.open_sheet(filepath, 0)
        total_yulan = XlsReader.parse_number(sh.cell_value(4, self.COL_YULAN))
        rows = []
        for r in range(5, sh.nrows):
            province = str(sh.cell_value(r, self.COL_PROV)).strip()
            if not province or province == '合计':
                continue
            rows.append({
                'province': province,
                'city': str(sh.cell_value(r, self.COL_CITY2)).strip(),
                'county': str(sh.cell_value(r, self.COL_COUNTY)).strip(),
                'org_code': str(sh.cell_value(r, self.COL_ORG_CODE)).strip(),
                'org_name': str(sh.cell_value(r, self.COL_ORG_NAME)).strip(),
                'total': XlsReader.parse_number(sh.cell_value(r, self.COL_TOTAL_DENOM)),
                'yulan': XlsReader.parse_number(sh.cell_value(r, self.COL_YULAN)),
            })
        return rows, total_yulan

    # ---------- 内部：计算 ----------
    def _process(self, data):
        TH = self.THRESHOLD
        shixian_all = data['shixian_all']
        shouji = data['shouji']
        tuotou = data['tuotou']
        total_yulan = data['total_yulan']

        # 6类排名
        proc_all = self._top(shixian_all, 'over_12h', 6)
        proc_ems = self._top(data['shixian_ems'], 'over_12h', 6)
        proc_gen = self._top(data['shixian_gen'], 'over_12h', 6)

        jieche = [(d['org'], d['jieche_missing'], 1 - d['jieche_rate'], d['province'])
                  for d in shixian_all if d['jieche_missing'] >= TH]
        jieche.sort(key=lambda x: -x[1]); jieche = jieche[:5]

        fengche = [(d['org'], d['fengche_missing'], 1 - d['fengche_rate'], d['province'])
                   for d in shixian_all if d['fengche_missing'] >= TH]
        fengche.sort(key=lambda x: -x[1]); fengche = fengche[:5]

        shouji_rank = [(d['city'], d['yulan'], d['timeliness'])
                       for d in shouji
                       if d['yulan'] >= TH and d['timeliness'] < self.SHOUJI_TIMELINESS_MAX]
        shouji_rank.sort(key=lambda x: -x[1]); shouji_rank = shouji_rank[:10]

        tuotou_city = self._tuotou_city_rank(tuotou)
        tuotou_org = self._tuotou_org_rank(tuotou)

        # 省份映射 + 表头省份列表（表头口径：纯省份名）
        prov_map = self._build_province_map(tuotou)
        proc_provinces = self._header_provinces(proc_all, key_idx=0, prov_idx=2)
        shouji_provinces = self._header_provinces(shouji_rank, key_idx=0, prov_map=prov_map)
        tuotou_provinces = self._header_provinces(tuotou_city, key_idx=0, prov_idx=3)

        # 邮件正文消息日期 = yyyy-MM-dd（date_dash）；xlsx 合并单元格消息保留中文日期（date_cn），
        # 同一批数据在生成处拆分两套日期串（见 _fill_template 使用 _cell_messages）
        self._cell_messages = self._gen_messages(
            self.date_cn, proc_all, jieche, fengche, shouji_rank,
            prov_map, total_yulan, tuotou_org, tuotou_city)
        mail_messages = self._gen_messages(
            self.date_dash, proc_all, jieche, fengche, shouji_rank,
            prov_map, total_yulan, tuotou_org, tuotou_city)
        return {
            'proc_rank_all': proc_all, 'proc_rank_ems': proc_ems,
            'proc_rank_gen': proc_gen, 'proc_provinces': proc_provinces,
            'jieche_rank': jieche, 'fengche_rank': fengche,
            'shouji_rank': shouji_rank, 'shouji_provinces': shouji_provinces,
            'tuotou_city_rank': tuotou_city, 'tuotou_org_rank': tuotou_org,
            'tuotou_provinces': tuotou_provinces,
            'proc_message': mail_messages['proc_message'],
            'shouji_message': mail_messages['shouji_message'],
            'tuotou_message': mail_messages['tuotou_message'],
            'tuotou_final_message': mail_messages['tuotou_final_message'],
            'total_yulan': total_yulan,
        }

    def _top(self, data, key, n):
        flt = [(d['org'], d[key], d['province']) for d in data if d[key] >= self.THRESHOLD]
        flt.sort(key=lambda x: -x[1])
        return flt[:n]

    def _tuotou_city_rank(self, tuotou):
        groups = {}
        for d in tuotou:
            gk = d['county'] if d['city'] in self.MUNICIPALITIES else d['city']
            fk = (gk, d['province'])
            if fk not in groups:
                groups[fk] = {'yulan': 0, 'total': 0}
            groups[fk]['yulan'] += d['yulan']
            groups[fk]['total'] += d['total']
        res = [(n, v['yulan'], 1 - v['yulan'] / v['total'] if v['total'] > 0 else 0, p)
               for (n, p), v in groups.items()]
        res = [r for r in res if r[1] >= self.THRESHOLD]
        res.sort(key=lambda x: -x[1])
        return res[:10]

    def _tuotou_org_rank(self, tuotou):
        groups = {}
        for d in tuotou:
            c = d['org_code']
            if c not in groups:
                groups[c] = {'province': d['province'], 'org_name': d['org_name'], 'yulan': 0}
            groups[c]['yulan'] += d['yulan']
        res = [(v['province'], c, v['org_name'], v['yulan'])
               for c, v in groups.items() if v['yulan'] >= self.THRESHOLD]
        res.sort(key=lambda x: -x[3])
        return res[:10]

    # ---------- 省份归并与格式化 ----------
    #
    # 显示口径（客户多轮确认后的最终规则）：
    #   表头标题行   —— 纯省份名，如「广东省、浙江省」
    #   消息正文     —— 省份（明细），如「广东省（广州市、深圳市）」
    #   直辖市       —— 明细与省份同名时省略括号，如「北京市」而非「北京市（北京市）」
    #
    # 调用约定：三个方法的参数签名一致：
    #   ranking  排名列表，每项为元组，如 (org, yulan, province) 或 (city, yulan, rate, prov)
    #   key_idx  明细标签（城市/机构）在元组中的下标
    #   prov_idx 省份在元组中的下标（时限表/妥投表自带省份列时使用）
    #   prov_map 城市→省份映射（收寄表没有省份列，需要查妥投表构建的映射）
    #   prov_idx 与 prov_map 二选一：给了 prov_idx 直接按下标取省份，
    #   否则用 prov_map 查（查不到时把标签本身当作省份）

    def _build_province_map(self, tuotou):
        """从妥投明细构建 城市→省份 映射（收寄表无省份列，靠它查省份）。"""
        m = {}
        for d in tuotou:
            if d['city'] and d['province'] and d['city'] not in m:
                m[d['city']] = d['province']
        return m

    def _group_by_province(self, ranking, key_idx, prov_idx=None, prov_map=None):
        """核心归并：按省份归并排名项，保持排名出现顺序。

        返回 [(省份, [明细...]), ...]，明细去重保序。
        """
        groups, order = {}, []
        for item in ranking:
            label = item[key_idx]
            if prov_idx is not None:
                prov = item[prov_idx]
            elif prov_map is not None:
                prov = prov_map.get(label, label)
            else:
                prov = label
            if not prov:
                continue
            if prov not in groups:
                groups[prov] = []
                order.append(prov)
            if label and label not in groups[prov]:
                groups[prov].append(label)
        return [(p, groups[p]) for p in order]

    def _header_provinces(self, ranking, key_idx, prov_idx=None, prov_map=None):
        """表头用：去重保序的纯省份名列表。"""
        return [p for p, _ in self._group_by_province(ranking, key_idx, prov_idx, prov_map)]

    def _detail_provinces(self, ranking, key_idx, prov_idx=None, prov_map=None):
        """消息正文用：省份（明细1、明细2）格式列表。"""
        out = []
        for prov, labels in self._group_by_province(ranking, key_idx, prov_idx, prov_map):
            if labels and all(x == prov for x in labels):
                out.append(prov)          # 直辖市：明细与省份同名，省略括号
            else:
                out.append(f"{prov}（{'、'.join(labels)}）")
        return out

    # ---------- 消息生成 ----------

    def _gen_messages(self, date_text, proc_all, jieche, fengche, shouji_rank,
                      prov_map, total_yulan, tuotou_org, tuotou_city):
        """按日期文本生成四段消息：邮件正文传 date_dash（yyyy-MM-dd），xlsx 单元格传 date_cn（中文）。"""
        return {
            'proc_message': self._gen_proc_msg(proc_all, jieche, fengche, date_text),
            'shouji_message': self._gen_shouji_msg(shouji_rank, prov_map, date_text),
            'tuotou_message': self._gen_tuotou_msg(total_yulan, tuotou_org, date_text),
            'tuotou_final_message': self._gen_tuotou_final_msg(tuotou_city, date_text),
        }

    def _gen_proc_msg(self, proc_rank, jieche, fengche, date_text):
        lines = ["【寄递事业部-国际业务部】",
                 f"{date_text}，全网国内处理局经转国际邮件问题突出省份"]
        if proc_rank:
            parts = self._detail_provinces(proc_rank, key_idx=0, prov_idx=2)
            lines.append(f"  1. 超过12小时逾限突出：{'、'.join(parts)}；")
        else:
            lines.append("  1. 超过12小时逾限突出：无；")
        if jieche:
            parts = self._detail_provinces(jieche, key_idx=0, prov_idx=3)
            lines.append(f"  2. 解车信息缺失突出：{'、'.join(parts)}；")
        else:
            lines.append("  2. 解车信息缺失突出：无；")
        if fengche:
            parts = self._detail_provinces(fengche, key_idx=0, prov_idx=3)
            lines.append(f"  3. 封车信息缺失突出：{'、'.join(parts)}；")
        else:
            lines.append("  3. 封车信息缺失突出：无；")
        lines.append("  请上述省份快速压降逾限邮件，提升信息扫描规范。")
        return '\n'.join(lines)

    def _gen_shouji_msg(self, shouji_rank, prov_map, date_text):
        lines = ["【寄递事业部-国际业务部】", f"{date_text}:"]
        parts = self._detail_provinces(shouji_rank, key_idx=0, prov_map=prov_map)
        lines.append(f"全网收寄逾限突出：{'、'.join(parts)}；")
        return '\n'.join(lines)

    def _gen_tuotou_msg(self, total_yulan, org_rank, date_text):
        lines = [f"{date_text}:", f"全网国际邮件投递逾限量为{int(total_yulan)}件"]
        for p, code, name, yulan in org_rank:
            lines.append(f"{p}{code}{name}揽投部：{int(yulan)}件")
        return '\n'.join(lines)

    def _gen_tuotou_final_msg(self, city_rank, date_text):
        lines = ["【寄递事业部-国际业务部】", f"{date_text}:"]
        parts = self._detail_provinces(city_rank, key_idx=0, prov_idx=3)
        lines.append(f" 投递逾限突出：{'、'.join(parts)}。")
        return '\n'.join(lines)

    # ---------- 内部：模板填充 ----------
    def _fill_template(self, results, output_path):
        path = self.template_path(self.TEMPLATE_NAME)
        tpl = XlsxTemplate(path).load()

        # === Sheet 1: 展示通报-处理 ===
        ws1 = tpl.sheet('展示通报-处理')

        pp = results['proc_provinces']
        tpl.write_cell(ws1, 1, 1, f"处理逾限突出：{'、'.join(pp)}" if pp else "处理逾限突出：无")

        # R3-R8: 3组×6行
        for i in range(6):
            row = 3 + i
            for start_col, rank in ((1, results['proc_rank_all']),
                                    (3, results['proc_rank_ems']),
                                    (5, results['proc_rank_gen'])):
                if i < len(rank):
                    tpl.write_cell(ws1, row, start_col, rank[i][0])
                    tpl.write_cell(ws1, row, start_col + 1, int(rank[i][1]))

        # R9: 解车封车标题（交集按解车排名出现顺序）
        jc_order = []
        for d in results['jieche_rank']:
            if d[3] not in jc_order:
                jc_order.append(d[3])
        fc_set = set(d[3] for d in results['fengche_rank'])
        inter = [p for p in jc_order if p in fc_set]
        tpl.write_cell(ws1, 9, 1,
                       f"解车、封车信息缺失严重：{'、'.join(inter)}"
                       if inter else "解车、封车信息缺失严重：无")

        # R11-R15
        for i in range(5):
            row = 11 + i
            if i < len(results['jieche_rank']):
                o, v, r, _ = results['jieche_rank'][i]
                tpl.write_cell(ws1, row, 1, o)
                tpl.write_cell(ws1, row, 2, int(v))
                tpl.write_cell(ws1, row, 3, r, number_format='0.00%')
            if i < len(results['fengche_rank']):
                o, v, r, _ = results['fengche_rank'][i]
                tpl.write_cell(ws1, row, 4, o)
                tpl.write_cell(ws1, row, 5, int(v))
                tpl.write_cell(ws1, row, 6, r, number_format='0.00%')

        # 合并单元格写入 xlsx 用消息（date_cn 中文日期保留业务原样；邮件正文用 date_dash 版，见 _process）
        tpl.write_merged(ws1, 'A16:F31', self._cell_messages['proc_message'])

        # === Sheet 2: 展示通报-收寄和投递 ===
        ws2 = tpl.sheet('展示通报-收寄和投递 ')

        sp = results['shouji_provinces']
        tpl.write_cell(ws2, 1, 1, f"收寄逾限突出：{'、'.join(sp)}" if sp else "收寄逾限突出：无")

        for i in range(10):
            if i < len(results['shouji_rank']):
                city, yulan, tl = results['shouji_rank'][i]
                tpl.write_cell(ws2, 3 + i, 1, city)
                tpl.write_cell(ws2, 3 + i, 2, int(yulan))
                tpl.write_cell(ws2, 3 + i, 3, tl, number_format='0.00%')

        tpl.write_merged(ws2, 'D2:F12', self._cell_messages['shouji_message'])

        tp = results['tuotou_provinces']
        tpl.write_cell(ws2, 14, 1, f"投递逾限突出：{'、'.join(tp)}" if tp else "投递逾限突出：无")

        for i in range(10):
            if i < len(results['tuotou_city_rank']):
                city, yulan, tl, _ = results['tuotou_city_rank'][i]
                tpl.write_cell(ws2, 16 + i, 1, city)
                tpl.write_cell(ws2, 16 + i, 2, int(yulan))
                tpl.write_cell(ws2, 16 + i, 3, tl, number_format='0.00%')

        tpl.write_merged(ws2, 'D15:F26', self._cell_messages['tuotou_message'])
        tpl.write_merged(ws2, 'A27:F27', self._cell_messages['tuotou_final_message'])

        tpl.save(output_path)
        return output_path


def generate_report(data_folder, template_dir=None):
    """生成通报 xlsx；模板默认取包内 ``scenarios/gj_8/templates/``。

    Args:
        data_folder: 数据日目录（含 9 个 xls 源文件）。
        template_dir: 可选覆盖；缺省 ``default_template_dir()``（随 sudi_rpa 分发）。
    """
    scene = Gj8Report(template_dir=template_dir)
    output_path = scene.run(data_folder)
    messages = dict(getattr(scene, 'last_results', None) or {})
    return {'output_path': output_path, 'messages': messages}
