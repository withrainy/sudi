# -*- coding: utf-8 -*-
"""GJ-18（原 task 117 / 登记册 18-GJ）· 商业快件直封封发数据自助取数。

模板：``scenarios/gj_18/templates/template_GJ-18.xlsx``。
由旧 scenario117.py 迁入；业务口径保持不变。
"""

import datetime
import os
from copy import copy

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.download import (
    SERVER_BASE, is_valid_download_file, page_request, save_file,
)
def _web():
    from packages.webdriver import webClient
    return webClient

from sudi_rpa.platforms.xinyidai.handler_base import HandlerBase
from sudi_rpa.platforms.xinyidai.handler_base import _to_date
from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader

# 出口商业快件直封统计：入口页与两个端点（相对路径，IP 统一由 SERVER_BASE 拼接）
_ENTRY = '/report-intl-web/a/reportIntl/exportoesykj/list'
_RESULT = '/report-intl-web/a/reportIntl/exportoesykj/result'
_EXPORT = '/report-intl-web/a/reportIntl/exportoesykj/export'

# 数据日期推导偏移：0（数据日期=运行日期；数据月份另行取"上一自然月"，
# 见 resolve_data_month。每月 5 号跑，标题取数日期即当天，与需求书 yyyyMMdd取数 一致）
_DEFAULT_OFFSET_DAYS = 0
_TEMPLATE_NAME = 'template_GJ-18.xlsx'


def _resolve_template_path():
    """模板随包 ``templates/template_GJ-18.xlsx``；缺失时返回 None（报表走兜底建簿）。"""
    packaged = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "templates", _TEMPLATE_NAME)
    return packaged if os.path.isfile(packaged) else None



def resolve_data_month(data_date):
    """``data_date`` = 报告月1号 → (year, month)。

    例：2026-11-01 → (2026, 11)。取数日与报告月解耦，见 ``_pull_stamp``。
    """
    d = _to_date(data_date)
    if d.day != 1:
        raise ValueError(
            'GJ-18 月报数据日必须是报告月1号，收到 %s' % d.isoformat())
    return d.year, d.month


def _pull_stamp(data_date=None):
    """取数日戳：运行当天（重做时也用当天，不沿用报告月1号）。"""
    return datetime.date.today().strftime('%Y%m%d')


class Gj18Handler(HandlerBase):
    """继承 HandlerBase 统一契约，仅实现场景专属差异。

    注册信息（task_id/频率/序号/绑定用户名 username/收件人 recipients）由 registry.py 绑定表登记并在装配时注入实例，
    本类不声明注册元数据；下列仅为场景业务配置常量。
    """

    # ---- 业务配置常量 ----
    default_offset_days = _DEFAULT_OFFSET_DAYS  # 数据日期=运行日期（月度场景按日核对用）
    scene_name = '商业快件直封封发数据自助取数分析'   # 场景中文名称（邮件标题/正文展示，不体现需求代码编码）
    message_keys = ('summary_message',)   # process() 交付 messages 中用于邮件正文的消息键
    # 原始 xls 落盘命名：出口商业快件直封统计_<数据月份YYYYMM>_<取数日D>.xls
    raw_file_prefix = '出口商业快件直封统计'

    def _download_files_complete(self, data_date):
        """兼容历史目录：唯一源 xls 存在时视为下载已完成。"""
        folder = self.scene_dir(data_date)
        year, month = resolve_data_month(data_date)
        D = _pull_stamp(data_date)
        filename = '%s_%s_%s.xls' % (
            self.raw_file_prefix, '%04d%02d' % (year, month), D)
        return is_valid_download_file(os.path.join(folder, filename))


    def download(self, data_date=None):
        """增量下载（P3）：按数据日期目录，目标文件已存在则跳过，不重复下载。

        请求链（录制还原）：GET 入口页 → POST result（触发查询）→ POST export（导出 xls）。
        返回 'success'（本次有实际下载）或 'skipped'（文件已存在，未下载）。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        if self.is_download_complete(data_date):
            slog.info('117 下载跳过：文件已存在且有效，data_date=%s', data_date)
            return 'skipped'
        os.makedirs(folder, exist_ok=True)

        year, month = resolve_data_month(data_date)
        D = _pull_stamp(data_date)                          # 取数日 8 位=运行当天
        ym = '%04d%02d' % (year, month)                     # 报告月 YYYYMM
        filename = '%s_%s_%s.xls' % (self.raw_file_prefix, ym, D)
        target = os.path.join(folder, filename)
        if is_valid_download_file(target):
            slog.info('117 下载跳过：%s（文件已存在且有效）', filename)
            return 'skipped'

        slog.info('117 下载开始：data_date=%s folder=%s target=%s',
                    data_date, folder, target)
        _web().open(SERVER_BASE + _ENTRY)
        slog.info('117 步骤1完成：已打开入口页 %s', _ENTRY)

        # 查询（建立导出依赖的会话状态；参数依据录制值原样构造）
        begin = '%s01' % ym
        end = '%s31' % ym   # 平台用 31 兜底，月末自动截断（录制即如此）
        common = {
            'userProvinceCode': '', 'userCityCode': '', 'userOrgCode': '',
            'qingguanCode': '', 'continentCode': '', 'countryCode': '',
            'destOrgCode': '', 'flightNumber': '',
            'DWM': 'day',
            'beginDate': begin, 'endDate': end,
            'monthbeginDate': ym, 'monthendDate': ym,
            # 录制值 yearbeginDate/yearendDate=2025（疑似日历残留值），此处按数据年份传；
            # 若实测导出异常改回 str(2025) 口径
            'yearbeginDate': str(year), 'yearendDate': str(year),
            'dataSource': '',
        }
        slog.info('117 步骤2开始：POST %s，data_month=%s', _RESULT, ym)
        page_request('POST', _RESULT, form=dict(common))
        slog.info('117 步骤2完成：查询结果已建立')

        # 导出（比 result 多 provinceCode/cityCode/orgCode/isAll 四个空/标记参数）
        export_form = dict(common)
        export_form.update({'provinceCode': '', 'cityCode': '', 'orgCode': '',
                            'isAll': '1'})
        slog.info('117 步骤3开始：POST %s', _EXPORT)
        base64_content = page_request('POST', _EXPORT, form=export_form)
        slog.info('117 步骤3完成：收到导出响应，开始保存 %s', filename)
        save_file(target, base64_content)
        slog.info('117 下载完成：%s', filename)
        return 'success'

    def _generate_report(self, folder, data_date):
        """报表钩子：交叉汇总后套用 117 模板生成通报 xlsx。

        输出：<数据目录>/<YYYY>年<M>月份出口商业快件直封封发数据(<D>取数).xlsx；
        返回 {'output_path', 'messages'}，由基类 process() 写入 processed.flag
        并与 send_mail 交接。
        """
        year, month = resolve_data_month(data_date)
        pull_date = _pull_stamp(data_date)
        return generate_report(data_folder=folder, data_year=year,
                               data_month=month, pull_date=pull_date,
                               template_path=_resolve_template_path())

    def _mail_title(self, data_date):
        """邮件标题：直接用通报标题（含数据月份与取数日期）。"""
        year, month = resolve_data_month(data_date)
        pull_date = _pull_stamp(data_date)
        return '%d年%d月份出口商业快件直封封发数据（%s取数）' % (year, month, pull_date)


# ============================================================
# 通报生成（套用 template_GJ-18.xlsx）
#
# 读取 1 个原始明细 xls（出口商业快件直封统计：序号/机构/机构号/寄达口岸/
# 寄达国家地区/寄达大洲/航班号/件数/箱数/重量），按「机构 × 寄达国家/地区」
# 对件数求和，产出 2 个 sheet 的通报 xlsx：
#   Sheet1「出口商业快件直封统计」原始明细原样保留；
#   Sheet2「通报结果」跨列合并标题行 + 静态交叉汇总表。
# 格式口径已与业务 7 月样例（2026年7月出口商业快件直封统计.xls）逐格校验一致。
#
# 依赖：xlrd、openpyxl（经 scenarios/excel_tool.py 引入）；中文排序用 GBK 编码序
# （即 GB2312 一级字库拼音音节序，与业务样例 Excel/WPS 默认排序一致），
# 不依赖 pypinyin（RPA 运行环境未打包该库）。
# ============================================================

class Gj18HandlerReport:
    """出口商业快件直封封发数据通报（报表生成类）。"""

    name = '117：商业快件直封封发数据自助取数分析'
    # 原始明细 sheet 识别特征（表头须同时含这两列）
    _SHEET_FEATURE_COLS = ('机构', '寄达国家/地区')

    def __init__(self, output_dir=None, template_path=None):
        self.output_dir = output_dir       # None → 输出到数据文件夹
        self.template_path = template_path or _resolve_template_path()
        self.reader = XlsReader()

    # ---------- 中文排序键（GBK 编码序） ----------

    @staticmethod
    def _cn_sort_key(text):
        """中文文本排序键：GBK 编码序（与业务样例 Excel/WPS 默认中文排序一致）。

        已用 7 月样例验证：机构列（东莞→广州→深圳→郑州→青岛→上海→成都→杭州→
        金华→义乌）与国家行并列时的次序（阿曼→埃及，GBK 阿<埃，拼音序相反）
        均符合 GBK 编码序；且不依赖 pypinyin（RPA 运行环境未打包）。
        GBK 序即 GB2312 一级字库拼音音节序，对常用汉字近似拼音序。
        """
        return text.encode('gbk', errors='replace')

    # ---------- 主流程 ----------

    def run(self, data_folder, data_year, data_month, pull_date):
        """读取原始明细 → 交叉汇总 → 生成通报 xlsx，返回输出路径。

        Args:
            data_folder: 数据文件夹（含原始明细 xls）。
            data_year / data_month: 数据月份（标题与输出文件名用，如 2026, 8）。
            pull_date: 取数日期 8 位（标题括号内，如 20260905）。
        """
        print('=' * 60)
        print(self.name)
        print('=' * 60)
        print('数据文件夹: %s' % data_folder)

        raw_path = self._find_raw_file(data_folder)
        print('  源文件: %s' % os.path.basename(raw_path))
        print()

        title = '%d年%d月份出口商业快件直封封发数据(%s取数)' % (
            data_year, data_month, pull_date)
        out_name = title + '.xlsx'
        out_dir = self.output_dir or data_folder
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir, exist_ok=True)
        output_path = os.path.join(out_dir, out_name)

        print('[1/2] 读取原始明细并计算交叉表...')
        pivot, org_totals, country_totals, grand_total, raw_sheet = \
            self._read_and_pivot(raw_path)
        header_row, _ = self._find_header_row(raw_sheet)
        print('  记录数: %d' % max(0, raw_sheet.nrows - header_row - 1))
        print('  机构数: %d, 国家/地区数: %d' % (len(org_totals), len(country_totals)))
        print('  总件数: %s' % format(int(grand_total), ','))

        print('[2/2] 生成通报文件...')
        self._build_workbook(raw_sheet, raw_path, pivot, org_totals,
                             country_totals, grand_total, title, output_path)

        print()
        print('输出文件: %s' % output_path)
        print('=' * 60)
        return output_path

    # ---------- 内部：文件与 sheet 定位 ----------

    def _find_raw_file(self, data_folder):
        """在数据文件夹内定位原始明细 xls（前缀匹配 raw_file_prefix，见 handler 侧命名）。"""
        if not os.path.isdir(data_folder):
            raise FileNotFoundError(
                '[%s] 数据文件夹不存在: %s' % (self.name, data_folder))
        candidates = sorted(
            f for f in os.listdir(data_folder)
            if f.startswith('出口商业快件直封统计') and f.endswith('.xls')
            and os.path.isfile(os.path.join(data_folder, f)))
        if not candidates:
            raise FileNotFoundError(
                '[%s] 数据文件夹内未找到原始明细文件（前缀 出口商业快件直封统计 的 .xls）。'
                '文件夹内容=%s' % (self.name, os.listdir(data_folder)))
        return os.path.join(data_folder, candidates[0])

    def _locate_sheet(self, wb):
        """定位原始明细 sheet（表头可能在标题行之后）；找不到回退第一个。"""
        for sname in wb.sheet_names():
            sh = wb.sheet_by_name(sname)
            try:
                self._find_header_row(sh)
                return sh
            except ValueError:
                continue
        return wb.sheet_by_index(0)

    def _find_header_row(self, sheet):
        """在前 30 行中定位明细表头，兼容标题/统计条件占用前置行的导出版本。"""
        required = set(self._SHEET_FEATURE_COLS) | {'件数'}
        for row in range(min(sheet.nrows, 30)):
            headers = [str(sheet.cell_value(row, col)).strip()
                       for col in range(sheet.ncols)]
            if required.issubset(set(headers)):
                return row, headers
        raise ValueError(
            '117 原始明细找不到表头（需要同时包含：%s）' % '、'.join(sorted(required)))

    @staticmethod
    def _is_detail_row(org, country):
        """过滤合计行和平台占位行，只让真实机构/国家明细进入交叉汇总。

        业务已确认：机构为空或寄达国家/地区为空的异常明细不纳入交叉汇总；
        原始下载表仍完整保留，因此汇总总件数可能小于原始表的合计件数。
        """
        invalid = {'', '-', '—', '合计', '总计', '汇总'}
        return org not in invalid and country not in invalid

    # ---------- 内部：读取与透视 ----------

    def _read_and_pivot(self, raw_path):
        """读原始明细 → 机构×国家 件数交叉汇总。

        返回 (pivot, org_totals, country_totals, grand_total, raw_sheet)：
        pivot[country][org] = 件数（defaultdict）；其余为按机构/国家求和的 int。
        """
        from collections import defaultdict
        import xlrd
        # 本场景文件是多 sheet 的真 xls（OLE2），按 sheet 名遍历定位 → 直接 xlrd
        wb = xlrd.open_workbook(raw_path)
        raw_sheet = self._locate_sheet(wb)

        header_row, hdr = self._find_header_row(raw_sheet)
        col_org = hdr.index('机构')
        col_country = hdr.index('寄达国家/地区')
        col_count = hdr.index('件数')

        pivot = defaultdict(lambda: defaultdict(int))
        org_totals = defaultdict(int)
        country_totals = defaultdict(int)
        grand_total = 0

        for r in range(header_row + 1, raw_sheet.nrows):
            org = str(raw_sheet.cell_value(r, col_org)).strip()
            country = str(raw_sheet.cell_value(r, col_country)).strip()
            cnt = XlsReader.parse_number(raw_sheet.cell_value(r, col_count))
            if not self._is_detail_row(org, country):
                continue
            cnt = int(cnt)
            pivot[country][org] += cnt
            org_totals[org] += cnt
            country_totals[country] += cnt
            grand_total += cnt
        return pivot, org_totals, country_totals, grand_total, raw_sheet

    # ---------- 内部：写工作簿 ----------

    def _build_workbook(self, raw_sheet, raw_path, pivot, org_totals,
                        country_totals, grand_total, title, output_path):
        """生成通报 xlsx：Sheet1 原始明细 + Sheet2 通报结果（标题/表头/总计置顶/降序/留空）。"""
        import openpyxl
        from openpyxl.styles import Font, Alignment

        # 排序：机构列 GBK 编码序升序；国家行按总计降序（并列按 GBK 编码序）——
        # 两者均与业务 7 月样例的实际排序逐行核对一致
        orgs_sorted = sorted(org_totals.keys(),
                             key=lambda o: self._cn_sort_key(o))
        countries_sorted = sorted(
            country_totals.keys(),
            key=lambda c: (-country_totals[c], self._cn_sort_key(c)))

        if self.template_path and os.path.isfile(self.template_path):
            wb_out = openpyxl.load_workbook(self.template_path)
        else:
            # 模板随代码发布；此处仅保留缺失模板时的可运行兜底。
            wb_out = openpyxl.Workbook()
            wb_out.remove(wb_out.active)
            wb_out.create_sheet(title='出口商业快件直封统计')
            wb_out.create_sheet(title='通报结果')

        if '出口商业快件直封统计' not in wb_out.sheetnames:
            wb_out.create_sheet(title='出口商业快件直封统计', index=0)
        if '通报结果' not in wb_out.sheetnames:
            wb_out.create_sheet(title='通报结果')

        # --- Sheet1: 原始明细（套用样例样式，按本次源表布局填值） ---
        ws_raw = wb_out['出口商业快件直封统计']
        header_row, _ = self._find_header_row(raw_sheet)
        self._fill_raw_sheet(ws_raw, raw_sheet, header_row)

        # --- Sheet2: 通报结果（套用样例的全表细边框样式） ---
        ws = wb_out['通报结果']
        self._clear_result_sheet(ws)
        title_style = copy(ws.cell(row=1, column=1)._style)
        table_style = copy(ws.cell(row=2, column=1)._style)
        total_cols = len(orgs_sorted) + 2   # 国家 + 机构 + 总计

        # 标题行（跨列合并，居中，大字号）
        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=total_cols)
        title_cell = ws.cell(row=1, column=1, value=title)
        title_cell._style = copy(title_style)
        title_cell.font = Font(name='微软雅黑', size=14, bold=True)
        title_cell.alignment = Alignment(horizontal='center',
                                         vertical='center')
        ws.row_dimensions[1].height = 30

        # 表头行
        headers = ['寄达国家/地区'] + orgs_sorted + ['总计']
        for c, h in enumerate(headers):
            cell = ws.cell(row=2, column=c + 1, value=h)
            cell._style = copy(table_style)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center',
                                       vertical='center')

        # 数据行：总计置顶
        row_idx = 3
        ws.cell(row=row_idx, column=1, value='总计')
        for i, org in enumerate(orgs_sorted):
            v = org_totals[org]
            if v:
                ws.cell(row=row_idx, column=i + 2, value=v)
        ws.cell(row=row_idx, column=total_cols, value=grand_total)

        # 国家/地区行（按总计降序，空单元格留空不填 0）
        for country in countries_sorted:
            row_idx += 1
            ws.cell(row=row_idx, column=1, value=country)
            row_total = 0
            for i, org in enumerate(orgs_sorted):
                v = pivot[country].get(org, 0)
                if v:
                    ws.cell(row=row_idx, column=i + 2, value=v)
                    row_total += v
            ws.cell(row=row_idx, column=total_cols, value=row_total)

        # 数据区单元格统一沿用模板边框/字体；空单元格保留边框但不写 0。
        for r in range(2, row_idx + 1):
            for c in range(1, total_cols + 1):
                ws.cell(row=r, column=c)._style = copy(table_style)
        for c in range(1, total_cols + 1):
            ws.cell(row=2, column=c).font = Font(bold=True)
            ws.cell(row=2, column=c).alignment = Alignment(horizontal='center',
                                                            vertical='center')
        ws.cell(row=1, column=1)._style = copy(title_style)
        ws.cell(row=1, column=1).font = Font(name='微软雅黑', size=14, bold=True)
        ws.cell(row=1, column=1).alignment = Alignment(horizontal='center',
                                                        vertical='center')

        # 模板预留了较大的格式化区域；输出时裁掉多余空行/空列。
        if ws.max_row > row_idx:
            ws.delete_rows(row_idx + 1, ws.max_row - row_idx)
        if ws.max_column > total_cols:
            ws.delete_cols(total_cols + 1, ws.max_column - total_cols)

        # 微调列宽
        ws.column_dimensions['A'].width = 18
        for i in range(1, total_cols + 1):
            col_letter = openpyxl.utils.get_column_letter(i)
            if ws.column_dimensions[col_letter].width is None:
                ws.column_dimensions[col_letter].width = 12

        wb_out.save(output_path)
        return output_path

    @staticmethod
    def _clear_result_sheet(ws):
        """清空模板结果页的值并解除旧的标题合并，保留预置样式。"""
        for merged in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged))
        for row in ws.iter_rows():
            for cell in row:
                cell.value = None

    @staticmethod
    def _fill_raw_sheet(ws, raw_sheet, header_row):
        """把本次原始表填入模板明细页，按样例复制表头/数据行样式。"""
        import openpyxl
        from openpyxl.cell.cell import MergedCell

        template_merges = [str(x) for x in ws.merged_cells.ranges]
        for merged in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged))

        # 保存模板中的样式模式：新版为 R1~R3 说明区、R4 表头、R5 起明细。
        max_template_col = max(ws.max_column, raw_sheet.ncols)
        header_style = []
        body_style = []
        for c in range(1, max_template_col + 1):
            style_col = min(c, max(ws.max_column, 1))
            header_style.append(copy(ws.cell(row=min(4, ws.max_row),
                                              column=style_col)._style))
            body_style.append(copy(ws.cell(row=min(5, ws.max_row),
                                            column=style_col)._style))

        # 清除模板中的旧数据，样式全部保留。
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell, MergedCell):
                    cell.value = None

        # 填值并把表头/明细样式应用到实际行；超出模板的行沿用明细样式。
        for r in range(raw_sheet.nrows):
            for c in range(raw_sheet.ncols):
                target = ws.cell(row=r + 1, column=c + 1)
                if r == header_row:
                    target._style = copy(header_style[c])
                elif r > header_row:
                    target._style = copy(body_style[c])
                value = raw_sheet.cell_value(r, c)
                target.value = value if value != '' else None
            if r == header_row:
                ws.row_dimensions[r + 1].height = 12.75
            elif r > header_row:
                ws.row_dimensions[r + 1].height = 20.0

        # 删除本次源表之外的模板空行/空列。
        if ws.max_row > raw_sheet.nrows:
            ws.delete_rows(raw_sheet.nrows + 1, ws.max_row - raw_sheet.nrows)
        if ws.max_column > raw_sheet.ncols:
            ws.delete_cols(raw_sheet.ncols + 1, ws.max_column - raw_sheet.ncols)

        # 新版导出在表头前有三个跨行说明区；旧版无说明区，不强行合并。
        if header_row >= 3:
            for merged in template_merges:
                ws.merge_cells(merged)
        ws.auto_filter.ref = 'A%d:%s%d' % (
            header_row + 1,
            openpyxl.utils.get_column_letter(raw_sheet.ncols),
            raw_sheet.nrows)


def generate_report(data_folder, data_year, data_month, pull_date,
                    template_path=None):
    """生成通报 xlsx（报表生成入口；优先套用 117 样式模板）。

    Args:
        data_folder: 数据文件夹（数据根目录/<task_id>/<数据日期>/，含原始明细 xls）。
        data_year / data_month: 数据月份（标题与输出文件名用）。
        pull_date: 取数日期 8 位。

    Returns:
        dict: {
            'output_path': 输出 xlsx 绝对路径（<data_folder>/<标题>.xlsx），
            'messages':    {'summary_message': 汇总消息文本}（供 send_mail 正文组装），
        }

    源文件缺失或结构异常时抛 FileNotFoundError/ValueError，由调用方记录，
    用于"处理成功才写 processed.flag、失败不写以便重试"的幂等语义。
    """
    scene = Gj18HandlerReport(template_path=template_path)
    output_path = scene.run(data_folder, data_year, data_month, pull_date)

    # 汇总消息（邮件正文）：数据月份 + 总件数 + 机构/国家数
    from collections import defaultdict
    import xlrd
    raw_path = scene._find_raw_file(data_folder)
    wb = xlrd.open_workbook(raw_path)
    raw_sheet = scene._locate_sheet(wb)
    header_row, hdr = scene._find_header_row(raw_sheet)
    col_org = hdr.index('机构')
    col_country = hdr.index('寄达国家/地区')
    col_count = hdr.index('件数')
    orgs, countries, grand_total = set(), set(), 0
    for r in range(header_row + 1, raw_sheet.nrows):
        org = str(raw_sheet.cell_value(r, col_org)).strip()
        country = str(raw_sheet.cell_value(r, col_country)).strip()
        cnt = XlsReader.parse_number(raw_sheet.cell_value(r, col_count))
        if not org or not country:
            continue
        if not scene._is_detail_row(org, country):
            continue
        orgs.add(org)
        countries.add(country)
        grand_total += int(cnt)
    summary = ('%d年%d月份出口商业快件直封封发数据（%s取数）：'
               '共 %d 个直封机构、%d 个寄达国家/地区，总件数 %s 件，明细见附件。'
               % (data_year, data_month, pull_date, len(orgs), len(countries),
                  format(grand_total, ',')))
    return {'output_path': output_path,
            'messages': {'summary_message': summary}}
