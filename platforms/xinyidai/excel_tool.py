# -*- coding: utf-8 -*-
"""报表生成通用 Excel 工具（原 通报生成.py 第一部分拆入 scenarios/excel_tool.py）。

- XlsReader：旧版 .xls 源文件读取与值解析/清洗工具；
  按文件内容（magic bytes，非扩展名）自动路由格式：OLE2 头 D0 CF 11 E0 → xlrd；
  OOXML ZIP 头 50 4B 03 04（伪 .xls）→ 复制为临时 .xlsx 走 openpyxl；
  浏览器 table2excel HTML 伪 xls → HTML 表格解析
  （read_only=False + data_only=True，用完即删临时文件）；调用方零改动；
- XlsxTemplate：基于模板的 .xlsx 写入操作封装（openpyxl 后端）；
  load() 对传入路径做存在检查，缺失时抛出含期望路径的明确错误。

模板路径由场景传入（GJ-8 等默认取包内 ``scenarios/<slug>/templates/``）；
本模块只按 ``template_path`` 打开/填充/输出。

依赖：xlrd、openpyxl（项目 bundled dependency reference 已含 xlrd==2.0.2、openpyxl==3.1.5）。
"""

import datetime
from html.parser import HTMLParser
import os
import re
import shutil
import tempfile

import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# 旧模板目录常量（__file__ hack + _MODULE_DIR/BASE_DIR/TEMPLATE_DIR）已随模板路径契约
# 变更为 数据根目录/template/ 而移除：TEMPLATE_DIR 已无任何消费者。


# ============================================================
# 通用 Excel 操作封装（xls 读取 + 值解析/清洗 + xlsx 模板写入）
# ============================================================

class _OpenpyxlSheet:
    """openpyxl worksheet → xlrd sheet 语义适配（供 OOXML 伪 .xls 后端）。

    对齐调用方依赖的 xlrd 契约：cell_value(row, col) 0-indexed、nrows / ncols。
    单元格值映射：
    - 空单元格 → ''（xlrd 空单元格返回空串）；
    - 布尔 → 1 / 0（xlrd 布尔单元格返回 int）；
    - 数字（int）→ float（xlrd 数值单元格一律返回 float）；
    - 日期时间 → Excel 序列数（float，等价 xlrd 日期单元格返回值；
      基线 1899-12-30，与 xlrd/openpyxl 的 1900 日期系统一致）；
    - 其余（文本等）原样返回。
    """

    def __init__(self, ws):
        self._ws = ws

    @property
    def nrows(self):
        return self._ws.max_row

    @property
    def ncols(self):
        return self._ws.max_column

    @property
    def merged_cells(self):
        """返回 xlrd 兼容的合并范围 (row_lo, row_hi, col_lo, col_hi)。"""
        return [
            (item.min_row - 1, item.max_row, item.min_col - 1, item.max_col)
            for item in self._ws.merged_cells.ranges
        ]

    def cell_value(self, row, col):
        value = self._ws.cell(row=row + 1, column=col + 1).value
        if value is None:
            return ''
        if isinstance(value, bool):
            return 1 if value else 0
        if isinstance(value, int):
            return float(value)
        if isinstance(value, datetime.datetime):
            epoch = datetime.datetime(1899, 12, 30)
        elif isinstance(value, datetime.date):
            epoch = datetime.date(1899, 12, 30)
        else:
            return value
        return (value - epoch).total_seconds() / 86400.0


class _HtmlTableParser(HTMLParser):
    """读取浏览器 table2excel 生成的单表 HTML，保留跨行/跨列结构。"""

    def __init__(self, text):
        super().__init__(convert_charrefs=True)
        self._table_depth = 0
        self._rows = []
        self._row = None
        self._cell = None
        self._skip_row = False
        self._expanded_rows = None
        self._merged_cells = None
        self.feed(text)
        self.close()

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag == 'table':
            if self._table_depth == 0:
                self._table_depth = 1
            else:
                self._table_depth += 1
            return
        if self._table_depth != 1:
            return
        if tag == 'tr':
            row_attrs = dict(attrs)
            classes = set((row_attrs.get('class') or '').lower().split())
            # 查询页将标题/统计日期行设为 display:none，但它们是导出表头，必须保留；
            # 只有 table2excel 明确排除的 noExl 帮助行才不属于原始表数据。
            self._skip_row = 'noexl' in classes
            self._row = None if self._skip_row else []
        elif tag in ('td', 'th') and self._row is not None:
            attrs = dict(attrs)
            try:
                rowspan = max(1, int(attrs.get('rowspan', '1')))
            except (TypeError, ValueError):
                rowspan = 1
            try:
                colspan = max(1, int(attrs.get('colspan', '1')))
            except (TypeError, ValueError):
                colspan = 1
            self._cell = {
                'text': [], 'rowspan': rowspan, 'colspan': colspan,
            }
        elif tag == 'br' and self._cell is not None:
            self._cell['text'].append('\n')

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ('td', 'th') and self._cell is not None:
            self._row.append(self._cell)
            self._cell = None
        elif tag == 'tr' and self._table_depth == 1:
            if self._row is not None:
                self._rows.append(self._row)
            self._row = None
            self._skip_row = False
        elif tag == 'table' and self._table_depth:
            self._table_depth -= 1

    def handle_data(self, data):
        if self._cell is not None:
            self._cell['text'].append(data)

    def _expand_rows(self):
        """展开 HTML 跨行/跨列单元格，同时记录对应的 xlrd 格式合并范围。"""
        if self._expanded_rows is not None:
            return self._expanded_rows, self._merged_cells

        values = {}
        merged_cells = []
        for row_index, cells in enumerate(self._rows):
            column = 0
            for cell in cells:
                while (row_index, column) in values:
                    column += 1
                text = re.sub(r'\s+', ' ', ''.join(cell['text'])).strip()
                rowspan = cell['rowspan']
                colspan = cell['colspan']
                if rowspan > 1 or colspan > 1:
                    # 与 xlrd Worksheet.merged_cells 一致：零基、结束坐标不包含在内。
                    merged_cells.append((
                        row_index, row_index + rowspan,
                        column, column + colspan,
                    ))
                for row_offset in range(rowspan):
                    for col_offset in range(colspan):
                        values.setdefault(
                            (row_index + row_offset, column + col_offset),
                            text if row_offset == 0 and col_offset == 0 else '')
                column += colspan

        if not values:
            self._expanded_rows = []
            self._merged_cells = []
            return self._expanded_rows, self._merged_cells
        max_row = max(row for row, _ in values)
        max_col = max(col for _, col in values)
        self._expanded_rows = [
            [values.get((row, col), '') for col in range(max_col + 1)]
            for row in range(max_row + 1)
        ]
        self._merged_cells = merged_cells
        return self._expanded_rows, self._merged_cells

    def rows(self):
        """返回展开 rowspan/colspan 后的二维文本数组。"""
        return self._expand_rows()[0]

    def merged_cells(self):
        """返回与 xlrd 兼容的零基、右/下界不含式合并范围。"""
        return list(self._expand_rows()[1])


class _HtmlSheet:
    """最小 xlrd 兼容接口，供场景报表复制 HTML `.xls` 原始表。"""

    def __init__(self, rows, merged_cells=None):
        self._rows = rows
        self.merged_cells = list(merged_cells or [])

    @property
    def nrows(self):
        return len(self._rows)

    @property
    def ncols(self):
        return max((len(row) for row in self._rows), default=0)

    def cell_value(self, row, col):
        if row < 0 or row >= len(self._rows):
            return ''
        values = self._rows[row]
        return values[col] if 0 <= col < len(values) else ''


class _HtmlWorkbook:
    def __init__(self, text):
        parser = _HtmlTableParser(text)
        self.worksheets = [_HtmlSheet(parser.rows(), parser.merged_cells())]


class XlsReader:
    """读取旧版 .xls 源文件及通用值解析/清洗工具（xlrd / openpyxl 双后端）。

    包含两类能力：
    1. xls 文件读取：open_sheet / read_rows / iter_rows / cell
       （按文件内容自动路由：OLE2 → xlrd；OOXML ZIP → 临时 .xlsx + openpyxl；HTML → 表格解析）
    2. 值解析与清洗（静态方法）：
       - parse_number / parse_percent —— 单元格数值/百分比解析
       - clean_org_name / clean_port_name —— 机构名/口岸名清洗
       - extract_date_from_folder / extract_date_from_filename / format_date_cn —— 日期提取
    """

    # ====== 值解析 ======

    @staticmethod
    def parse_number(value):
        """将单元格值转为 float，处理空值、字符串、百分比。"""
        if value is None or value == '' or value == '-':
            return 0.0
        if isinstance(value, (int, float)):
            return float(value)
        s = str(value).strip().replace('%', '')
        try:
            return float(s)
        except ValueError:
            return 0.0

    @staticmethod
    def parse_percent(value):
        """
        解析百分比值，返回小数形式。
        支持 "99.81%" → 0.9981, "0.19%" → 0.0019, 0.9981 → 0.9981
        字符串带%一律除以100；纯数字按大小判断（>1视为百分数形式）。
        """
        if value is None or value == '' or value == '-':
            return 0.0
        if isinstance(value, (int, float)):
            return value / 100.0 if abs(value) > 1 else float(value)
        s = str(value).strip()
        if s.endswith('%'):
            try:
                return float(s[:-1]) / 100.0
            except ValueError:
                return 0.0
        try:
            v = float(s)
            return v / 100.0 if abs(v) > 1 else v
        except ValueError:
            return 0.0

    # ====== 名称清洗 ======

    @staticmethod
    def clean_org_name(name):
        """去除机构名称中的括号代码，如 '沈阳航站(10110029)' → '沈阳航站'。"""
        if not name:
            return ''
        return re.sub(r'\(.*?\)', '', str(name).strip())

    @staticmethod
    def clean_port_name(name, remove_str):
        """清洗口岸名称，去除指定后缀。如 '广州国际' + '国际' → '广州'。"""
        if not name:
            return ''
        return str(name).strip().replace(remove_str, '')

    # ====== 日期提取 ======

    @staticmethod
    def extract_date_from_folder(folder_name):
        """
        从文件夹名提取日期。
        优先 yyyy-MM-dd（归一化为8位），其次8位(YYYYMMDD)、6位、最后4位(MMDD)。
        '2026-08-12' → '20260812'（yyyy-MM-dd 数据目录）
        '国际邮件国内处理局时限_20260812_总体逾限等9个文件' → '20260812'（不误取"9"）
        '108-0814' → '0814'
        """
        m = re.search(r'(20\d{2})-(0[1-9]|1[0-2])-(\d{2})', folder_name)
        if m:
            return '%s%s%s' % (m.group(1), m.group(2), m.group(3))
        m = re.search(r'\d{8}', folder_name)
        if m:
            return m.group()
        m = re.search(r'\d{6}', folder_name)
        if m:
            return m.group()
        m = re.search(r'[-_](\d{4})(?:[-_]|$)', folder_name)
        if m:
            return m.group(1)
        m = re.search(r'^(\d{4})$', folder_name.strip())
        if m:
            return m.group(1)
        return ''

    @staticmethod
    def extract_date_from_filename(filename):
        """从文件名提取日期，如 '收寄及时率_20260812_总体逾限.xls' → '20260812'。"""
        m = re.search(r'(20\d{6})', filename)
        if m:
            return m.group(1)
        m = re.search(r'(\d{8})', filename)
        if m:
            return m.group(1)
        return ''

    @staticmethod
    def format_date_cn(date_str):
        """'20260812' → '2026年8月12日'"""
        if len(date_str) == 8:
            y, m, d = date_str[:4], date_str[4:6], date_str[6:8]
            return f"{y}年{int(m)}月{int(d)}日"
        return date_str

    @staticmethod
    def format_date_dash(date_str):
        """'20260812' → '2026-08-12'（yyyy-MM-dd，邮件正文消息日期）。"""
        if len(date_str) == 8:
            y, m, d = date_str[:4], date_str[4:6], date_str[6:8]
            return f"{y}-{m}-{d}"
        return date_str

    # ====== xls 文件读取 ======

    _XLS_MAGIC = b'\xd0\xcf\x11\xe0'   # OLE2/CDFV2（真 .xls，xlrd 可读）
    _OOXML_MAGIC = b'PK\x03\x04'       # ZIP（OOXML 伪 .xls，本质 .xlsx）

    @staticmethod
    def _load_workbook(filepath):
        """按文件内容（magic bytes）路由读取器，绝不按扩展名/文件名判断。

        真 xls（OLE2 头）→ xlrd.open_workbook（保留格式信息）；
        OOXML 伪 xls（ZIP 头）→ 复制为临时 .xlsx 加载 openpyxl，用完即删临时文件；
        浏览器导出的 HTML 伪 xls → 解析其表格。
        """
        with open(filepath, 'rb') as f:
            probe = f.read(4096)
        magic = probe[:4]
        if magic == XlsReader._XLS_MAGIC:
            # 真 .xls 的合并区域、行高、列宽等格式信息由 formatting_info
            # 控制。报告页不仅需要单元格值，还要按原始表恢复标题合并和尺寸。
            return xlrd.open_workbook(filepath, formatting_info=True)
        if magic == XlsReader._OOXML_MAGIC:
            return XlsReader._load_ooxml(filepath)
        # 浏览器 table2excel 导出的伪 xls 可能带较长的样式/脚本前缀，
        # <table> 不一定出现在前 4 KB；先按文档开头识别 HTML，再检查全文。
        html_probe = probe.decode('utf-8-sig', errors='ignore').lstrip().lower()
        if html_probe.startswith(('<html', '<!doctype html')):
            with open(filepath, 'rb') as f:
                text = f.read().decode('utf-8-sig', errors='ignore')
            if '<table' in text.lower():
                return _HtmlWorkbook(text)
        raise ValueError(
            '无法识别的 Excel 文件格式（magic bytes=%r）：%s' % (magic, filepath))

    @staticmethod
    def _load_ooxml(filepath):
        """OOXML 伪 .xls 加载（openpyxl 后端），规避三个已知坑：

        a. openpyxl 拒绝 .xls 扩展名（InvalidFileException）——先复制成临时 .xlsx 再加载；
        b. 不得用 read_only=True（会丢列，max_column 变 1）——用 read_only=False；
        c. data_only=True——读取计算后的值。
        加载完成后立即删除临时文件（工作簿已整体读入内存，后续读取不依赖该副本）。
        """
        fd, tmp_path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        try:
            shutil.copyfile(filepath, tmp_path)
            return openpyxl.load_workbook(
                tmp_path, data_only=True, read_only=False)
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass

    @staticmethod
    def open_sheet(filepath, sheet_index=0):
        """打开指定 sheet，返回 xlrd sheet 对象或 openpyxl 等价适配对象（按文件内容自动路由两种格式）。"""
        wb = XlsReader._load_workbook(filepath)
        if hasattr(wb, 'sheet_by_index'):   # xlrd Book
            return wb.sheet_by_index(sheet_index)
        if isinstance(wb, _HtmlWorkbook):   # 浏览器 table2excel 生成的 HTML `.xls`
            return wb.worksheets[sheet_index]
        return _OpenpyxlSheet(wb.worksheets[sheet_index])

    @staticmethod
    def read_rows(filepath, sheet_index, start_row, exclude_last=True):
        """
        读取数据行，返回 list[list]。
        :param start_row: 数据起始行（0-indexed）
        :param exclude_last: 是否排除最后一行（通常是合计行）
        """
        sh = XlsReader.open_sheet(filepath, sheet_index)
        end = sh.nrows - 1 if exclude_last else sh.nrows
        rows = []
        for row in range(start_row, end):
            row_values = []
            for c in range(sh.ncols):
                row_values.append(sh.cell_value(row, c))
            rows.append(row_values)
        return rows

    @staticmethod
    def iter_rows(filepath, sheet_index, start_row, end_row=None):
        """按行迭代，返回 (row_index, row_values)。end_row 为 None 表示到末行。"""
        sh = XlsReader.open_sheet(filepath, sheet_index)
        last = sh.nrows if end_row is None else end_row
        for r in range(start_row, last):
            yield r, [sh.cell_value(r, c) for c in range(sh.ncols)]

    @staticmethod
    def cell(filepath, sheet_index, row, col):
        """读取单个单元格值。"""
        return XlsReader.open_sheet(filepath, sheet_index).cell_value(row, col)


class XlsxTemplate:
    """基于模板的 .xlsx 写入操作封装（openpyxl 后端）。"""

    RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    RED_FONT = Font(name="微软雅黑", size=11, color="930005")

    def __init__(self, template_path):
        self.template_path = template_path
        self.wb = None

    def load(self):
        """加载模板工作簿；模板缺失时抛出含期望路径的明确错误。"""
        if not os.path.isfile(self.template_path):
            raise FileNotFoundError(
                f"模板文件缺失：期望路径 {self.template_path}\n"
                f"请确认场景包内 templates/ 已随 sudi_rpa 同步，"
                f"或检查传入的 template_path。")
        self.wb = openpyxl.load_workbook(self.template_path)
        return self

    def sheet(self, name):
        """按名称取 sheet。"""
        return self.wb[name]

    def write_cell(self, ws, row, col, value, number_format=None, bold=None,
                   font_size=None, font_color=None, horizontal=None,
                   vertical=None, wrap=None):
        """
        向单元格写入值并设置格式。
        所有格式参数为 None 时不修改（保留模板原有格式）。
        """
        cell = ws.cell(row=row, column=col, value=value)
        if number_format is not None:
            cell.number_format = number_format
        if bold is not None or font_size is not None or font_color is not None:
            font_kwargs = {'name': cell.font.name}
            if bold is not None:
                font_kwargs['bold'] = bold
            if font_size is not None:
                font_kwargs['size'] = font_size
            if font_color is not None:
                font_kwargs['color'] = font_color
            cell.font = Font(**font_kwargs)
        if horizontal is not None or vertical is not None or wrap is not None:
            align_kwargs = {}
            if horizontal is not None:
                align_kwargs['horizontal'] = horizontal
            if vertical is not None:
                align_kwargs['vertical'] = vertical
            if wrap is not None:
                align_kwargs['wrap_text'] = wrap
            cell.alignment = Alignment(**align_kwargs)
        return cell

    def write_merged(self, ws, cell_range, value):
        """向合并单元格区域写入值（值写入区域左上角单元格）。"""
        first = cell_range.split(':')[0]
        col_str = re.match(r'([A-Z]+)', first).group(1)
        row_num = int(re.search(r'(\d+)', first).group(1))
        col_num = openpyxl.utils.column_index_from_string(col_str)
        return self.write_cell(ws, row_num, col_num, value)

    def apply_red_marking(self, ws, start_row, end_row, start_col, end_col, threshold=100):
        """对值大于 threshold 的单元格标红：背景 FFC7CE，字体 930005。"""
        count = 0
        for r in range(start_row, end_row + 1):
            for c in range(start_col, end_col + 1):
                cell = ws.cell(row=r, column=c)
                val = cell.value
                if val is not None and isinstance(val, (int, float)) and val > threshold:
                    cell.fill = self.RED_FILL
                    cell.font = self.RED_FONT
                    count += 1
        return count

    def save(self, output_path):
        """保存到输出路径（自动创建目录）。"""
        out_dir = os.path.dirname(output_path)
        if out_dir and not os.path.isdir(out_dir):
            os.makedirs(out_dir)
        self.wb.save(output_path)
        return output_path
