# -*- coding: utf-8 -*-
"""GN-95 原始表读取、结果计算与结果工作簿生成。

口径（需求文档 3.1.2「结果文件处理」+ 参考结果文件）：
  * 省份取全国 31 个省级区划，全国在第一行；按「混合收寄-混收率」降序排序；
  * 混合收寄-混收率 = 表1「混合占比」；应集必集-集包率 = 表2「集包百分比」；
  * 目标值用参考结果文件的固定值（MIX_TARGETS / SHOULD_TARGETS）；
  * 混合收寄模拟考核 = (总收寄量 × 目标值 − 混合业务量) × 0.05 / 10000，
    小于 0 的省份填 0.0；应集必集模拟考核 =
    (应集邮件量 × 目标值 − 已集邮件量) × 0.2 / 10000，小于 0 填 0.0；
  * 全国模拟考核 = 各省模拟考核合计四舍五入保留 1 位小数；
  * 差距 / 占全国比重保留公式，方便业务老师修改目标值；
  * 奖励金额只对模拟考核为 0.0 的省份计算：
      - 混合收寄：基数 = 混合业务量 − 总收寄量 × 目标值；
      - 应集必集：超目标业务量 = 已集邮件量 − 应集邮件量 × 目标值
        （2026-12-24 客户反馈口径）；
      各省基数求和后按占比分配全国模拟考核金额（应集必集为全国金额的一半）；
  * 各列数值保留一位小数，不给数值单元格标红/标绿（静态表头样式除外）。
"""
from __future__ import annotations

import os
import re
import tempfile
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from sudi_rpa.scenarios.gn_95._const import (
    ASSESS_DIVISOR,
    MIX_ASSESS_FACTOR,
    MIX_REQUIRED_HEADERS,
    MIX_TARGETS,
    PROVINCE_COUNT,
    RESULT_SHEET_NAME,
    SHOULD_ASSESS_FACTOR,
    SHOULD_REQUIRED_HEADERS,
    SHOULD_REWARD_POOL_RATIO,
    SHOULD_TARGETS,
    TOTAL_LABEL,
)
from sudi_rpa.scenarios.gn_95._disk import (
    mix_raw_path,
    result_path,
    result_title,
    should_raw_path,
)

# ---------------------------------------------------------------------------
# 文本 / 数值解析
# ---------------------------------------------------------------------------


def _norm_text(value) -> str:
    text = str(value if value is not None else "")
    text = text.replace("\u3000", " ").replace("\xa0", " ")
    text = re.sub(r"\s+", "", text)
    return text.replace("（", "(").replace("）", ")")


def _parse_number(value) -> float:
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return float(int(value))
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("，", "")
    if not text or text in ("-", "--"):
        return 0.0
    return float(text)


def parse_ratio(value) -> float:
    """解析比例：'79.21%' → 0.7921，0.7921 → 0.7921，79.21 → 0.7921。"""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
        if abs(number) > 1:
            return float(Decimal(str(number)) / Decimal(100))
        return number
    text = str(value).strip().replace(",", "").replace("，", "")
    if not text or text in ("-", "--"):
        return 0.0
    if text.endswith("%"):
        return float(Decimal(text[:-1]) / Decimal(100))
    number = float(text)
    if abs(number) > 1:
        return float(Decimal(text) / Decimal(100))
    return number


def normalize_province_name(value) -> str:
    """去掉结尾省/市/自治区及括号区划代码，得到结果文件的省份简称。"""
    text = str(value or "").strip()
    text = re.sub(r"[(（]\s*\d{6}\s*[)）]\s*$", "", text).strip()
    text = re.sub(r"\s+", "", text)
    if text in ("合计", "总计", "小计", "全国"):
        return TOTAL_LABEL
    for suffix in (
        "壮族自治区",
        "回族自治区",
        "维吾尔自治区",
        "自治区",
        "特别行政区",
        "省",
        "市",
    ):
        if text.endswith(suffix):
            text = text[: -len(suffix)]
            break
    return text


def _round_one(value: float) -> float:
    return float(
        Decimal(str(value)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    )


# ---------------------------------------------------------------------------
# 原始表模型与读取
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class MixRawRow:
    name: str
    total_post: float       # 总收寄量
    mix_volume: float       # 混合业务量
    mix_rate: float         # 混合占比（小数）


@dataclass(frozen=True)
class ShouldRawRow:
    name: str
    should_volume: float    # 应集邮件量
    done_volume: float      # 已集邮件量
    rate: float             # 集包百分比（小数）


@dataclass(frozen=True)
class MixTable:
    total: MixRawRow
    provinces: dict[str, MixRawRow]


@dataclass(frozen=True)
class ShouldTable:
    total: ShouldRawRow
    provinces: dict[str, ShouldRawRow]


def _sheet_rows(path: str) -> list[list]:
    from sudi_rpa.platforms.xinyidai.excel_tool import XlsReader

    sheet = XlsReader.open_sheet(path, 0)
    nrows = int(getattr(sheet, "nrows", 0) or 0)
    ncols = int(getattr(sheet, "ncols", 0) or 0)
    return [
        [sheet.cell_value(r, c) for c in range(ncols)]
        for r in range(nrows)
    ]


def _find_header_row(rows: list[list], required: tuple[str, ...]) -> int:
    wanted = {_norm_text(name) for name in required}
    for index, row in enumerate(rows[:10]):
        normalized = {_norm_text(value) for value in row}
        if wanted.issubset(normalized):
            return index
    raise ValueError(
        "GN-95 原始表缺少必需表头：%s" % "、".join(required)
    )


def _column_index(row: list, name: str) -> int:
    target = _norm_text(name)
    for index, value in enumerate(row):
        if _norm_text(value) == target:
            return index
    return -1


def read_mix_table(path: str) -> MixTable:
    """读取表1「混合收寄统计表」xlsx（含合计行与 31 个省份）。"""
    rows = _sheet_rows(path)
    header_index = _find_header_row(rows, MIX_REQUIRED_HEADERS)
    header = rows[header_index]
    province_col = _column_index(header, "省份名称")
    unit_col = _column_index(header, "单位")
    post_col = _column_index(header, "总收寄量")
    mix_col = _column_index(header, "混合业务量")
    rate_col = _column_index(header, "混合占比")
    if min(province_col, post_col, mix_col, rate_col) < 0:
        raise ValueError("GN-95 表1 表头列不完整")

    total: MixRawRow | None = None
    provinces: dict[str, MixRawRow] = {}
    for row in rows[header_index + 1:]:
        if not row:
            continue
        raw_province = (
            str(row[province_col] or "").strip()
            if province_col < len(row) else ""
        )
        unit = ""
        if unit_col >= 0 and unit_col < len(row):
            unit = str(row[unit_col] or "").strip()
        if not raw_province and not unit:
            continue
        name = normalize_province_name(unit or raw_province)
        if raw_province in ("合计", "总计", "全国") or unit == TOTAL_LABEL:
            name = TOTAL_LABEL
        if not name:
            continue
        record = MixRawRow(
            name=name,
            total_post=_parse_number(row[post_col]),
            mix_volume=_parse_number(row[mix_col]),
            mix_rate=parse_ratio(row[rate_col]),
        )
        if name == TOTAL_LABEL:
            if total is not None:
                raise ValueError("GN-95 表1 合计行重复")
            total = record
        else:
            if name in provinces:
                raise ValueError("GN-95 表1 省份重复：%s" % name)
            provinces[name] = record
    if total is None:
        raise ValueError("GN-95 表1 缺少合计行")
    return MixTable(total=total, provinces=provinces)


def read_should_table(path: str) -> ShouldTable:
    """读取表2「应集必集情况月报考核统计」xls（table2excel HTML 伪 xls）。"""
    rows = _sheet_rows(path)
    header_index = _find_header_row(rows, SHOULD_REQUIRED_HEADERS)
    header = rows[header_index]
    province_col = _column_index(header, "省份")
    should_col = _column_index(header, "应集邮件量")
    done_col = _column_index(header, "已集邮件量")
    rate_col = _column_index(header, "集包百分比")
    if min(province_col, should_col, done_col, rate_col) < 0:
        raise ValueError("GN-95 表2 表头列不完整")

    total: ShouldRawRow | None = None
    provinces: dict[str, ShouldRawRow] = {}
    for row in rows[header_index + 1:]:
        if not row:
            continue
        cell_province = (
            str(row[province_col] or "").strip()
            if province_col < len(row) else ""
        )
        raw_text = "".join(str(value or "") for value in row[:2])
        is_total = "合计" in _norm_text(raw_text) or "总计" in _norm_text(raw_text)
        if is_total:
            name = TOTAL_LABEL
        else:
            name = normalize_province_name(cell_province)
            if not name:
                continue
        record = ShouldRawRow(
            name=name,
            should_volume=_parse_number(
                row[should_col] if should_col < len(row) else ""
            ),
            done_volume=_parse_number(
                row[done_col] if done_col < len(row) else ""
            ),
            rate=parse_ratio(row[rate_col] if rate_col < len(row) else ""),
        )
        if name == TOTAL_LABEL:
            if total is not None:
                raise ValueError("GN-95 表2 合计行重复")
            total = record
        else:
            if name in provinces:
                raise ValueError("GN-95 表2 省份重复：%s" % name)
            provinces[name] = record
    if total is None:
        raise ValueError("GN-95 表2 缺少合计行")
    return ShouldTable(total=total, provinces=provinces)


def validate_mix_raw(path: str) -> list[str]:
    reasons: list[str] = []
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        if os.path.getsize(path) < 512:
            return ["文件过小（%d 字节）" % os.path.getsize(path)]
        table = read_mix_table(path)
    except Exception as exc:  # noqa: BLE001
        return ["无法解析为有效的混合收寄统计表：%s" % exc]
    if len(table.provinces) != PROVINCE_COUNT:
        reasons.append(
            "省份数量不符：实际 %d，期望 %d"
            % (len(table.provinces), PROVINCE_COUNT)
        )
    unknown = [
        name for name in table.provinces if name not in MIX_TARGETS
    ]
    if unknown:
        reasons.append("存在未知省份：%s" % "、".join(sorted(unknown)))
    if table.total.total_post <= 0:
        reasons.append("合计总收寄量不是正数：%s" % table.total.total_post)
    return reasons


def is_valid_mix_raw(path: str) -> bool:
    return not validate_mix_raw(path)


def validate_should_raw(path: str, data_date: str = "") -> list[str]:
    reasons: list[str] = []
    if not path or not os.path.isfile(path):
        return ["文件不存在：%s" % path]
    try:
        if os.path.getsize(path) < 512:
            return ["文件过小（%d 字节）" % os.path.getsize(path)]
        table = read_should_table(path)
    except Exception as exc:  # noqa: BLE001
        return ["无法解析为有效的应集必集情况月报考核统计表：%s" % exc]
    if len(table.provinces) != PROVINCE_COUNT:
        reasons.append(
            "省份数量不符：实际 %d，期望 %d"
            % (len(table.provinces), PROVINCE_COUNT)
        )
    unknown = [
        name for name in table.provinces if name not in SHOULD_TARGETS
    ]
    if unknown:
        reasons.append("存在未知省份：%s" % "、".join(sorted(unknown)))
    if table.total.should_volume <= 0:
        reasons.append("合计应集邮件量不是正数：%s" % table.total.should_volume)
    return reasons


def is_valid_should_raw(path: str, data_date: str = "") -> bool:
    return not validate_should_raw(path, data_date)


# ---------------------------------------------------------------------------
# 结果计算
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class AssessRow:
    name: str
    mix_rate: float
    mix_target: float
    mix_assess: float
    should_rate: float
    should_target: float
    should_assess: float
    mix_reward: float | None = None
    should_reward: float | None = None

    @property
    def mix_gap(self) -> float:
        return self.mix_target - self.mix_rate

    @property
    def should_gap(self) -> float:
        return self.should_target - self.should_rate


@dataclass(frozen=True)
class AssessResult:
    national: AssessRow
    provinces: tuple[AssessRow, ...]


def compute_result(mix: MixTable, should: ShouldTable) -> AssessResult:
    """按需求口径计算各省结果与奖励金额。"""
    mix_names = set(mix.provinces)
    should_names = set(should.provinces)
    if mix_names != should_names:
        only_mix = sorted(mix_names - should_names)
        only_should = sorted(should_names - mix_names)
        raise ValueError(
            "GN-95 表1 与表2 省份不一致：仅表1=%s；仅表2=%s"
            % ("、".join(only_mix) or "无", "、".join(only_should) or "无")
        )
    if len(mix_names) != PROVINCE_COUNT:
        raise ValueError(
            "GN-95 省份数量应为 %d，实际 %d"
            % (PROVINCE_COUNT, len(mix_names))
        )
    missing_targets = sorted(
        name
        for name in mix_names
        if name not in MIX_TARGETS or name not in SHOULD_TARGETS
    )
    if missing_targets:
        raise ValueError(
            "GN-95 缺少目标值：%s" % "、".join(missing_targets)
        )

    raw_assess: dict[str, tuple[float, float]] = {}
    values: dict[str, tuple[float, float, float, float]] = {}
    for name in mix_names:
        mix_row = mix.provinces[name]
        should_row = should.provinces[name]
        mix_target = MIX_TARGETS[name]
        should_target = SHOULD_TARGETS[name]
        mix_raw = (
            (mix_row.total_post * mix_target - mix_row.mix_volume)
            * MIX_ASSESS_FACTOR
            / ASSESS_DIVISOR
        )
        should_raw = (
            (should_row.should_volume * should_target - should_row.done_volume)
            * SHOULD_ASSESS_FACTOR
            / ASSESS_DIVISOR
        )
        # 小于 0 的省份直接填 0.0
        raw_assess[name] = (mix_raw, should_raw)
        values[name] = (
            mix_row.mix_rate,
            mix_target,
            mix_raw if mix_raw > 0 else 0.0,
            should_row.rate,
            should_target,
            should_raw if should_raw > 0 else 0.0,
        )

    national_mix_assess = _round_one(
        sum(values[name][2] for name in mix_names)
    )
    national_should_assess = _round_one(
        sum(values[name][5] for name in mix_names)
    )

    # 奖励金额：只对模拟考核为 0.0 的省份计算占比并分配。
    eligible_mix = [
        name for name in mix_names if raw_assess[name][0] <= 0
    ]
    eligible_should = [
        name for name in mix_names if raw_assess[name][1] <= 0
    ]
    mix_bases: dict[str, float] = {}
    for name in eligible_mix:
        row = mix.provinces[name]
        mix_bases[name] = max(
            0.0,
            row.mix_volume - row.total_post * MIX_TARGETS[name],
        )
    should_bases: dict[str, float] = {}
    for name in eligible_should:
        row = should.provinces[name]
        # 2026-12-24 客户反馈口径：超目标业务量 =
        # 已集邮件量 − 应集邮件量 × 应集必集目标值
        should_bases[name] = max(
            0.0, row.done_volume - row.should_volume * SHOULD_TARGETS[name]
        )
    mix_base_sum = sum(mix_bases.values())
    should_base_sum = sum(should_bases.values())
    mix_rewards: dict[str, float] = {}
    for name in eligible_mix:
        mix_rewards[name] = (
            national_mix_assess * mix_bases[name] / mix_base_sum
            if mix_base_sum > 0
            else 0.0
        )
    should_rewards: dict[str, float] = {}
    for name in eligible_should:
        should_rewards[name] = (
            national_should_assess
            * SHOULD_REWARD_POOL_RATIO
            * should_bases[name]
            / should_base_sum
            if should_base_sum > 0
            else 0.0
        )

    ordered = sorted(
        list(mix.provinces),
        key=lambda name: values[name][0],
        reverse=True,
    )
    rows: list[AssessRow] = []
    for name in ordered:
        (
            mix_rate,
            mix_target,
            mix_assess,
            should_rate,
            should_target,
            should_assess,
        ) = values[name]
        rows.append(
            AssessRow(
                name=name,
                mix_rate=mix_rate,
                mix_target=mix_target,
                mix_assess=mix_assess,
                should_rate=should_rate,
                should_target=should_target,
                should_assess=should_assess,
                mix_reward=mix_rewards.get(name),
                should_reward=should_rewards.get(name),
            )
        )

    national = AssessRow(
        name=TOTAL_LABEL,
        mix_rate=mix.total.mix_rate,
        mix_target=MIX_TARGETS[TOTAL_LABEL],
        mix_assess=national_mix_assess,
        should_rate=should.total.rate,
        should_target=SHOULD_TARGETS[TOTAL_LABEL],
        should_assess=national_should_assess,
    )
    return AssessResult(national=national, provinces=tuple(rows))


# ---------------------------------------------------------------------------
# 结果工作簿
# ---------------------------------------------------------------------------

_THIN = Side(style="thin")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_TITLE_FONT = Font(name="方正小标宋简体", size=16, bold=True)
_HEADER_FONT = Font(name="微软雅黑", size=9, bold=True, color="FFFFFFFF")
_HEADER_FILL = PatternFill(fill_type="solid", fgColor="FFC00000")
_BODY_FONT = Font(name="微软雅黑", size=9)
_NAME_FONT = Font(name="微软雅黑", size=11)
_CENTER = Alignment(horizontal="center", vertical="center")
_HEADER_ALIGN = Alignment(
    horizontal="center", vertical="center", wrap_text=True
)

_RESULT_HEADER_ROWS = (
    ("A2", "省份"),
    ("B2", "混合收寄"),
    ("G2", "应集必集"),
    ("L2", "方案报送\n情况"),
    ("M2", "混合收寄-奖励金额"),
    ("N2", "应集必集-奖励金额"),
)

_RESULT_SUB_HEADERS = {
    "B": "混收率",
    "C": "目标值",
    "D": "差距",
    "E": "模拟考核（万元）",
    "F": "占全国比重",
    "G": "集包率",
    "H": "目标值",
    "I": "差距",
    "J": "模拟考核（万元）",
    "K": "占全国比重",
}

_RESULT_MERGES = (
    "A1:L1",
    "A2:A3",
    "B2:F2",
    "G2:K2",
    "L2:L3",
    "M2:M3",
    "N2:N3",
)


def _style_header(ws) -> None:
    for row in (2, 3):
        for col in range(1, 15):
            cell = ws.cell(row=row, column=col)
            cell.font = _HEADER_FONT
            cell.fill = _HEADER_FILL
            cell.alignment = _HEADER_ALIGN
            cell.border = _BORDER


def _write_result_sheet(ws, data_date: str, result: AssessResult) -> None:
    ws["A1"] = result_title(data_date)
    ws["A1"].font = _TITLE_FONT
    ws["A1"].alignment = _CENTER
    ws.row_dimensions[1].height = 21.0

    for coord, text in _RESULT_HEADER_ROWS:
        ws[coord] = text
    for column, text in _RESULT_SUB_HEADERS.items():
        ws["%s3" % column] = text
    for merged in _RESULT_MERGES:
        ws.merge_cells(merged)
    _style_header(ws)
    ws.row_dimensions[2].height = 14.25
    ws.row_dimensions[3].height = 28.5

    rows = [result.national] + list(result.provinces)
    for index, item in enumerate(rows):
        row = 4 + index
        ws.row_dimensions[row].height = 16.5
        is_total = index == 0

        name_cell = ws.cell(row=row, column=1, value=item.name)
        name_cell.font = _NAME_FONT
        name_cell.alignment = _CENTER
        name_cell.border = _BORDER

        values = {
            "B": (item.mix_rate, "0.0%"),
            "C": (item.mix_target, "0.0%"),
            "D": ("=C%d-B%d" % (row, row), "0.0%"),
            "E": (item.mix_assess, "0.0"),
            "F": (
                1 if is_total else "=E%d/E$4" % row,
                "0.0%",
            ),
            "G": (item.should_rate, "0.0%"),
            "H": (item.should_target, "0.0%"),
            "I": ("=H%d-G%d" % (row, row), "0.0%"),
            "J": (item.should_assess, "0.0"),
            "K": (
                1 if is_total else "=J%d/J$4" % row,
                "0.0%",
            ),
            "L": (None, "General"),
            "M": (item.mix_reward, "0.0"),
            "N": (item.should_reward, "0.0"),
        }
        for column, (value, number_format) in values.items():
            cell = ws["%s%d" % (column, row)]
            cell.value = value
            cell.font = _BODY_FONT
            cell.border = _BORDER
            cell.alignment = _CENTER
            cell.number_format = number_format

    widths = {
        "A": 10,
        "B": 10,
        "C": 12,
        "D": 10,
        "E": 16,
        "F": 12,
        "G": 10,
        "H": 10,
        "I": 10,
        "J": 16,
        "K": 12,
        "L": 10,
        "M": 18,
        "N": 18,
    }
    for column, width in widths.items():
        ws.column_dimensions[column].width = width


def build_result_workbook(
    folder: str, data_date: str, *, output_path: str = ""
) -> str:
    """读取两张原始表 → 计算 → 写出结果工作簿，返回结果文件路径。"""
    mix = read_mix_table(mix_raw_path(folder, data_date))
    should = read_should_table(should_raw_path(folder, data_date))
    result = compute_result(mix, should)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = RESULT_SHEET_NAME
    _write_result_sheet(sheet, data_date, result)
    workbook.create_sheet("Sheet2")
    workbook.create_sheet("Sheet3")

    target = output_path or result_path(folder, data_date)
    os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
    fd, staged = tempfile.mkstemp(
        prefix=".gn95_result_", suffix=".xlsx", dir=os.path.dirname(target) or "."
    )
    os.close(fd)
    try:
        workbook.save(staged)
        os.replace(staged, target)
    finally:
        if os.path.isfile(staged):
            try:
                os.remove(staged)
            except OSError:
                pass
        workbook.close()
    return target


def validate_result_workbook(path: str, data_date: str = "") -> list[str]:
    """校验结果文件结构（标题、表头、14 列 35 行与公式占位）。"""
    reasons: list[str] = []
    if not path or not os.path.isfile(path):
        return ["结果文件不存在：%s" % path]
    try:
        wb = load_workbook(path, data_only=False)
    except Exception as exc:  # noqa: BLE001
        return ["无法打开结果工作簿：%s" % exc]
    try:
        ws = wb[wb.sheetnames[0]]
        if data_date and ws["A1"].value != result_title(data_date):
            reasons.append(
                "标题不符：期望 %r，实际 %r"
                % (result_title(data_date), ws["A1"].value)
            )
        if ws.max_row != 35 or ws.max_column != 14:
            reasons.append(
                "尺寸不符：实际 %dx%d，期望 35x14"
                % (ws.max_row, ws.max_column)
            )
        if ws["A2"].value != "省份" or ws["B3"].value != "混收率":
            reasons.append("表头不符：A2=%r B3=%r" % (ws["A2"].value, ws["B3"].value))
        if ws["A4"].value != TOTAL_LABEL:
            reasons.append("首行应为全国，实际 %r" % ws["A4"].value)
        for row in range(4, 36):
            if ws["D%d" % row].value != "=C%d-B%d" % (row, row):
                reasons.append("D%d 未保留差距公式" % row)
                break
            if ws["I%d" % row].value != "=H%d-G%d" % (row, row):
                reasons.append("I%d 未保留差距公式" % row)
                break
        for row in range(5, 36):
            if ws["F%d" % row].value != "=E%d/E$4" % row:
                reasons.append("F%d 未保留占全国比重公式" % row)
                break
            if ws["K%d" % row].value != "=J%d/J$4" % row:
                reasons.append("K%d 未保留占全国比重公式" % row)
                break
    finally:
        wb.close()
    return reasons


def is_valid_result_workbook(path: str, data_date: str = "") -> bool:
    return not validate_result_workbook(path, data_date)
