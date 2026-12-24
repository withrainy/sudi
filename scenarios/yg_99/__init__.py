# -*- coding: utf-8 -*-
"""YG-99 违规投交包裹柜自提点邮件统计表取数（登记册 8482-YG99）。

一步内网：登录新一代寄递平台（机构代码 00003500）→ 按数据日 t-1 导出
数据表1（省维度 t-1）、数据表2（省维度 t-2）、数据表3（地市维度）、
数据表4（机构维度）→ 生成《违规投交包裹柜自提点邮件统计_yyyyMMdd.xlsx》
与五段通报文字 → 内网直发邮件（四张原始表 + 结果文件，通报文字为正文）。

注意：需求 4.1 的「异常邮件预警」按业务要求忽略，不实现预警邮件。
"""
from __future__ import annotations

from sudi_rpa.platforms.xinyidai.const import HOME_PAGE
from sudi_rpa.scenarios.yg_99._config import IntranetConfig, config_for_entry
from sudi_rpa.scenarios.yg_99._const import (
    BACKFILL_LOOKBACK_DAYS,
    DEFAULT_OFFSET_DAYS,
    DEMAND,
    ENTRY_NAMES,
    NEEDS_BROWSER_ENTRIES,
    ORG_CODE,
    PROVINCES,
    RESULT_FILE_TEMPLATE,
    SCENE_NAME,
    STAGE_TARGETS,
    STEP_CODES,
    TABLE_CITY,
    TABLE_FILE_TEMPLATES,
    TABLE_KINDS,
    TABLE_ORG,
    TABLE_PROVINCE_T1,
    TABLE_PROVINCE_T2,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.yg_99._disk import (
    clear_scene_outputs,
    data_date_for_run,
    is_ready,
    list_ready_dates,
    notice_path,
    plan_data_dates,
    previous_date,
    result_file_name,
    result_path,
    scene_day_dir,
    table_file_name,
    table_path,
    table_query_date,
    tables_complete,
    yyyymmdd,
)
from sudi_rpa.scenarios.yg_99._intranet import (
    plan_need_browser,
    plan_work_items,
    run_intranet,
)
from sudi_rpa.scenarios.yg_99._report import (
    ReportResult,
    build_notice,
    build_report,
    build_report_from_folder,
    build_result_workbook,
    compose_notice,
    compute_result_rows,
    default_template_path,
    load_stage_targets,
    read_city_table,
    read_notice_text,
    read_org_table,
    read_province_table,
    short_province,
    template_path,
    validate_raw_table,
    validate_result_workbook,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
}

# 新一代壳：插件直接打开 CAS 登录页
BROWSER_HOME_PAGE = HOME_PAGE

__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BROWSER_HOME_PAGE",
    "DEFAULT_OFFSET_DAYS",
    "DEMAND",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "HOME_PAGE",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "ORG_CODE",
    "PROVINCES",
    "RESULT_FILE_TEMPLATE",
    "ReportResult",
    "SCENE_NAME",
    "STAGE_TARGETS",
    "STEP_CODES",
    "TABLE_CITY",
    "TABLE_FILE_TEMPLATES",
    "TABLE_KINDS",
    "TABLE_ORG",
    "TABLE_PROVINCE_T1",
    "TABLE_PROVINCE_T2",
    "build_notice",
    "build_report",
    "build_report_from_folder",
    "build_result_workbook",
    "clear_scene_outputs",
    "compose_notice",
    "compute_result_rows",
    "config_for_entry",
    "data_date_for_run",
    "default_template_path",
    "is_ready",
    "list_ready_dates",
    "load_stage_targets",
    "notice_path",
    "plan_data_dates",
    "plan_need_browser",
    "plan_work_items",
    "previous_date",
    "read_city_table",
    "read_notice_text",
    "read_org_table",
    "read_province_table",
    "resolve_entry_nums",
    "result_file_name",
    "result_path",
    "scene_day_dir",
    "short_province",
    "table_file_name",
    "table_path",
    "table_query_date",
    "tables_complete",
    "template_path",
    "validate_raw_table",
    "validate_result_workbook",
    "yyyymmdd",
]
