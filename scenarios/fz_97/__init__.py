# -*- coding: utf-8 -*-
"""FZ-97 每周 RPA 取数（服务质量部，登记册 8483-FZ97）。

一步内网：登录服务质量平台（智能判责）→ 按“统计报表”查询并导出 12 张原始表
→ 分两组发两封邮件至指定外网邮箱。

- 时间窗：**按周**。不指定日期时固定取上一自然周 ``-1w1 ~ -1w7`` = 上周一至上周日；
  周中运行也取上周整周（不是按执行日滚动的 T-7~T-1）。例：2026-12-21 所在周运行
  → 2026-12-14 ~ 2026-12-20。
- 表1-6（常规，外部投诉渠道）：投诉量率 / 投诉分类 / 投诉环节 /
  处理机构前十 / 收寄机构前十 / 投递机构前十。
- 表7-12（基础产品-特快专递 + 时限类）：特快时限投诉量率 / 特快时限投诉环节 /
  特快时限处理机构前十 / 特快时限收寄机构前十 / 特快时限投递机构前十 /
  特快时限运输机构前十。
- 邮件一主题：``服务质量部每周RPA取数- YYYYMMDD-MMDD``；
  邮件二主题：``服务质量部每周RPA取数（时限）- YYYYMMDD-MMDD``。
- 需求 4.1 的异常邮件预警按业务要求忽略：失败只记日志并返回失败 outcome；
  单表下载异常仍按需求重试三次。

步骤码：``FZ-97-1``（取数+发信）、``FZ-97-1-1``（仅取数）、
``FZ-97-1-2``（仅发信）；``FZ-97`` 兼容直接一步。
"""
from __future__ import annotations

from sudi_rpa.scenarios.fz_97._config import (
    IntranetConfig,
    config_for_entry,
    manual_date_range,
    resolve_date_range,
)
from sudi_rpa.scenarios.fz_97._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEFAULT_BASE_URL,
    DEMAND,
    DOWNLOAD_RETRY_TIMES,
    ENTRY_NAMES,
    FERRY_DONE_FILENAME,
    MAIL_DONE_FILENAME,
    REPORT_EXT,
    SCHEDULE_WEEKDAY,
    SIDE_BY_NUM,
    STEP_CODES,
    SUBJECT_PREFIX,
    WINDOW_END_OFFSET_DAYS,
    WINDOW_START_OFFSET_DAYS,
    resolve_entry_nums,
)
from sudi_rpa.scenarios.fz_97._dates import (
    calc_window,
    implied_run_date,
    period_dir_name,
    period_tag,
    period_work_dir,
    prepare_dirs,
)
from sudi_rpa.scenarios.fz_97._disk import (
    complete_periods_on_disk,
    existing_report_path,
    is_ferry_done,
    is_mail_done,
    is_report_complete,
    latest_complete_period,
    load_pipeline_from_disk,
    mail_attachment_paths,
    mail_done_groups,
    mail_done_record,
    mark_mail_done,
    missing_report_specs,
    plan_auto_backfill_periods,
    plan_intranet_periods,
    plan_mail_periods,
    reports_complete,
)
from sudi_rpa.scenarios.fz_97._intranet import (
    ensure_logged_in,
    plan_work_items,
    run_ferry,
    run_intranet,
    run_mail,
    run_report,
    send_ferry,
    send_pending_mails,
)
from sudi_rpa.scenarios.fz_97._page import (
    apply_filters,
    download_report,
    ensure_report_page,
    export_xlsx,
    filter_fields,
    pick_login_session,
    report_page_url,
    restore_quality_home,
    run_pipeline,
    validate_report_bytes,
    wait_query_done,
)
from sudi_rpa.scenarios.fz_97._reports import (
    APPEAL_TYPE_ALL,
    APPEAL_TYPE_TIMELIMIT,
    DIMENSION_FIRST_BASE_PRODUCT,
    DIMENSION_SECOND_EXPRESS,
    DUTY_LINK_CODES,
    GROUP1_KEYS,
    GROUP2_KEYS,
    MAIL_GROUPS,
    MAIL_GROUPS_BY_KEY,
    REPORTS,
    REPORTS_BY_KEY,
    TICKET_FROM_EXTERNAL,
    MailGroup,
    ReportSpec,
    mail_attachment_names,
    mail_subject,
    report_filename,
    report_filename_candidates,
)

ENTRY_RUNNERS = {
    "intranet": run_intranet,
    "report": run_report,
    "mail": run_mail,
    "ferry": run_ferry,
}

# 壳 OpenBrowser：仅取数入口需要浏览器；仅发信读盘不开页
NEEDS_BROWSER_ENTRIES = frozenset({"intranet", "report"})
BROWSER_HOME_PAGE = ""

__all__ = [
    "APPEAL_TYPE_ALL",
    "APPEAL_TYPE_TIMELIMIT",
    "BACKFILL_LOOKBACK_DAYS",
    "BIZ_BY_SIDE_NUM",
    "BROWSER_HOME_PAGE",
    "DEFAULT_BASE_URL",
    "DEMAND",
    "DIMENSION_FIRST_BASE_PRODUCT",
    "DIMENSION_SECOND_EXPRESS",
    "DOWNLOAD_RETRY_TIMES",
    "DUTY_LINK_CODES",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "FERRY_DONE_FILENAME",
    "GROUP1_KEYS",
    "GROUP2_KEYS",
    "IntranetConfig",
    "MAIL_DONE_FILENAME",
    "MAIL_GROUPS",
    "MAIL_GROUPS_BY_KEY",
    "MailGroup",
    "NEEDS_BROWSER_ENTRIES",
    "REPORTS",
    "REPORTS_BY_KEY",
    "REPORT_EXT",
    "ReportSpec",
    "SCHEDULE_WEEKDAY",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "SUBJECT_PREFIX",
    "TICKET_FROM_EXTERNAL",
    "WINDOW_END_OFFSET_DAYS",
    "WINDOW_START_OFFSET_DAYS",
    "apply_filters",
    "calc_window",
    "complete_periods_on_disk",
    "config_for_entry",
    "download_report",
    "ensure_logged_in",
    "ensure_report_page",
    "existing_report_path",
    "export_xlsx",
    "filter_fields",
    "implied_run_date",
    "is_ferry_done",
    "is_mail_done",
    "is_report_complete",
    "latest_complete_period",
    "load_pipeline_from_disk",
    "mail_attachment_names",
    "mail_attachment_paths",
    "mail_done_groups",
    "mail_done_record",
    "mail_subject",
    "manual_date_range",
    "mark_mail_done",
    "missing_report_specs",
    "period_dir_name",
    "period_tag",
    "period_work_dir",
    "pick_login_session",
    "plan_auto_backfill_periods",
    "plan_intranet_periods",
    "plan_mail_periods",
    "plan_work_items",
    "prepare_dirs",
    "report_filename",
    "report_filename_candidates",
    "report_page_url",
    "reports_complete",
    "resolve_date_range",
    "resolve_entry_nums",
    "restore_quality_home",
    "run_ferry",
    "run_intranet",
    "run_mail",
    "run_pipeline",
    "run_report",
    "send_ferry",
    "send_pending_mails",
    "validate_report_bytes",
    "wait_query_done",
]
