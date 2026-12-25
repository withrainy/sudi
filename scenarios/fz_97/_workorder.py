# -*- coding: utf-8 -*-
"""FZ-97 下载引擎的兼容导出（对应 FZ-84 的 ``_workorder`` 模块名）。

实现拆分为：

- ``_dates``：上一自然周（上周一~上周日）窗口、日期段、区间目录；
- ``_reports``：12 张表定义与需求文件命名；
- ``_page``：FineReport 页面内 INIT / SET_PARAMS / EXPORT 与校验。

此前从 FZ-84 迁移的调用方若按 ``_workorder.calc_window`` /
``_workorder.run_pipeline`` 导入，可直接使用这里的导出。
"""
from __future__ import annotations

from sudi_rpa.scenarios.fz_97._dates import (
    calc_window,
    implied_run_date,
    period_dir_name,
    period_tag,
    period_work_dir,
    prepare_dirs,
)
from sudi_rpa.scenarios.fz_97._page import (
    DEFAULT_BASE_URL,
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
    DUTY_LINK_CODES,
    MAIL_GROUPS,
    REPORTS,
    REPORTS_BY_KEY,
    ReportSpec,
    mail_subject,
    report_filename,
)

# FZ-84 里 ``download_raw(web_client, module, start, end, out_dir)`` 的适配：
# module 用需求表号 "1".."12"。
def download_raw(
    web_client,
    module,
    start: str,
    end: str,
    out_dir: str,
    **kwargs,
) -> str:
    return download_report(
        web_client, REPORTS_BY_KEY[str(module)], start, end, out_dir, **kwargs
    )


__all__ = [
    "DEFAULT_BASE_URL",
    "DUTY_LINK_CODES",
    "MAIL_GROUPS",
    "REPORTS",
    "REPORTS_BY_KEY",
    "ReportSpec",
    "apply_filters",
    "calc_window",
    "download_raw",
    "download_report",
    "ensure_report_page",
    "export_xlsx",
    "filter_fields",
    "implied_run_date",
    "mail_subject",
    "period_dir_name",
    "period_tag",
    "period_work_dir",
    "pick_login_session",
    "prepare_dirs",
    "report_filename",
    "report_page_url",
    "restore_quality_home",
    "run_pipeline",
    "validate_report_bytes",
    "wait_query_done",
]
