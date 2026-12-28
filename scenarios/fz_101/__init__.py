# -*- coding: utf-8 -*-
"""FZ-101 抖音正向业务工单未解决明细（外网获取整理 → 内网匹配 → 外网发飞书）。

需求来源：``source_documents/-FZ101``《抖音正向业务工单未解决明细导出需求书》。

外网应用 ``抖音正向工单未解决明细提取`` 负责：

1. 飞书群「抖音正向物流-邮政客服质量沟通群」前一日发送的最新版本
   ``邮政正向yyyyMMdd工单履约解决率明细.xlsx``（卡片「查看数据明细」链接）；
2. 置顶共享文档《邮政未解决明细》（wiki 链接固定、数据更新）；
3. 按需求书清洗为两张结果表；
4. 两张结果表通过外网邮箱发送到内网（主题 ``[FZ-101][RESULT][数据日期]``）。

内网入口 ``intranet``（步骤码 ``FZ-101-1``，复用现有服质内网壳，不单独新建
设计器应用，交付形式同 FZ-97）负责：
5. 从邮箱取结果表 → 按平台指定模板上传 → 查询工单下载 → 合并收寄信息列；
6. 内网 SMTP 发送最终两张结果表 + 话术（摆渡主题 ``[FZ-101][未解决明细][日期~日期][FEISHU]``）。

外网通用邮箱壳 ``外网邮箱内容发送飞书`` 扫描到该摆渡邮件后，调用本场景
``ferry_feishu`` 把话术 + 两张结果表发送到全国业务对接群（``FERRY_KEY`` 配置）。

注意：注册阶段只导入标准库常量（``_const``）；其余模块在调用时按需导入，
避免旧版 ``sudi_rpa`` 缺少 errors / platforms / feishu_const / extranet_const
等模块时直接导致场景注册失败。
"""
from __future__ import annotations

import importlib
from typing import Any, Mapping

from sudi_rpa.scenarios.fz_101._const import (
    BACKFILL_LOOKBACK_DAYS,
    BIZ_BY_SIDE_NUM,
    DEMAND,
    DOWNLOAD_RETRY_TIMES,
    ENTRY_NAMES,
    FEISHU_CHAT_ID,
    FEISHU_CONFIG_KEY,
    FEISHU_GROUP_NAME,
    FERRY_DONE_FILENAME,
    FERRY_KEY,
    FERRY_MAIL_EARLIEST,
    QUALITY_HOME_PAGE,
    READY_FILENAME,
    RESULT1_NAME_TEMPLATE,
    RESULT2_NAME_TEMPLATE,
    SIDE_BY_NUM,
    STEP_CODES,
    TABLE1_NAME_TEMPLATE,
    TABLE2_FILENAME,
    TABLE2_WIKI_TOKEN,
    resolve_entry_nums,
)

# 外网飞书开放接口无需浏览器；内网服质平台需要浏览器（壳 OpenBrowser）
NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})
BROWSER_HOME_PAGE = QUALITY_HOME_PAGE


def config_for_entry(entry: str, params: Mapping[str, Any]) -> Any:
    from sudi_rpa.scenarios.fz_101._config import (
        config_for_entry as _impl,
    )

    return _impl(entry, params)


def plan_work_items(entry: str, params: Mapping[str, Any]) -> list[dict[str, Any]]:
    from sudi_rpa.scenarios.fz_101._intranet import (
        plan_work_items as _impl,
    )

    return _impl(entry, params)


def run_extranet(config: Any) -> list[dict[str, Any]]:
    from sudi_rpa.scenarios.fz_101._extranet import (
        run_extranet as _impl,
    )

    return _impl(config)


def run_intranet(config: Any) -> list[dict[str, Any]]:
    from sudi_rpa.scenarios.fz_101._intranet import (
        run_intranet as _impl,
    )

    return _impl(config)


ENTRY_RUNNERS = {
    "extranet": run_extranet,
    "intranet": run_intranet,
}

# 名称 → (相对模块, 属性)。按需导入，注册时不加载业务依赖。
_LAZY_EXPORTS: dict[str, tuple[str, str]] = {
    "ExtranetConfig": ("._config", "ExtranetConfig"),
    "IntranetConfig": ("._config", "IntranetConfig"),
    "clean_table1": ("._clean", "clean_table1"),
    "clean_table2": ("._clean", "clean_table2"),
    "read_table1": ("._clean", "read_table1"),
    "read_table2": ("._clean", "read_table2"),
    "write_table1_result": ("._clean", "write_table1_result"),
    "write_table2_result": ("._clean", "write_table2_result"),
    "date_dir": ("._disk", "date_dir"),
    "is_ready": ("._disk", "is_ready"),
    "plan_config_items": ("._disk", "plan_config_items"),
    "plan_intranet_work_items": ("._disk", "plan_intranet_work_items"),
    "processed_message_days": ("._disk", "processed_message_days"),
    "raw_table1_name": ("._disk", "raw_table1_name"),
    "raw_table2_name": ("._disk", "raw_table2_name"),
    "ready_data_dates": ("._disk", "ready_data_dates"),
    "record_processed_day": ("._disk", "record_processed_day"),
    "result1_name": ("._disk", "result1_name"),
    "result2_name": ("._disk", "result2_name"),
    "date_from_ms": ("._dates", "date_from_ms"),
    "date_label": ("._dates", "date_label"),
    "normalize_date_text": ("._dates", "normalize_date_text"),
    "today_shanghai": ("._dates", "today_shanghai"),
    "ymd_compact": ("._dates", "ymd_compact"),
    "ymd_from_compact": ("._dates", "ymd_from_compact"),
    "run_items": ("._extranet", "run_items"),
    "FeishuClient": ("._feishu", "FeishuClient"),
    "FeishuError": ("._feishu", "FeishuError"),
    "extract_table1_candidates": ("._feishu", "extract_table1_candidates"),
    "fetch_sheet_workbook_by_date": (
        "._feishu",
        "fetch_sheet_workbook_by_date",
    ),
    "select_table1_candidate": ("._feishu", "select_table1_candidate"),
    "ferry_feishu": ("._ferry", "ferry_feishu"),
    "run_ferry": ("._ferry", "run_ferry"),
    "restore_quality_home": ("._platform", "restore_quality_home"),
}


def __getattr__(name: str) -> Any:
    target = _LAZY_EXPORTS.get(name)
    if target is None:
        raise AttributeError(
            "module %r has no attribute %r" % (__name__, name)
        )
    module_name, attr = target
    module = importlib.import_module(module_name, __name__)
    value = getattr(module, attr)
    globals()[name] = value
    return value


__all__ = [
    "BACKFILL_LOOKBACK_DAYS",
    "BIZ_BY_SIDE_NUM",
    "BROWSER_HOME_PAGE",
    "DEMAND",
    "DOWNLOAD_RETRY_TIMES",
    "ENTRY_NAMES",
    "ENTRY_RUNNERS",
    "ExtranetConfig",
    "FERRY_DONE_FILENAME",
    "FERRY_KEY",
    "FERRY_MAIL_EARLIEST",
    "FEISHU_CHAT_ID",
    "FEISHU_CONFIG_KEY",
    "FEISHU_GROUP_NAME",
    "FeishuClient",
    "FeishuError",
    "IntranetConfig",
    "NEEDS_BROWSER_ENTRIES",
    "READY_FILENAME",
    "RESULT1_NAME_TEMPLATE",
    "RESULT2_NAME_TEMPLATE",
    "SIDE_BY_NUM",
    "STEP_CODES",
    "TABLE1_NAME_TEMPLATE",
    "TABLE2_FILENAME",
    "TABLE2_WIKI_TOKEN",
    "clean_table1",
    "clean_table2",
    "config_for_entry",
    "date_dir",
    "date_from_ms",
    "date_label",
    "extract_table1_candidates",
    "ferry_feishu",
    "fetch_sheet_workbook_by_date",
    "is_ready",
    "normalize_date_text",
    "plan_config_items",
    "plan_intranet_work_items",
    "plan_work_items",
    "processed_message_days",
    "raw_table1_name",
    "raw_table2_name",
    "read_table1",
    "read_table2",
    "ready_data_dates",
    "record_processed_day",
    "resolve_entry_nums",
    "restore_quality_home",
    "run_ferry",
    "result1_name",
    "result2_name",
    "run_extranet",
    "run_intranet",
    "run_items",
    "select_table1_candidate",
    "today_shanghai",
    "write_table1_result",
    "write_table2_result",
    "ymd_compact",
    "ymd_from_compact",
]
