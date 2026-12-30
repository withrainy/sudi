# -*- coding: utf-8 -*-
"""FZ-101 外网入口：飞书群看板 + 共享文档 → 两张未解决工单明细表。

本轮范围（用户明确）：
1. 外网获取：前一日群消息中最晚版本的看板文件；共享文档《邮政未解决明细》。
2. 整理文件：按需求书清洗成两张结果表，落盘到
   ``{基础文件夹路径}/FZ-101/{数据日期}/``。

不发送摆渡邮件、不操作内网服务平台、不推送飞书群；异常邮件预警按业务要求忽略。
"""
from __future__ import annotations

import datetime as dt
import os
import time
import traceback
from typing import Any, Mapping
from urllib.parse import urlparse

from sudi_rpa import logger as slog
from sudi_rpa.result import run_guard
from sudi_rpa.scenarios.fz_101._compat import resolve_feishu_by_key
from sudi_rpa.scenarios.fz_101._clean import (
    read_table1,
    read_table2,
    write_table1_result,
    write_table2_result,
)
from sudi_rpa.scenarios.fz_101._config import (
    ExtranetConfig,
    config_for_entry,
)
from sudi_rpa.scenarios.fz_101._const import (
    DEMAND,
    FEISHU_CHAT_ID,
    TABLE2_FILENAME,
    TABLE2_WIKI_TOKEN,
)
from sudi_rpa.scenarios.fz_101._dates import normalize_date_text
from sudi_rpa.scenarios.fz_101._disk import (
    current_target_message_date,
    date_dir,
    is_ready,
    plan_config_items,
    raw_table2_name,
    record_processed_day,
    result1_name,
    result2_name,
    write_meta,
    write_ready,
)
from sudi_rpa.scenarios.fz_101._feishu import (
    FeishuClient,
    FeishuError,
    extract_table1_candidates,
    fetch_sheet_workbook_by_date,
    select_table1_candidate,
)
from sudi_rpa.scenarios.fz_101._extranet_mail import send_pending_mails
from sudi_rpa.scenarios.fz_101._fs import replace_file


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------
def _outcome_base(
    *,
    work_dir: str = "",
    data_date: str = "",
    modules: Any = None,
    errors: Any = None,
) -> dict[str, Any]:
    out: dict[str, Any] = {
        "work_dir": work_dir,
        "start_date": data_date,
        "end_date": data_date,
    }
    if modules is not None:
        out["modules_json"] = modules
    if errors:
        out["errors_json"] = list(errors)
    return out


def _remove(path: str) -> None:
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def _url_brief(url: str) -> str:
    try:
        parsed = urlparse(str(url or ""))
        return "%s://%s%s" % (parsed.scheme, parsed.netloc, parsed.path)
    except Exception:
        return str(url or "")[:200]


def _build_client(config: ExtranetConfig) -> tuple[FeishuClient, str, Mapping[str, Any]]:
    cfg = resolve_feishu_by_key(config.feishu_key, path=config.feishu_config_path)
    app_id = str(cfg.get("app_id") or "").strip()
    app_secret = str(cfg.get("app_secret") or "").strip()
    if not app_id or not app_secret:
        raise FeishuError(
            "FZ-101 飞书凭据不齐全 key=%r config=%r"
            % (config.feishu_key, cfg.get("config_path"))
        )
    chat_id = str(config.chat_id or cfg.get("chat_id") or FEISHU_CHAT_ID).strip()
    if not chat_id:
        raise FeishuError("FZ-101 缺少飞书群 chat_id")
    return FeishuClient(app_id, app_secret), chat_id, cfg


def _fetch_messages(
    client: FeishuClient,
    chat_id: str,
    *,
    max_pages: int,
    retries: int,
    delay: float,
) -> tuple[list[dict[str, Any]], list[str]]:
    errors: list[str] = []
    attempts = max(1, int(retries or 1))
    for attempt in range(1, attempts + 1):
        try:
            return (
                client.list_chat_messages(
                    chat_id, page_size=50, max_pages=max_pages
                ),
                errors,
            )
        except Exception as exc:
            errors.append(
                "拉取群消息第%d次失败：%s: %s" % (attempt, type(exc).__name__, exc)
            )
            slog.warning("FZ-101 拉取群消息失败（第%s/%s次）：%s", attempt, attempts, exc)
            if attempt < attempts:
                time.sleep(max(0.0, float(delay or 0)))
    raise FeishuError(errors[-1] if errors else "拉取群消息失败")


# ---------------------------------------------------------------------------
# 单个业务项
# ---------------------------------------------------------------------------
def _process_entry(
    config: ExtranetConfig,
    client: FeishuClient,
    candidates: list[dict[str, Any]],
    entry: Mapping[str, Any],
    *,
    current_message_date: str,
) -> dict[str, Any]:
    work_root = config.work_dir
    manual = bool(entry.get("manual"))
    message_date = str(entry.get("message_date") or "").strip()
    manual_data_date = str(entry.get("data_date") or "").strip()

    if manual:
        candidate = select_table1_candidate(candidates, data_date=manual_data_date)
    else:
        candidate = select_table1_candidate(candidates, message_date=message_date)

    if candidate is None:
        if manual:
            return {
                "ok": False,
                "code": "no_data",
                "message": "飞书群未找到数据日期 %s 的看板文件" % manual_data_date,
                **_outcome_base(work_dir=work_root, data_date=manual_data_date),
            }
        if message_date == current_message_date:
            return {
                "ok": False,
                "code": "no_data",
                "message": "飞书群前一日（%s）无看板数据" % message_date,
                **_outcome_base(work_dir=work_root),
            }
        # 补数窗口内该日群里本就没有看板数据：记录并跳过，不反复告警
        record_processed_day(
            work_root, message_date, status="no_data"
        )
        return {
            "ok": True,
            "code": "skipped",
            "message": "飞书群 %s 无看板数据，跳过补数" % message_date,
            **_outcome_base(work_dir=work_root),
        }

    file_date_hint = str(candidate.get("file_date") or "")
    entry_label = " ".join(
        part
        for part in (
            ("message_date=%s" % message_date) if message_date else "",
            ("data_date=%s" % manual_data_date) if manual_data_date else "",
            ("file_date=%s" % file_date_hint) if file_date_hint else "",
            ("file=%s" % candidate.get("file_name"))
            if candidate.get("file_name")
            else "",
        )
        if part
    ) or "data_date=?"
    slog.info(
        "FZ-101 待下载表1 %s url=%s",
        entry_label,
        _url_brief(str(candidate.get("url") or "")),
    )
    if not manual and file_date_hint and is_ready(work_root, file_date_hint):
        slog.info(
            "FZ-101 %s 结果已存在，跳过 message_date=%s",
            file_date_hint,
            message_date,
        )
        record_processed_day(
            work_root,
            message_date,
            data_date=file_date_hint,
            status="ok",
        )
        return {
            "ok": True,
            "code": "skipped",
            "message": "FZ-101 %s 结果已存在，跳过" % file_date_hint,
            **_outcome_base(
                work_dir=date_dir(work_root, file_date_hint),
                data_date=file_date_hint,
            ),
        }

    os.makedirs(work_root, exist_ok=True)
    tmp_table1 = os.path.join(work_root, ".tmp_table1.xlsx")
    _remove(tmp_table1)

    # ---------------------- 表1：看板文件下载 + 校验 ----------------------
    attempts = max(1, int(config.retries or 1))
    delay = max(0.0, float(config.retry_delay or 0))
    errors1: list[str] = []
    table1_result: dict[str, Any] | None = None
    for attempt in range(1, attempts + 1):
        try:
            client.download_url(candidate["url"], tmp_table1)
            table1_result = read_table1(tmp_table1)
            if manual and table1_result["data_date"] != manual_data_date:
                raise ValueError(
                    "表1数据日期 %s 与手工数据日期 %s 不一致"
                    % (table1_result["data_date"], manual_data_date)
                )
            break
        except Exception as exc:
            errors1.append(
                "表1 %s 第%d次失败：%s: %s"
                % (entry_label, attempt, type(exc).__name__, exc)
            )
            slog.warning(
                "FZ-101 表1下载/校验失败 %s（第%s/%s次）：%s",
                entry_label,
                attempt,
                attempts,
                exc,
            )
            _remove(tmp_table1)
            table1_result = None
            if attempt < attempts:
                time.sleep(delay)
    if table1_result is None:
        _remove(tmp_table1)
        return {
            "ok": False,
            "code": "download_error",
            "message": "FZ-101 表1下载失败（%s，已重试 %s 次）：%s"
            % (entry_label, attempts, errors1[-1] if errors1 else ""),
            **_outcome_base(work_dir=work_root, errors=errors1),
        }

    data_date = str(table1_result["data_date"])
    slog.info(
        "FZ-101 表1下载完成 data_date=%s file=%s 结果行数=%s 原始行数=%s",
        data_date,
        candidate.get("file_name"),
        table1_result.get("row_count"),
        table1_result.get("total"),
    )
    if not manual and is_ready(work_root, data_date):
        _remove(tmp_table1)
        record_processed_day(
            work_root,
            message_date,
            data_date=data_date,
            status="ok",
        )
        return {
            "ok": True,
            "code": "skipped",
            "message": "FZ-101 %s 结果已存在，跳过" % data_date,
            **_outcome_base(
                work_dir=date_dir(work_root, data_date),
                data_date=data_date,
            ),
        }

    folder = date_dir(work_root, data_date)
    os.makedirs(folder, exist_ok=True)
    raw1_final = os.path.join(folder, str(candidate["file_name"]))
    replace_file(tmp_table1, raw1_final)
    tmp_table2 = os.path.join(folder, ".tmp_table2.xlsx")
    _remove(tmp_table2)
    slog.info(
        "FZ-101 开始处理表2 data_date=%s file=%s wiki_token=%s",
        data_date,
        raw_table2_name(),
        TABLE2_WIKI_TOKEN,
    )

    # ---------------------- 表2：共享文档下载 + 清洗 ----------------------
    errors2: list[str] = []
    table2_result: dict[str, Any] | None = None
    table2_source = ""
    obj_token = ""
    for attempt in range(1, attempts + 1):
        try:
            if not obj_token:
                node = client.get_wiki_node(TABLE2_WIKI_TOKEN)
                obj_token = str(node.get("obj_token") or "").strip()
                if not obj_token:
                    raise FeishuError("共享文档 wiki 节点未返回 obj_token")
            try:
                client.export_sheet(
                    obj_token,
                    tmp_table2,
                    poll_interval=config.export_poll_interval,
                    max_polls=config.export_poll_times,
                )
                table2_source = "drive_export"
            except Exception as export_exc:
                slog.warning(
                    "FZ-101 表2云文档导出失败 data_date=%s，改用表格 API 读取：%s",
                    data_date,
                    export_exc,
                )
                _remove(tmp_table2)
                fetch_sheet_workbook_by_date(
                    client, obj_token, data_date, tmp_table2
                )
                table2_source = "sheets_api"
            table2_result = read_table2(tmp_table2, data_date)
            break
        except Exception as exc:
            errors2.append(
                "表2 data_date=%s file=%s 第%d次失败：%s: %s"
                % (data_date, raw_table2_name(), attempt, type(exc).__name__, exc)
            )
            slog.warning(
                "FZ-101 表2下载/校验失败 data_date=%s file=%s（第%s/%s次）：%s",
                data_date,
                raw_table2_name(),
                attempt,
                attempts,
                exc,
            )
            _remove(tmp_table2)
            table2_result = None
            if attempt < attempts:
                time.sleep(delay)
    if table2_result is None:
        _remove(tmp_table2)
        return {
            "ok": False,
            "code": "download_error",
            "message": "FZ-101 表2下载/整理失败（data_date=%s，已重试 %s 次）：%s"
            % (data_date, attempts, errors2[-1] if errors2 else ""),
            **_outcome_base(
                work_dir=folder, data_date=data_date, errors=errors2
            ),
        }

    slog.info(
        "FZ-101 表2下载完成 data_date=%s source=%s sheet=%s 行数=%s 匹配=%s",
        data_date,
        table2_source,
        table2_result.get("sheet"),
        table2_result.get("row_count"),
        table2_result.get("matched"),
    )

    raw2_final = os.path.join(folder, raw_table2_name())
    replace_file(tmp_table2, raw2_final)

    res1_path = os.path.join(folder, result1_name(data_date))
    res2_path = os.path.join(folder, result2_name(data_date))
    write_table1_result(res1_path, table1_result)
    write_table2_result(res2_path, table2_result)

    meta = {
        "demand": DEMAND,
        "data_date": data_date,
        "message_date": message_date,
        "message_id": str(candidate.get("message_id") or ""),
        "table1_file": os.path.basename(raw1_final),
        "table1_source_url": str(candidate.get("url") or ""),
        "table1_rows": int(table1_result.get("row_count") or 0),
        "table1_total": int(table1_result.get("total") or 0),
        "table2_file": os.path.basename(raw2_final),
        "table2_source": table2_source,
        "table2_sheet": str(table2_result.get("sheet") or ""),
        "table2_matched": int(table2_result.get("matched") or 0),
        "table2_rows": int(table2_result.get("row_count") or 0),
        "result1_file": os.path.basename(res1_path),
        "result2_file": os.path.basename(res2_path),
        "finished_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    write_meta(folder, meta)
    write_ready(folder, data_date)

    if not manual:
        record_processed_day(
            work_root,
            message_date,
            data_date=data_date,
            status="ok",
        )

    modules = {
        "table1": raw1_final,
        "table2": raw2_final,
        "result1": res1_path,
        "result2": res2_path,
        "table1_rows": meta["table1_rows"],
        "table2_rows": meta["table2_rows"],
        "table2_source": table2_source,
    }
    return {
        "ok": True,
        "code": "success",
        "message": "FZ-101 外网获取整理完成 data_date=%s（表1 %s 行，表2 %s 行）"
        % (data_date, meta["table1_rows"], meta["table2_rows"]),
        **_outcome_base(work_dir=folder, data_date=data_date, modules=modules),
    }


# ---------------------------------------------------------------------------
# 运行入口
# ---------------------------------------------------------------------------
def run_items(config: ExtranetConfig) -> list[dict[str, Any]]:
    try:
        entries = plan_config_items(config)
    except Exception as exc:
        return [
            {
                "ok": False,
                "code": "config_error",
                "message": str(exc),
                **_outcome_base(work_dir=config.work_dir),
            }
        ]
    outcomes: list[dict[str, Any]] = []
    if not entries:
        slog.info(
            "FZ-101 近 %s 日消息已处理，检查待补发结果邮件",
            config.backfill_lookback_days,
        )
    else:
        os.makedirs(config.work_dir, exist_ok=True)
        try:
            client, chat_id, _cfg = _build_client(config)
        except Exception as exc:
            outcomes.append(
                {
                    "ok": False,
                    "code": "config_error",
                    "message": str(exc),
                    **_outcome_base(work_dir=config.work_dir),
                }
            )
        else:
            pages = int(config.message_pages or 0)
            if pages <= 0:
                pages = 20 if config.data_date else 6
            try:
                messages, fetch_errors = _fetch_messages(
                    client,
                    chat_id,
                    max_pages=pages,
                    retries=config.retries,
                    delay=config.retry_delay,
                )
            except Exception as exc:
                outcomes.append(
                    {
                        "ok": False,
                        "code": "feishu_error",
                        "message": "FZ-101 拉取飞书群消息失败：%s" % exc,
                        **_outcome_base(
                            work_dir=config.work_dir, errors=[str(exc)]
                        ),
                    }
                )
            else:
                if fetch_errors:
                    slog.warning(
                        "FZ-101 拉取群消息曾失败后重试成功：%s", fetch_errors
                    )
                candidates = extract_table1_candidates(messages)
                try:
                    current_message_date = current_target_message_date(config)
                except ValueError as exc:
                    outcomes.append(
                        {
                            "ok": False,
                            "code": "config_error",
                            "message": str(exc),
                            **_outcome_base(work_dir=config.work_dir),
                        }
                    )
                    current_message_date = ""
                    candidates = None
                if candidates is not None:
                    candidate_send_dates = {
                        str(item.get("send_date") or "") for item in candidates
                    }
                    for entry in entries:
                        message_date = str(entry.get("message_date") or "")
                        if (
                            not entry.get("manual")
                            and message_date
                            and message_date != current_message_date
                            and message_date not in candidate_send_dates
                        ):
                            # 补数窗口内该消息日本来就没有看板文件，记录后静默跳过
                            record_processed_day(
                                config.work_dir, message_date, status="no_data"
                            )
                            continue
                        try:
                            outcomes.append(
                                _process_entry(
                                    config,
                                    client,
                                    candidates,
                                    entry,
                                    current_message_date=current_message_date,
                                )
                            )
                        except Exception as exc:
                            slog.error(
                                "FZ-101 处理业务项异常 entry=%s: %s\n%s",
                                entry,
                                exc,
                                traceback.format_exc(),
                            )
                            data_date = normalize_date_text(
                                entry.get("data_date") or ""
                            )
                            outcomes.append(
                                {
                                    "ok": False,
                                    "code": "internal_error",
                                    "error_type": type(exc).__name__,
                                    "message": "FZ-101 处理失败：%s" % exc,
                                    **_outcome_base(
                                        work_dir=config.work_dir,
                                        data_date=data_date,
                                        errors=[str(exc)],
                                    ),
                                }
                            )
    return send_pending_mails(config, outcomes)


def plan_work_items(entry: str, params: Mapping[str, Any]) -> list[dict[str, Any]]:
    """runner.plan_step 标准入口：``(entry, params) -> work_items``。"""
    config = config_for_entry(entry, params)
    return plan_config_items(config)


def run_extranet(config: ExtranetConfig) -> list[dict[str, Any]]:
    """外网获取 + 整理文件（一步）。"""

    def _body() -> list[dict[str, Any]]:
        return run_items(config)

    return run_guard(DEMAND, "run_extranet", _body)
