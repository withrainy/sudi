# -*- coding: utf-8 -*-
"""统一调度：步骤代码 → 场景 + 入口（可挂 84 / 83 / 86 等任意已注册需求）。"""
from __future__ import annotations

import importlib
import pkgutil
import re
from typing import Any, Callable, Mapping, MutableMapping

from sudi_rpa.flow_params import (
    LOGIN_SESSION_KEY,
    TARGET_EMAILS_PARAM,
    parse_step_codes,
    parse_target_email_groups,
    resolve_target_emails,
)
from sudi_rpa import logger as slog
from sudi_rpa.result import begin_run, finish_run, make_biz_key

_ScenarioMod = Any
_SCENARIOS: dict[str, _ScenarioMod] = {}
_STEP_INDEX: dict[str, tuple[str, str]] = {}


def _ensure_registered() -> None:
    """自动加载 ``sudi_rpa.scenarios`` 下带 DEMAND+STEP_CODES 的包/模块（跳过 _ 私有名）。"""
    if _SCENARIOS:
        return
    import sudi_rpa.scenarios as pkg

    for info in pkgutil.iter_modules(pkg.__path__):
        if info.name.startswith("_"):
            continue
        try:
            mod = importlib.import_module("sudi_rpa.scenarios.%s" % info.name)
        except Exception:
            slog.error("加载场景失败: %s", info.name)
            continue
        demand = getattr(mod, "DEMAND", None)
        codes = getattr(mod, "STEP_CODES", None) or {}
        if not demand or not codes:
            continue
        _SCENARIOS[str(demand)] = mod
        for step_code, entry in codes.items():
            key = (step_code or "").strip()
            if key:
                _STEP_INDEX[key] = (str(demand), (entry or "").strip().lower())
        slog.info(
            "已注册场景 demand=%s steps=%d",
            demand,
            len(codes),
        )


def list_step_codes() -> list[str]:
    _ensure_registered()
    return sorted(_STEP_INDEX.keys())


def list_demands() -> list[str]:
    _ensure_registered()
    return sorted(_SCENARIOS.keys())


def resolve_step_code(step_code: str) -> tuple[str, str] | None:
    """步骤代码 → (需求代码, entry)。支持未在 STEP_CODES 登记的 ``{需求}-{entry}``。"""
    _ensure_registered()
    key = (step_code or "").strip()
    if not key:
        return None
    hit = _STEP_INDEX.get(key)
    if hit:
        return hit
    # FZ-84-1 / FZ-84-1-2 → demand=84-FZ + 任务级[+业务级]
    m_num = re.match(r"^([A-Za-z]{2})-(\d+)-(\d+)(?:-(\d+))?$", key)
    if m_num:
        dept, num = m_num.group(1), m_num.group(2)
        side = int(m_num.group(3))
        biz_raw = m_num.group(4)
        biz = int(biz_raw) if biz_raw is not None else None
        demand = "%s-%s" % (num, dept.upper())
        mod = _SCENARIOS.get(demand)
        if mod is None:
            return None
        resolve = getattr(mod, "resolve_entry_nums", None)
        entry = resolve(side, biz) if callable(resolve) else None
        if not entry:
            side_map = getattr(mod, "SIDE_BY_NUM", None) or {}
            if biz is None:
                entry = side_map.get(side)
            else:
                entry = ((getattr(mod, "BIZ_BY_SIDE_NUM", None) or {}).get(side) or {}).get(biz)
        if entry and entry in getattr(mod, "ENTRY_RUNNERS", {}):
            return demand, entry
    return None


def browser_open_plan(step_code: Any) -> tuple[bool, str]:
    """多步骤中是否需要壳侧 OpenBrowser，以及可选打开的首页。

    场景可选声明：
      NEEDS_BROWSER_ENTRIES = frozenset({"intranet", "report"})
      BROWSER_HOME_PAGE = "http://..."  # 可空：只启动浏览器，业务里再导航
    返回 (need, url)；url 为空表示仅拉起浏览器不先打开业务页。
    """
    _ensure_registered()
    for code in parse_step_codes(step_code):
        resolved = resolve_step_code(code)
        if not resolved:
            continue
        demand, entry = resolved
        mod = _SCENARIOS.get(demand)
        if mod is None:
            continue
        need_entries = getattr(mod, "NEEDS_BROWSER_ENTRIES", None) or ()
        if entry not in need_entries:
            continue
        url = str(getattr(mod, "BROWSER_HOME_PAGE", "") or "").strip()
        return True, url
    return False, ""


def _as_outcomes(raw: Any) -> list[dict[str, Any]]:
    if raw is None:
        return []
    if isinstance(raw, list):
        return [dict(x) for x in raw]
    return [dict(raw)]


def _stamp_step_code(
    outcomes: list[dict[str, Any]],
    *,
    demand: str,
    step_code: str,
) -> list[dict[str, Any]]:
    if not step_code:
        return outcomes
    for o in outcomes:
        o["step_code"] = step_code
        o["biz_key"] = make_biz_key(
            demand=str(o.get("demand") or demand),
            step_code=step_code,
            start_date=str(o.get("start_date") or ""),
            end_date=str(o.get("end_date") or ""),
        )
    return outcomes


def _unknown_step_outcomes(step_code: str) -> list[dict[str, Any]]:
    span = begin_run("?", (step_code or "?")[:32])
    return _stamp_step_code(
        [
            finish_run(
                span,
                ok=False,
                code="config_error",
                message="未知步骤代码: %r（未注册场景或 entry）" % step_code,
                step_code=step_code or "",
                error_type="UnknownStepCode",
            ).to_dict()
        ],
        demand="?",
        step_code=step_code or "",
    )


def _ensure_login_session(params: MutableMapping[str, Any]) -> dict[str, Any]:
    """登录会话按**登录体系**共用：{\"by_login_kind\": {\"quality_platform\": True}}。

    约定：同一次步骤列表里只放共用同一套登录的场景；不同登录不要混跑。
    """
    session = params.get(LOGIN_SESSION_KEY)
    if not isinstance(session, dict):
        session = {}
        params[LOGIN_SESSION_KEY] = session
    by_kind = session.get("by_login_kind")
    if not isinstance(by_kind, dict):
        by_kind = {}
        session["by_login_kind"] = by_kind
    return session


def run_step(
    step_code: Any,
    params: Mapping[str, Any],
    *,
    store_result_key: str = "",
    store: MutableMapping[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """步骤代码（单值/数组/逗号分隔）+ 流程参数。

    多步骤按序执行、outcome 合并。跨场景仅在**共用同一登录**时同批调度；
    登录按 login_kind 共用一次（如 quality_platform）。

    目标邮箱：单层字符串/一维数组 → 全步骤共用；双层数组 → 须与步骤代码一一对应。
    """
    codes = parse_step_codes(step_code)
    slog.info("run_step 开始 codes=%s", codes)
    if not codes:
        return _unknown_step_outcomes("")

    work_params: dict[str, Any] = dict(params)
    _ensure_login_session(work_params)

    try:
        email_groups = parse_target_email_groups(work_params.get("目标邮箱"))
        if len(email_groups) > 1 and len(email_groups) != len(codes):
            raise ValueError(
                "目标邮箱为双层数组时须与步骤代码一一对应（邮箱组 %d 个，步骤 %d 个）"
                % (len(email_groups), len(codes))
            )
    except ValueError as exc:
        span = begin_run("?", codes[0][:32] if codes else "?")
        return _stamp_step_code(
            [
                finish_run(
                    span,
                    ok=False,
                    code="config_error",
                    message=str(exc),
                    step_code=codes[0] if codes else "",
                    error_type="TargetEmailMismatch",
                ).to_dict()
            ],
            demand="?",
            step_code=codes[0] if codes else "",
        )

    all_outcomes: list[dict[str, Any]] = []
    for code in codes:
        resolved = resolve_step_code(code)
        if not resolved:
            all_outcomes.extend(_unknown_step_outcomes(code))
            continue
        demand, entry = resolved
        slog.info("run_step 执行 step=%s demand=%s entry=%s", code, demand, entry)
        step_params = dict(work_params)
        try:
            step_params[TARGET_EMAILS_PARAM] = resolve_target_emails(
                email_groups, codes, code
            )
        except ValueError as exc:
            all_outcomes.extend(
                _stamp_step_code(
                    [
                        finish_run(
                            begin_run(demand, entry),
                            ok=False,
                            code="config_error",
                            message=str(exc),
                            step_code=code,
                            error_type="TargetEmailMismatch",
                        ).to_dict()
                    ],
                    demand=demand,
                    step_code=code,
                )
            )
            continue
        part = _run_scenario(
            demand,
            entry,
            step_params,
            step_code=code,
            store_result_key="",
            store=None,
        )
        all_outcomes.extend(part)

    if store is not None and store_result_key:
        store[store_result_key] = all_outcomes
    return all_outcomes


def run_scenario(
    demand: str,
    entry: str,
    params: Mapping[str, Any],
    *,
    store_result_key: str = "",
    store: MutableMapping[str, Any] | None = None,
) -> list[dict[str, Any]]:
    slog.info("run_scenario 开始 demand=%s entry=%s", demand, entry)
    work_params: dict[str, Any] = dict(params)
    _ensure_login_session(work_params)
    if TARGET_EMAILS_PARAM not in work_params:
        groups = parse_target_email_groups(work_params.get("目标邮箱"))
        if groups:
            work_params[TARGET_EMAILS_PARAM] = groups[0]
    return _run_scenario(
        (demand or "").strip(),
        (entry or "").strip().lower(),
        work_params,
        step_code="",
        store_result_key=store_result_key,
        store=store,
    )


def _run_scenario(
    demand: str,
    entry: str,
    params: Mapping[str, Any],
    *,
    step_code: str,
    store_result_key: str,
    store: MutableMapping[str, Any] | None,
) -> list[dict[str, Any]]:
    _ensure_registered()
    mod = _SCENARIOS.get(demand)
    if mod is None:
        span = begin_run(demand or "?", entry or step_code or "?")
        return _stamp_step_code(
            [
                finish_run(
                    span,
                    ok=False,
                    code="config_error",
                    message="未注册需求: %s（在 sudi_rpa.scenarios 下提供 DEMAND+STEP_CODES）"
                    % demand,
                    step_code=step_code or "",
                    error_type="UnregisteredDemand",
                ).to_dict()
            ],
            demand=demand or "?",
            step_code=step_code or "",
        )

    runners: dict[str, Callable[[Any], Any]] = getattr(mod, "ENTRY_RUNNERS", {})
    if entry not in runners:
        span = begin_run(demand, entry)
        return _stamp_step_code(
            [
                finish_run(
                    span,
                    ok=False,
                    code="config_error",
                    message="需求 %s 无入口 %r" % (demand, entry),
                    step_code=step_code or "",
                    error_type="UnknownEntry",
                ).to_dict()
            ],
            demand=demand,
            step_code=step_code or "",
        )

    try:
        config = mod.config_for_entry(entry, params)
    except Exception as exc:
        slog.error("组装配置失败 step=%s: %s", step_code or (demand, entry), exc)
        span = begin_run(demand, entry)
        return _stamp_step_code(
            [
                finish_run(
                    span,
                    ok=False,
                    code="config_error",
                    message=str(exc),
                    step_code=step_code or "",
                    error_type=type(exc).__name__,
                ).to_dict()
            ],
            demand=demand,
            step_code=step_code or "",
        )

    slog.info("执行 step_code=%s demand=%s entry=%s", step_code or "-", demand, entry)
    outcomes = _stamp_step_code(
        _as_outcomes(runners[entry](config)),
        demand=demand,
        step_code=step_code or "",
    )
    if store is not None and store_result_key:
        store[store_result_key] = outcomes
    return outcomes
