# -*- coding: utf-8 -*-
"""统一调度：步骤代码 → 场景 + 入口（可挂 84 / 83 / 86 等任意已注册需求）。

推荐壳编排（新一代及后续内网壳）：
  1. ``plan_step`` —— 是否继续、是否开浏览器、待跑 work_items（不登录）
  2. 若 ``continue`` 为假 → 按 ``ok``/``code`` ``stop_success`` / ``stop_failure``
  3. 若需浏览器 → 开浏览器 → ``execute_step``（登录/业务）→ ``logged_in`` 则 ``logout``
  4. ``summarize(outcomes)`` → stop_*

``run_step`` 仍返回 ``list[outcome]``，兼容旧服质壳；新壳请用 ``plan_step`` + ``execute_step``。
"""
from __future__ import annotations

import importlib
import pkgutil
import re
import traceback
from typing import Any, Callable, Mapping, MutableMapping

from urllib.parse import urlparse

from sudi_rpa.errors import LoginError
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
# 已成功 import 的模块名；有模块加载失败时不完全短路，下一次调用可重试失败项
# （例如新增场景包后同一个设计器进程不重启也能重新注册）。
_REGISTERED_NAMES: set[str] = set()
_REGISTRY_COMPLETE = False


def _ensure_registered() -> None:
    """自动加载 ``sudi_rpa.scenarios`` 下带 DEMAND+STEP_CODES 的包/模块（跳过 _ 私有名）。"""
    global _REGISTRY_COMPLETE
    if _REGISTRY_COMPLETE:
        return
    import sudi_rpa.scenarios as pkg

    had_failure = False
    for info in pkgutil.iter_modules(pkg.__path__):
        if info.name.startswith("_") or info.name in _REGISTERED_NAMES:
            continue
        try:
            mod = importlib.import_module("sudi_rpa.scenarios.%s" % info.name)
        except Exception as exc:  # noqa: BLE001 — 单个场景失败不影响其它场景
            had_failure = True
            slog.error(
                "加载场景失败: %s: %s: %s\n%s",
                info.name,
                type(exc).__name__,
                exc,
                traceback.format_exc(),
            )
            continue
        _REGISTERED_NAMES.add(info.name)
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
    _REGISTRY_COMPLETE = not had_failure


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
    # FZ-84-1 / FZ-84-1-2 → demand=FZ-84 + 任务级[+业务级]（统一「部门-号」）
    m_num = re.match(r"^([A-Za-z]{2})-(\d+)-(\d+)(?:-(\d+))?$", key)
    if m_num:
        dept, num = m_num.group(1), m_num.group(2)
        side = int(m_num.group(3))
        biz_raw = m_num.group(4)
        biz = int(biz_raw) if biz_raw is not None else None
        demand = "%s-%s" % (dept.upper(), num)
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
    """登录会话按**登录体系**共用：{\"by_login_kind\": {\"xinyidai\": True}}。

    仅在同一次 ``execute_step`` / ``run_step`` 的 params 副本内维护，不写回壳 glv。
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


def _session_logged_in(session: Mapping[str, Any] | None) -> bool:
    if not isinstance(session, Mapping):
        return False
    by_kind = session.get("by_login_kind")
    if not isinstance(by_kind, Mapping):
        return False
    return any(bool(v) for v in by_kind.values())


def _session_login_kinds(session: Mapping[str, Any] | None) -> list[str]:
    if not isinstance(session, Mapping):
        return []
    by_kind = session.get("by_login_kind")
    if not isinstance(by_kind, Mapping):
        return []
    return [str(kind).strip() for kind, flag in by_kind.items() if flag and str(kind).strip()]


def detect_login_kind_from_url(url: str) -> str:
    """按当前页面 URL 的主域名 / IP 识别所属平台 login_kind。"""
    text = str(url or "").strip()
    if not text:
        return ""
    try:
        host = (urlparse(text).hostname or "").strip().lower()
    except Exception:  # noqa: BLE001
        host = ""
    if not host:
        return ""
    if host == "sd.crm.chinapost.com.cn" or host.endswith(".crm.chinapost.com.cn"):
        return "crm"
    if host == "10.4.188.1":
        return "xinyidai"
    if host == "10.5.166.250":
        return "quality_platform"
    if host in ("10.4.233.215", "10.2.194.235", "10.3.51.209"):
        return "ems_postage"
    return ""


def detect_current_login_kind() -> str:
    """读取当前浏览器页面 location.href，按主域名/IP 识别平台。"""
    try:
        from packages.webdriver import webClient

        url = str(webClient.execute_script("return location.href || '';") or "").strip()
    except Exception as exc:  # noqa: BLE001
        slog.warning("探测当前浏览器页面地址失败: %s", exc)
        return ""
    kind = detect_login_kind_from_url(url)
    if kind:
        slog.info("按当前页面主机识别平台 login_kind=%s url=%s", kind, url[:120])
    return kind


def _logout_handler(login_kind: str):
    kind = (login_kind or "").strip()
    if kind == "xinyidai":
        from sudi_rpa.platforms.xinyidai.login import logout as _logout

        return _logout
    if kind == "crm":
        from sudi_rpa.platforms.crm.login import logout as _logout

        return _logout
    if kind == "quality_platform":
        from sudi_rpa.platforms.quality_platform.login import logout as _logout

        return _logout
    if kind == "ems_postage":
        from sudi_rpa.platforms.ems_postage.login import logout as _logout

        return _logout
    return None


def logout(login_kinds: Any = None) -> dict[str, Any]:
    """壳通用注销入口。优先按 ``login_kinds`` 分发；未传时自动按当前页面主域名/IP 识别。

    ``login_kinds`` 可以是 ``execute_step`` 的返回 dict、kind 列表，或单个 kind 字符串。
    """
    if isinstance(login_kinds, Mapping):
        login_kinds = login_kinds.get("login_kinds")
    kinds: list[str] = []
    if isinstance(login_kinds, str):
        kinds = [login_kinds.strip()] if login_kinds.strip() else []
    elif isinstance(login_kinds, (list, tuple)):
        kinds = [str(item).strip() for item in login_kinds if str(item).strip()]
    if not kinds:
        detected = detect_current_login_kind()
        if detected:
            kinds = [detected]
    done: list[dict[str, Any]] = []
    skipped: list[str] = []
    for kind in kinds:
        handler = _logout_handler(kind)
        if handler is None:
            slog.info("login_kind=%s 无注销实现，跳过", kind)
            skipped.append(kind)
            continue
        try:
            ok = bool(handler())
            done.append({"kind": kind, "ok": ok})
            slog.info("已注销 login_kind=%s ok=%s", kind, ok)
        except Exception as exc:  # noqa: BLE001
            slog.warning("注销失败 login_kind=%s: %s", kind, exc)
            done.append({"kind": kind, "ok": False, "error": str(exc)})
    if not kinds:
        slog.info("本次无 login_kind 且未识别当前页面平台，跳过注销")
    return {"ok": True, "done": done, "skipped": skipped}


def _normalize_work_item(raw: Any, *, step_code: str, demand: str, entry: str) -> dict[str, Any]:
    if isinstance(raw, Mapping):
        start = str(raw.get("start_date") or raw.get("data_date") or "").strip()[:10]
        end = str(raw.get("end_date") or start).strip()[:10]
        item = dict(raw)
        item["start_date"] = start
        item["end_date"] = end or start
        item.setdefault("step_code", step_code)
        item.setdefault("demand", demand)
        item.setdefault("entry", entry)
        return item
    if isinstance(raw, (list, tuple)) and len(raw) >= 2:
        start = str(raw[0] or "").strip()[:10]
        end = str(raw[1] or "").strip()[:10]
        return {
            "start_date": start,
            "end_date": end or start,
            "step_code": step_code,
            "demand": demand,
            "entry": entry,
        }
    text = str(raw or "").strip()[:10]
    return {
        "start_date": text,
        "end_date": text,
        "step_code": step_code,
        "demand": demand,
        "entry": entry,
    }


def _plan_one_step(
    step_code: str,
    params: Mapping[str, Any],
) -> dict[str, Any]:
    """单步骤预判；不登录、不开浏览器。"""
    resolved = resolve_step_code(step_code)
    if not resolved:
        return {
            "continue": False,
            "ok": False,
            "code": "unknown_step",
            "message": "未知步骤代码: %r（未注册场景或 entry）" % step_code,
            "need_browser": False,
            "browser_url": "",
            "work_items": [],
            "step_code": step_code,
            "demand": "",
            "entry": "",
        }
    demand, entry = resolved
    mod = _SCENARIOS.get(demand)
    if mod is None:
        return {
            "continue": False,
            "ok": False,
            "code": "config_error",
            "message": "未注册需求: %s" % demand,
            "need_browser": False,
            "browser_url": "",
            "work_items": [],
            "step_code": step_code,
            "demand": demand,
            "entry": entry,
        }
    try:
        config = mod.config_for_entry(entry, params)
    except Exception as exc:
        return {
            "continue": False,
            "ok": False,
            "code": "config_error",
            "message": str(exc),
            "need_browser": False,
            "browser_url": "",
            "work_items": [],
            "step_code": step_code,
            "demand": demand,
            "entry": entry,
        }

    need_entries = getattr(mod, "NEEDS_BROWSER_ENTRIES", None) or ()
    browser_url = str(getattr(mod, "BROWSER_HOME_PAGE", "") or "").strip()
    planner_items = getattr(mod, "plan_work_items", None)
    work_items: list[dict[str, Any]] = []
    if callable(planner_items):
        try:
            raw_items = planner_items(entry, params) or []
        except Exception as exc:
            return {
                "continue": False,
                "ok": False,
                "code": "config_error",
                "message": "plan_work_items 失败: %s" % exc,
                "need_browser": False,
                "browser_url": "",
                "work_items": [],
                "step_code": step_code,
                "demand": demand,
                "entry": entry,
            }
        work_items = [
            _normalize_work_item(x, step_code=step_code, demand=demand, entry=entry)
            for x in raw_items
        ]
        if not work_items:
            return {
                "continue": False,
                "ok": True,
                "code": "nothing_to_do",
                "message": "近窗已齐，无需执行",
                "need_browser": False,
                "browser_url": "",
                "work_items": [],
                "step_code": step_code,
                "demand": demand,
                "entry": entry,
            }
        need_browser = entry in need_entries
        return {
            "continue": True,
            "ok": True,
            "code": "ok",
            "message": "待执行 %d 项" % len(work_items),
            "need_browser": need_browser,
            "browser_url": browser_url if need_browser else "",
            "work_items": work_items,
            "step_code": step_code,
            "demand": demand,
            "entry": entry,
        }

    # 兼容旧场景：仅有 plan_need_browser / NEEDS_BROWSER_ENTRIES
    if entry in need_entries:
        planner = getattr(mod, "plan_need_browser", None)
        need_now = True
        if callable(planner):
            try:
                need_now = bool(planner(entry, params))
            except Exception as exc:
                slog.warning(
                    "plan_need_browser 失败 demand=%s entry=%s: %s；保守继续",
                    demand,
                    entry,
                    exc,
                )
                need_now = True
        if not need_now:
            return {
                "continue": False,
                "ok": True,
                "code": "nothing_to_do",
                "message": "近窗已齐，无需执行",
                "need_browser": False,
                "browser_url": "",
                "work_items": [],
                "step_code": step_code,
                "demand": demand,
                "entry": entry,
            }
        return {
            "continue": True,
            "ok": True,
            "code": "ok",
            "message": "待执行",
            "need_browser": True,
            "browser_url": browser_url,
            "work_items": [],
            "step_code": step_code,
            "demand": demand,
            "entry": entry,
        }

    return {
        "continue": True,
        "ok": True,
        "code": "ok",
        "message": "待执行",
        "need_browser": False,
        "browser_url": "",
        "work_items": [],
        "step_code": step_code,
        "demand": demand,
        "entry": entry,
    }


def plan_step(step_code: Any, params: Mapping[str, Any] | None = None) -> dict[str, Any]:
    """壳推荐入口①：预判是否继续、是否开浏览器、列出待跑业务日/区间。

    不登录、不改浏览器。返回字段：
      continue / ok / code / message / need_browser / browser_url / work_items / steps
    code: ok | nothing_to_do | config_error | unknown_step
    """
    _ensure_registered()
    work_params: Mapping[str, Any] = params if isinstance(params, Mapping) else {}
    codes = parse_step_codes(step_code)
    slog.info("plan_step 开始 codes=%s", codes)
    if not codes:
        return {
            "continue": False,
            "ok": False,
            "code": "unknown_step",
            "message": "步骤代码为空",
            "need_browser": False,
            "browser_url": "",
            "work_items": [],
            "steps": [],
        }

    steps: list[dict[str, Any]] = []
    work_items: list[dict[str, Any]] = []
    need_browser = False
    browser_url = ""
    for code in codes:
        one = _plan_one_step(code, work_params)
        steps.append(one)
        if one.get("need_browser"):
            need_browser = True
            if not browser_url:
                browser_url = str(one.get("browser_url") or "")
        work_items.extend(list(one.get("work_items") or []))

    # 任一配置/未知步骤 → 失败中止
    bad = next((s for s in steps if not s.get("ok")), None)
    if bad is not None:
        out = {
            "continue": False,
            "ok": False,
            "code": str(bad.get("code") or "config_error"),
            "message": str(bad.get("message") or "预判失败"),
            "need_browser": False,
            "browser_url": "",
            "work_items": work_items,
            "steps": steps,
        }
        slog.info("plan_step 结束 continue=False code=%s message=%s", out["code"], out["message"])
        return out

    # 全部 nothing_to_do
    if all(str(s.get("code") or "") == "nothing_to_do" for s in steps):
        out = {
            "continue": False,
            "ok": True,
            "code": "nothing_to_do",
            "message": "近窗已齐，无需执行",
            "need_browser": False,
            "browser_url": "",
            "work_items": [],
            "steps": steps,
        }
        slog.info("plan_step 结束 continue=False code=nothing_to_do")
        return out

    runnable = [s for s in steps if s.get("continue")]
    out = {
        "continue": True,
        "ok": True,
        "code": "ok",
        "message": "待执行 %d 步 / %d 项"
        % (len(runnable), len(work_items) if work_items else len(runnable)),
        "need_browser": need_browser,
        "browser_url": browser_url if need_browser else "",
        "work_items": work_items,
        "steps": steps,
    }
    slog.info(
        "plan_step 结束 continue=True need_browser=%s items=%d message=%s",
        need_browser,
        len(work_items),
        out["message"],
    )
    return out


def browser_open_plan(step_code: Any, params: Any = None) -> tuple[bool, str]:
    """兼容旧壳：是否开浏览器 + url。新壳请用 ``plan_step``。"""
    plan = plan_step(step_code, params if isinstance(params, Mapping) else {})
    if not plan.get("continue"):
        return False, ""
    if not plan.get("need_browser"):
        return False, ""
    return True, str(plan.get("browser_url") or "")


def _login_error_outcomes(exc: LoginError, *, step_code: str = "") -> list[dict[str, Any]]:
    span = begin_run("?", (step_code or "login")[:32])
    return _stamp_step_code(
        [
            finish_run(
                span,
                ok=False,
                code=str(exc.code or "login_failed"),
                message=str(exc),
                step_code=step_code or "",
                error_type="LoginError",
                login_status=str(exc.status or ""),
            ).to_dict()
        ],
        demand="?",
        step_code=step_code or "",
    )


def _run_codes(
    codes: list[str],
    work_params: dict[str, Any],
    *,
    email_groups: list[tuple[str, ...]],
) -> list[dict[str, Any]]:
    all_outcomes: list[dict[str, Any]] = []
    for code in codes:
        resolved = resolve_step_code(code)
        if not resolved:
            all_outcomes.extend(_unknown_step_outcomes(code))
            continue
        demand, entry = resolved
        slog.info("执行 step=%s demand=%s entry=%s", code, demand, entry)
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
    return all_outcomes


def execute_step(
    step_code: Any,
    params: Mapping[str, Any],
    *,
    store_result_key: str = "",
    store: MutableMapping[str, Any] | None = None,
) -> dict[str, Any]:
    """壳推荐入口③：登录 + 业务循环；捕获 ``LoginError`` 为单条 outcome。

    返回：
      outcomes: list[dict]
      logged_in: bool   # 是否已成功登录（壳据此决定注销，无需写 glv）
      login_kinds: list[str]  # 本次成功登录的 login_kind，供通用 logout 分发
      ok: bool
      message: str
      code: str
    """
    codes = parse_step_codes(step_code)
    slog.info("execute_step 开始 codes=%s", codes)
    if not codes:
        outcomes = _unknown_step_outcomes("")
        return {
            "outcomes": outcomes,
            "logged_in": False,
            "login_kinds": [],
            "ok": False,
            "code": "config_error",
            "message": outcomes[0].get("message") if outcomes else "步骤代码为空",
        }

    work_params: dict[str, Any] = dict(params)
    session = _ensure_login_session(work_params)

    try:
        email_groups = parse_target_email_groups(work_params.get("目标邮箱"))
        if len(email_groups) > 1 and len(email_groups) != len(codes):
            raise ValueError(
                "目标邮箱为双层数组时须与步骤代码一一对应（邮箱组 %d 个，步骤 %d 个）"
                % (len(email_groups), len(codes))
            )
    except ValueError as exc:
        span = begin_run("?", codes[0][:32] if codes else "?")
        outcomes = _stamp_step_code(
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
        return {
            "outcomes": outcomes,
            "logged_in": False,
            "login_kinds": [],
            "ok": False,
            "code": "config_error",
            "message": str(exc),
        }

    try:
        outcomes = _run_codes(codes, work_params, email_groups=email_groups)
    except LoginError as exc:
        slog.error("登录失败中止后续: %s", exc)
        outcomes = _login_error_outcomes(exc, step_code=codes[0] if codes else "")
        logged_in = _session_logged_in(session)
        login_kinds = _session_login_kinds(session)
        if store is not None and store_result_key:
            store[store_result_key] = outcomes
        return {
            "outcomes": outcomes,
            "logged_in": logged_in,
            "login_kinds": login_kinds,
            "ok": False,
            "code": str(exc.code or "login_failed"),
            "message": str(exc),
        }

    if store is not None and store_result_key:
        store[store_result_key] = outcomes

    logged_in = _session_logged_in(session)
    login_kinds = _session_login_kinds(session)
    ok = all(bool(o.get("ok")) for o in outcomes) if outcomes else True
    if not outcomes:
        message = "近窗已齐，无需执行"
        code = "nothing_to_do"
    elif len(outcomes) == 1:
        message = str(outcomes[0].get("message") or ("完成" if ok else "执行失败"))
        code = str(outcomes[0].get("code") or ("success" if ok else "internal_error"))
    else:
        fail_n = sum(1 for o in outcomes if not o.get("ok"))
        message = "执行 %d 段（失败 %d）" % (len(outcomes), fail_n)
        code = "success" if ok else "partial_failure"
        # 登录类失败优先用其文案（多段时也让壳主 message 可读）
        for o in outcomes:
            if not o.get("ok") and str(o.get("code") or "") in (
                "login_failed",
                "password_change_required",
            ):
                message = str(o.get("message") or message)
                code = str(o.get("code") or code)
                break

    slog.info(
        "execute_step 结束 ok=%s logged_in=%s login_kinds=%s code=%s outcomes=%d",
        ok,
        logged_in,
        login_kinds,
        code,
        len(outcomes),
    )
    return {
        "outcomes": outcomes,
        "logged_in": logged_in,
        "login_kinds": login_kinds,
        "ok": ok,
        "code": code,
        "message": message,
    }


def run_step(
    step_code: Any,
    params: Mapping[str, Any],
    *,
    store_result_key: str = "",
    store: MutableMapping[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """兼容旧壳：返回 ``list[outcome]``（内部走 ``execute_step``）。新壳请用 ``execute_step``。"""
    result = execute_step(
        step_code,
        params,
        store_result_key=store_result_key,
        store=store,
    )
    return list(result.get("outcomes") or [])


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
    try:
        return _run_scenario(
            (demand or "").strip(),
            (entry or "").strip().lower(),
            work_params,
            step_code="",
            store_result_key=store_result_key,
            store=store,
        )
    except LoginError as exc:
        slog.error("run_scenario 登录失败: %s", exc)
        outcomes = _login_error_outcomes(exc)
        if store is not None and store_result_key:
            store[store_result_key] = outcomes
        return outcomes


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
