# -*- coding: utf-8 -*-
"""速递 RPA 业务包：场景入口 + toolkit + platforms。"""
from __future__ import annotations

from pathlib import Path


def _read_version() -> str:
    path = Path(__file__).with_name("VERSION")
    try:
        text = path.read_text(encoding="utf-8").strip()
        return text or "0.0.0"
    except OSError:
        return "0.0.0"


__version__ = _read_version()

from sudi_rpa.extranet_pipeline import run_mailbox_extranet
from sudi_rpa.runner import (
    browser_open_plan,
    execute_step,
    list_demands,
    list_step_codes,
    logout,
    plan_step,
    resolve_step_code,
    run_scenario,
    run_step,
)

__all__ = [
    "plan_step",
    "execute_step",
    "logout",
    "run_step",
    "run_scenario",
    "run_mailbox_extranet",
    "list_step_codes",
    "list_demands",
    "resolve_step_code",
    "browser_open_plan",
    "__version__",
]