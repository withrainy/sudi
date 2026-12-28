# -*- coding: utf-8 -*-
"""FZ-101 对新旧两版 ``sudi_rpa`` 内核的最小兼容层（参考 FZ-97）。"""
from __future__ import annotations

import json
import os
from typing import Any, Mapping

try:  # pragma: no cover - 取决于部署的 sudi_rpa 版本
    from sudi_rpa.errors import LoginError  # type: ignore
except ImportError:  # pragma: no cover

    class LoginError(Exception):
        """旧内核没有 sudi_rpa.errors 时的本地替代（字段与新内核一致）。"""

        def __init__(
            self,
            message: str,
            *,
            status: str = "hard_fail",
            code: str = "login_failed",
        ) -> None:
            text = (message or "").strip() or "登录失败"
            super().__init__(text)
            self.status = (status or "hard_fail").strip() or "hard_fail"
            self.code = (code or "").strip() or (
                "password_change_required"
                if self.status == "password_change_required"
                else "login_failed"
            )


try:  # pragma: no cover - 取决于部署的 sudi_rpa 版本
    from sudi_rpa.platforms.quality_platform import (  # type: ignore
        LOGIN_KIND as QUALITY_LOGIN_KIND,
        HOME_PAGE as _QUALITY_HOME_PAGE,
        login as quality_login,
    )
except ImportError:  # pragma: no cover
    try:
        from sudi_rpa.logins.quality_platform import (  # type: ignore
            LOGIN_KIND as _old_login_kind,
            HOME_PAGE as _QUALITY_HOME_PAGE,
            login as _old_quality_login,
        )

        QUALITY_LOGIN_KIND = _old_login_kind
        quality_login = _old_quality_login
    except ImportError:
        QUALITY_LOGIN_KIND = "quality_platform"
        _QUALITY_HOME_PAGE = (
            "http://10.5.166.250:8012/frameWork/#/login"
            "?redirect=%2Fdepartment%2Fbase%2FdepartmentReport%2F201010"
        )

        def quality_login(**kwargs):  # type: ignore
            del kwargs
            return False


def quality_home_page() -> str:
    """服质主页面 URL（新旧包路径自适应）。"""
    return str(_QUALITY_HOME_PAGE)


# ---------------------------------------------------------------------------
# 飞书配置：新版 sudi_rpa.feishu_const；旧版缺失时本地等价实现
# ---------------------------------------------------------------------------
try:  # pragma: no cover - 取决于部署的 sudi_rpa 版本
    from sudi_rpa.feishu_const import (  # type: ignore
        credentials_ok,
        resolve_config_path,
        resolve_feishu_by_key,
    )
except ImportError:  # pragma: no cover
    DEFAULT_CONFIG_NAME = "feishu_config.json"
    DEFAULT_CONFIG_DIR = r"D:\RPA\config"

    def _pick(row: Mapping[str, Any], *keys: str) -> str:
        for key in keys:
            text = str(row.get(key) or "").strip()
            if text:
                return text
        return ""

    def resolve_config_dir(params: Mapping[str, Any] | None = None) -> str:
        if isinstance(params, Mapping):
            folder = _pick(params, "配置路径", "config_dir", "config_path")
            if folder:
                return os.path.expanduser(folder)
        return DEFAULT_CONFIG_DIR

    def resolve_config_path(
        params: Mapping[str, Any] | None = None,
        work_base: str = "",
    ) -> str:
        del work_base
        return os.path.join(resolve_config_dir(params), DEFAULT_CONFIG_NAME)

    def resolve_feishu_by_key(
        key: str,
        *,
        path: str = "",
        params: Mapping[str, Any] | None = None,
        store: Mapping[str, Mapping[str, Any]] | None = None,
    ) -> dict[str, Any]:
        cfg_path = (path or "").strip() or resolve_config_path(params)
        raw: Mapping[str, Any] = {}
        if isinstance(store, Mapping):
            entry = store.get(str(key or "").strip())
            if isinstance(entry, Mapping):
                raw = entry
        elif os.path.isfile(cfg_path):
            try:
                with open(cfg_path, "r", encoding="utf-8-sig") as stream:
                    table = json.load(stream)
                if isinstance(table, Mapping):
                    entry = table.get(str(key or "").strip())
                    if isinstance(entry, Mapping):
                        raw = entry
            except (OSError, ValueError, TypeError):
                raw = {}
        name = str(key or "").strip()
        return {
            "key": name,
            "group_name": _pick(raw, "群聊名", "group_name", "group", "name")
            or name,
            "app_id": _pick(raw, "app_id", "feishu_key", "appId"),
            "app_secret": _pick(
                raw, "app_secret", "feishu_secret", "appSecret"
            ),
            "chat_id": _pick(
                raw, "chat_id", "group_id", "feishu_group_id"
            ),
            "config_path": cfg_path,
        }

    def credentials_ok(cfg: Mapping[str, Any]) -> bool:
        return bool(
            str(cfg.get("app_id") or "").strip()
            and str(cfg.get("app_secret") or "").strip()
            and str(cfg.get("chat_id") or "").strip()
        )
