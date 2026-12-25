# -*- coding: utf-8 -*-
"""FZ-97 对新旧两版 ``sudi_rpa`` 内核的最小兼容层。

设计器 / 前置机上的 ``sudi_rpa`` 可能还停留在旧版：

- 早期版本没有 ``sudi_rpa.errors`` 模块（因此也没有 ``LoginError``）；
- 服质登录原先位于 ``sudi_rpa.logins.quality_platform``，后来才迁到
  ``sudi_rpa.platforms.quality_platform``。

只做 import 兼容，不改旧内核；新版存在时一律优先用新版。
"""
from __future__ import annotations

# ---------------------------------------------------------------------------
# LoginError：新版 sudi_rpa.errors；旧版没有时退化为本地同名异常
# ---------------------------------------------------------------------------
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


# ---------------------------------------------------------------------------
# 服质登录：新版 platforms.quality_platform；旧版 logins.quality_platform
# ---------------------------------------------------------------------------
try:  # pragma: no cover - 取决于部署的 sudi_rpa 版本
    from sudi_rpa.platforms.quality_platform import (  # type: ignore
        LOGIN_KIND as QUALITY_LOGIN_KIND,
        login as quality_login,
    )
except ImportError:  # pragma: no cover
    from sudi_rpa.logins.quality_platform import (  # type: ignore
        LOGIN_KIND as _old_login_kind,
        login as _old_quality_login,
    )

    QUALITY_LOGIN_KIND = _old_login_kind
    quality_login = _old_quality_login


def quality_home_page() -> str:
    """服质主页面 URL（新旧包路径的自适应读取；每次调用以便测试/配置覆盖）。"""
    try:
        from sudi_rpa.platforms.quality_platform import HOME_PAGE  # type: ignore

        return str(HOME_PAGE)
    except ImportError:
        from sudi_rpa.logins.quality_platform import HOME_PAGE  # type: ignore

        return str(HOME_PAGE)
