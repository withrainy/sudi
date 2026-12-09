# -*- coding: utf-8 -*-
"""包内可传播业务异常：场景 raise → execute_step 捕获 → outcome，不依赖写回 glv。"""
from __future__ import annotations


class LoginError(Exception):
    """登录失败（含密码错误、需改密等）；应中止后续业务区间。"""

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
        if (code or "").strip():
            self.code = code.strip()
        elif self.status == "password_change_required":
            self.code = "password_change_required"
        else:
            self.code = "login_failed"
