# -*- coding: utf-8 -*-
"""TY-01 通用需求：新一代寄递平台批量账密检测。"""
from __future__ import annotations

DEMAND = "TY-01"
SCENE_NAME = "新一代寄递平台批量账密检测"
ENTRY_NAMES = ("intranet",)

STEP_CODES: dict[str, str] = {
    "TY-01": "intranet",
}

NEEDS_BROWSER_ENTRIES = frozenset({"intranet"})

# 账号之间的等待间隔（秒），避免短时间连续提交登录请求。
ACCOUNT_INTERVAL_SECONDS = 2.0

REPORT_FILE_NAME = "账号检测结果.html"
MAIL_SUBJECT_TEMPLATE = "[TY-01] 新一代账号检测异常账号通知（{count}个）"

# 检测结果 → 报告中的异常原因标签。未列入的状态原样展示。
STATUS_LABELS: dict[str, str] = {
    "success": "正常",
    "invalid_credentials": "用户名或密码错误",
    "account_locked": "账号已锁定",
    "account_disabled": "账号已停用",
    "password_change_required": "登录后需修改密码",
    "password_expired": "密码已过期",
    "org_not_available": "目标机构校验失败",
    "captcha_failed": "验证码识别失败（未能完成判定）",
    "unknown_error": "平台返回未识别的错误",
    "fail": "登录结果未确认",
    "probe_error": "检测执行异常",
    "not_checked": "未执行检测",
}
