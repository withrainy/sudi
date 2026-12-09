# -*- coding: utf-8 -*-
"""统一异常类型。

所有对外抛出的异常都继承 :class:`ToolkitError`，调用方可以只 catch 一个基类。
"""
from __future__ import annotations

__all__ = [
    "ToolkitError",
    "ConfigError",
    "HTTPError",
    "FeishuAPIError",
    "MailError",
]


class ToolkitError(Exception):
    """工具模块所有异常的基类。"""


class ConfigError(ToolkitError, ValueError):
    """配置缺失或不合法（比如没有 app_id、端口不是数字）。"""


class HTTPError(ToolkitError):
    """网络层失败：连接失败、超时、重试耗尽、非预期状态码。"""

    def __init__(self, message, status=None, url=None, body=None):
        super().__init__(message)
        self.status = status
        self.url = url
        self.body = body


class FeishuAPIError(ToolkitError):
    """飞书业务错误：HTTP 200 但 ``code != 0``。

    :ivar code: 飞书错误码，例如 ``99991663``（token 无效）。
    :ivar msg: 飞书返回的 ``msg``。
    :ivar log_id: 飞书返回的 ``error.log_id``，排障时可直接给飞书工单。
    :ivar path: 出错的接口路径。
    """

    def __init__(self, message, code=None, msg=None, log_id=None, status=None, path=None):
        super().__init__(message)
        self.code = code
        self.msg = msg
        self.log_id = log_id
        self.status = status
        self.path = path

    @property
    def is_token_invalid(self):
        """token 过期/无效类错误，调用方可用它决定是否刷新后重试。"""
        return self.code in (99991661, 99991663, 99991668, 99991677)


class MailError(ToolkitError):
    """SMTP / IMAP 相关失败。"""
