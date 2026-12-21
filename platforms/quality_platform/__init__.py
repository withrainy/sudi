# -*- coding: utf-8 -*-
"""服质质量管理平台：登录（账密+滑块）。

与新一代 ``platforms.xinyidai`` 同级。
"""
from sudi_rpa.platforms.quality_platform.login import (
    HOME_PAGE,
    LOGIN_KIND,
    SYS_TYPE_CANDIDATES,
    login,
    logout,
)

__all__ = ["LOGIN_KIND", "HOME_PAGE", "SYS_TYPE_CANDIDATES", "login", "logout"]
