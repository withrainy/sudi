# -*- coding: utf-8 -*-
"""新一代寄递平台（10.4.188.1）：登录、同源下载、场景基类。

与服质 ``platforms.quality_platform`` 同级；后续其它系统另建 platforms/<name>。
"""
from sudi_rpa.platforms.xinyidai.const import HOME_PAGE, LOGIN_KIND, SERVER_BASE

def login(*args, **kwargs):
    from sudi_rpa.platforms.xinyidai.login import login as _login
    return _login(*args, **kwargs)

__all__ = ["LOGIN_KIND", "SERVER_BASE", "HOME_PAGE", "login"]
