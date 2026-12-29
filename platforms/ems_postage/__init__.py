# -*- coding: utf-8 -*-
"""寄递资费管理平台（客户损益系统）：登录、验证码、注销。

与 ``crm`` / ``xinyidai`` / ``quality_platform`` 同级。
"""
from sudi_rpa.platforms.ems_postage.const import (
    BASE,
    HOME_PAGE,
    LOGIN_KIND,
    LOGIN_PAGE,
)


def login(*args, **kwargs):
    from sudi_rpa.platforms.ems_postage.login import login as _login

    return _login(*args, **kwargs)


def login_from_params(*args, **kwargs):
    from sudi_rpa.platforms.ems_postage.login import (
        login_from_params as _login,
    )

    return _login(*args, **kwargs)


def logout(*args, **kwargs):
    from sudi_rpa.platforms.ems_postage.login import logout as _logout

    return _logout(*args, **kwargs)


def is_logged_in(*args, **kwargs):
    from sudi_rpa.platforms.ems_postage.login import (
        is_logged_in as _is_logged_in,
    )

    return _is_logged_in(*args, **kwargs)


__all__ = [
    "BASE",
    "HOME_PAGE",
    "LOGIN_KIND",
    "LOGIN_PAGE",
    "is_logged_in",
    "login",
    "login_from_params",
    "logout",
]
