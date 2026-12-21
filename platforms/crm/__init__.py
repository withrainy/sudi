# -*- coding: utf-8 -*-
"""CRM（sd.crm.chinapost.com.cn）：登录、身份、打开内嵌页。

与 ``xinyidai`` / ``quality_platform`` 同级。壳侧用 ``OpenBrowserByExtension``。
"""
from sudi_rpa.platforms.crm.const import BASE, HOME_PAGE, LOGIN_KIND, REPORT_PATH


def login(*args, **kwargs):
    from sudi_rpa.platforms.crm.login import login as _login

    return _login(*args, **kwargs)


def login_from_params(*args, **kwargs):
    from sudi_rpa.platforms.crm.login import login_from_params as _login

    return _login(*args, **kwargs)


def logout(*args, **kwargs):
    from sudi_rpa.platforms.crm.login import logout as _logout

    return _logout(*args, **kwargs)


def build_identity(*args, **kwargs):
    from sudi_rpa.platforms.crm.identity import build_identity as _build

    return _build(*args, **kwargs)


def page_url(*args, **kwargs):
    from sudi_rpa.platforms.crm.identity import page_url as _url

    return _url(*args, **kwargs)


def report_url(*args, **kwargs):
    from sudi_rpa.platforms.crm.identity import report_url as _url

    return _url(*args, **kwargs)


def open_report(*args, **kwargs):
    from sudi_rpa.platforms.crm.identity import open_report as _open

    return _open(*args, **kwargs)


def open_page(*args, **kwargs):
    from sudi_rpa.platforms.crm.identity import open_page as _open

    return _open(*args, **kwargs)


__all__ = [
    "BASE",
    "HOME_PAGE",
    "LOGIN_KIND",
    "REPORT_PATH",
    "build_identity",
    "login",
    "login_from_params",
    "logout",
    "open_page",
    "open_report",
    "page_url",
    "report_url",
]
