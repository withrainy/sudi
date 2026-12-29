# -*- coding: utf-8 -*-
"""寄递资费管理平台（客户损益系统）固定常量。"""
from __future__ import annotations

# 统一认证登录页：登录页是 客户损益系统，登录成功后跳转到 portal。
BASE = "https://10.4.233.215:9001"
LOGIN_PAGE = BASE + "/login"
HOME_PAGE = LOGIN_PAGE
LOGIN_KIND = "ems_postage"

# 客户损益服务 portal
PORTAL_BASE = "http://10.2.194.235:3000"
PORTAL_HOME_PAGE = PORTAL_BASE + "/ems-postage-app/menu/homePage"
PORTAL_MENU_URL = PORTAL_BASE + "/ems-postage-app/menu/multAnalysis?menuId=3"
LOGOUT_URL = PORTAL_BASE + "/ems-postage-app/out"

# 报表服务（RPT web）
REPORT_BASE = "http://10.3.51.209:8002"
REPORT_HOST = "10.3.51.209"
REPORT_CONTEXT = "/rptweb"

# 验证码 OCR 服务（与 CRM 同一套服务）
OCR_HOST = "http://10.3.51.75:8600"
OCR_PATH = "/api/v1/ocr/universal"
OCR_TIMEOUT = 30
