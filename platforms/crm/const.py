# -*- coding: utf-8 -*-
"""CRM 平台固定常量（不走流程参数）。"""
from __future__ import annotations

BASE = "http://sd.crm.chinapost.com.cn"
SERVER_BASE = BASE
HOME_PAGE = BASE
REPORT_PATH = "/WebReport_SD/ReportServer"
LOGIN_KIND = "crm"
USER_INFO_KEY = "USER_INFO"
OCR_HOST = "http://10.3.51.75:8600"
OCR_PATH = "/api/v1/ocr/universal"
OCR_TIMEOUT = 30

# 帆软 URL 的通用默认；人员身份从登录后 userInfo 读取，不写死具体人。
DEFAULT_ORG_LEVEL = "2"
DEFAULT_SERVICE_CODE = "11"
DEFAULT_EXPORT_FLAG = "0"
