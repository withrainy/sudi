# -*- coding: utf-8 -*-
from __future__ import annotations

import unittest
from urllib.parse import parse_qs, urlparse

from sudi_rpa.platforms.crm.login import credentials_from_params
from sudi_rpa.platforms.crm.identity import (
    build_identity,
    page_url,
    parse_user_info,
    pick_profile,
    report_url,
)
from sudi_rpa.platforms.crm.login_page import classify, is_fatal


class TestCrmIdentity(unittest.TestCase):
    def test_parse_user_info(self):
        profile = parse_user_info(
            "ID=1&NAME=%E4%B8%81%E7%BF%94&ORG_ID=696&CODE=04254869&SERVICE_CODE=11"
        )
        self.assertEqual(profile["NAME"], "丁翔")
        self.assertEqual(profile["ORG_ID"], "696")
        self.assertEqual(profile["CODE"], "04254869")

    def test_pick_profile_does_not_require_code(self):
        dump = {
            "storage": {
                "ls:userInfo": "ID=1&NAME=丁翔&ORG_ID=696&ORG_NAME=中国邮政",
            },
            "cookies": {},
        }
        profile = pick_profile(dump)
        self.assertEqual(profile.get("ORG_ID"), "696")
        self.assertNotIn("CODE", profile)

    def test_build_identity_from_profile(self):
        identity = build_identity(
            {
                "NAME": "丁翔",
                "ORG_ID": "696",
                "CODE": "04254869",
                "SERVICE_CODE": "11",
                "ORG_LEVEL": "2",
            },
            fine_username="5022426141",
        )
        self.assertEqual(identity["staffName"], "丁翔")
        self.assertEqual(identity["orgId"], "696")
        self.assertEqual(identity["operatorCode"], "04254869")
        self.assertEqual(identity["fine_username"], "5022426141")
        self.assertEqual(identity["crmStaffCode"], "5022426141")
        self.assertEqual(identity["exportFlag"], "0")

    def test_report_url_has_identity_and_reportlet(self):
        url = report_url(
            "ps/jd_fbis/202212_yx/002_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt",
            {
                "fine_username": "5022426141",
                "crmStaffCode": "5022426141",
                "staffName": "丁翔",
                "operatorCode": "04254869",
                "orgLevel": "2",
                "serviceCode": "11",
                "orgId": "696",
                "exportFlag": "0",
            },
        )
        parsed = urlparse(url)
        query = parse_qs(parsed.query)
        self.assertEqual(parsed.path, "/WebReport_SD/ReportServer")
        self.assertEqual(
            query["reportlet"][0],
            "ps/jd_fbis/202212_yx/002_ST_CMS_FBIS_MC_CUST_DTL_ANALY_M.cpt",
        )
        self.assertEqual(query["orgId"][0], "696")
        self.assertNotIn("统计月份", query)

    def test_report_url_op_view(self):
        url = report_url("ps/jd/wz/05_EMS_KNOW_CHANGE_LOST_RECOVER_CUST_1.cpt", op="view")
        query = parse_qs(urlparse(url).query)
        self.assertEqual(query["op"][0], "view")

    def test_page_url_has_no_query(self):
        url = page_url("/retention/customerAlertRiseRule/alertBriefReport")
        self.assertEqual(
            url,
            "http://sd.crm.chinapost.com.cn/retention/customerAlertRiseRule/alertBriefReport",
        )
        self.assertNotIn("?", url)


class TestCrmCredentialsFromShell(unittest.TestCase):
    def test_reads_login_info_list(self):
        base, user, password, fine = credentials_from_params(
            {
                "登录信息": [
                    {
                        "平台地址": "",
                        "用户编号": "04254869",
                        "用户密码": "secret",
                        "帆软工号": "5022426141",
                    }
                ]
            }
        )
        self.assertEqual(base, "http://sd.crm.chinapost.com.cn")
        self.assertEqual(user, "04254869")
        self.assertEqual(password, "secret")
        self.assertEqual(fine, "5022426141")


class TestCrmLoginClassify(unittest.TestCase):
    def test_expired_before_password(self):
        self.assertEqual(classify("密码已过期，请修改密码"), "expired")
        self.assertTrue(is_fatal("expired"))

    def test_captcha_retryable(self):
        self.assertEqual(classify("验证码错误"), "captcha")
        self.assertFalse(is_fatal("captcha"))

    def test_locked(self):
        self.assertEqual(classify("账号已锁定"), "locked")
        self.assertTrue(is_fatal("locked"))
