# -*- coding: utf-8 -*-
"""RPA 统一工具模块 —— 飞书 / 邮件。

从设计器现有 7 个应用、7 个组件里重复了十几份的通知代码中提炼而来，
**不依赖任何应用内部模块**（原代码里的 ``glv``、``core.logger`` 都不再需要），
可以单独 import、单独测试、单独版本管理。

快速开始
--------
飞书::

    from rpa_toolkit import Feishu, FeishuConfig

    feishu = Feishu(FeishuConfig(
        app_id="cli_xxx", app_secret="xxx", chat_id="oc_xxx",
    ))
    feishu.im.send_text("处理完成")
    feishu.im.send_file(r"D:\\out\\结果.xlsx")
    feishu.bitable.upsert(records, primary_field="业务名称", app_token="...", table_id="...")

邮件::

    from rpa_toolkit import MailClient, MailConfig

    mail = MailClient(MailConfig(
        smtp_host="mail.example.com", smtp_port=465,
        imap_port=993, smtp_sender="a@example.com", smtp_password="***",
    ))
    msg = mail.fetch_one(subject="服务质量部投诉受理情况2026-10-01-2026-10-31")
    paths = mail.fetch_attachments(subject="国际工单报表数据-2026-10-01", save_dir=r"D:\\RPA")

兼容老配置::

    from rpa_toolkit import split_notify_info, MailClient

    notify_info = glv["notify_info"]          # 老流程里现成的字典
    mail_config, feishu_config = split_notify_info(notify_info[0])
    mail = MailClient(mail_config)

对外暴露面
----------
=================== ======================================================
模块                公开内容
=================== ======================================================
``rpa_toolkit``     本文件 ``__all__`` 里列出的全部类/函数/异常（推荐入口）
``rpa_toolkit.feishu`` ``Feishu`` 聚合体与 ``FeishuIM/Bitable/Sheets/Drive``
``rpa_toolkit.mail`` ``MailClient`` / ``EmailMessage`` / ``Attachment``
``rpa_toolkit.config`` ``FeishuConfig`` / ``MailConfig`` / ``split_notify_info``
``rpa_toolkit.exc``  ``ToolkitError`` 及 4 个子类
``rpa_toolkit.http`` ``FeishuHTTP``（需要自定义 session/重试时）
=================== ======================================================

外部只需 ``import rpa_toolkit``；子模块名以下划线开头的都不属于公开面。
"""
from __future__ import annotations

import logging
from typing import Mapping, Tuple

from .config import (
    DEFAULT_FEISHU_BASE_URL,
    IMAP_SSL_PORT,
    SMTP_SSL_PORT,
    SMTP_STARTTLS_PORT,
    FeishuConfig,
    MailConfig,
    feishu_config_from_mapping,
    load_deployment_config,
    mail_config_from_mapping,
    split_notify_info,
)
from .exc import ConfigError, FeishuAPIError, HTTPError, MailError, ToolkitError
from .feishu import (
    FIELD_TYPE_TEXT,
    DocumentRecordStore,
    Feishu,
    FeishuAuth,
    FeishuBitable,
    FeishuDrive,
    FeishuIM,
    FeishuSheets,
    UpsertResult,
    cell_text,
    clean_header,
    split_text,
)
from .http import FeishuHTTP
from .mail import (
    Attachment,
    EmailMessage,
    MailClient,
    MailUidSummary,
    decode_mime_header,
    imap_since_date,
    sanitize_filename,
    subject_matches,
)

__version__ = "1.0.0"

__all__ = [
    "__version__",
    # 配置
    "FeishuConfig",
    "MailConfig",
    "split_notify_info",
    "load_deployment_config",
    "mail_config_from_mapping",
    "feishu_config_from_mapping",
    "DEFAULT_FEISHU_BASE_URL",
    "SMTP_SSL_PORT",
    "SMTP_STARTTLS_PORT",
    "IMAP_SSL_PORT",
    # 异常
    "ToolkitError",
    "ConfigError",
    "HTTPError",
    "FeishuAPIError",
    "MailError",
    # 飞书
    "Feishu",
    "FeishuAuth",
    "FeishuIM",
    "FeishuBitable",
    "FeishuSheets",
    "FeishuDrive",
    "FeishuHTTP",
    "DocumentRecordStore",
    "UpsertResult",
    "cell_text",
    "clean_header",
    "split_text",
    "FIELD_TYPE_TEXT",
    # 邮件
    "MailClient",
    "MailConfig",
    "EmailMessage",
    "Attachment",
    "MailUidSummary",
    "imap_since_date",
    "subject_matches",
    "decode_mime_header",
    "sanitize_filename",
    # 便捷函数
    "from_notify_info",
    "make_mail_client",
    "make_feishu",
    "enable_console_logging",
]


def make_mail_client(mail: Mapping[str, Any]) -> MailClient:
    """从调用方传入的 ``mail`` 配置 dict 构造邮件客户端（内网/外网仅参数不同）。"""
    return MailClient(mail_config_from_mapping(mail))


def make_feishu(feishu: Mapping[str, Any], **overrides) -> Feishu:
    """从调用方传入的 ``feishu`` 配置 dict 构造飞书客户端。"""
    return Feishu(feishu_config_from_mapping(feishu, **overrides))


def from_notify_info(mapping) -> Tuple[MailClient, Feishu]:
    """用一份老 ``notify_info[0]`` 同时造出邮件与飞书客户端。"""
    mail_config, feishu_config = split_notify_info(mapping)
    return MailClient(mail_config), Feishu(feishu_config)


def enable_console_logging(level: int = logging.INFO) -> None:
    """给本包挂一个控制台 handler（设计器业务日志请用 ``core.logger`` / ``sudi_rpa.logger``）。"""
    logger = logging.getLogger("rpa_toolkit")
    if not logger.handlers:
        handler = logging.StreamHandler()
        handler.setFormatter(
            logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
        )
        logger.addHandler(handler)
    logger.setLevel(level)
