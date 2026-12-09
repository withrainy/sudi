# -*- coding: utf-8 -*-
"""飞书能力聚合入口。

一次构造，四个能力挂在属性上::

    from rpa_toolkit import Feishu, FeishuConfig

    feishu = Feishu(FeishuConfig(app_id=..., app_secret=..., chat_id=...))
    feishu.im.send_text("跑完了")
    feishu.bitable.upsert(records, primary_field="业务名称")
    feishu.sheets.read_table()
    feishu.drive.list_files()
"""
from __future__ import annotations

from typing import Optional

from ..http import FeishuHTTP
from .auth import FeishuAuth
from .bitable import FIELD_TYPE_TEXT, FeishuBitable, UpsertResult, cell_text
from .drive import DocumentRecordStore, FeishuDrive
from .im import FeishuIM, split_text
from .sheets import FeishuSheets, clean_header

__all__ = [
    "Feishu",
    "FeishuAuth",
    "FeishuIM",
    "FeishuBitable",
    "FeishuSheets",
    "FeishuDrive",
    "DocumentRecordStore",
    "UpsertResult",
    "cell_text",
    "split_text",
    "clean_header",
    "FIELD_TYPE_TEXT",
]


class Feishu:
    """飞书客户端聚合体，四个子能力共享同一个 HTTP 会话与 token 缓存。"""

    def __init__(self, config, session: Optional[object] = None):
        config.validate()
        self.config = config
        self.http = FeishuHTTP(config, session=session)
        self.auth = FeishuAuth(config, http=self.http)
        self.im = FeishuIM(config, auth=self.auth)
        self.bitable = FeishuBitable(config, auth=self.auth)
        self.sheets = FeishuSheets(config, auth=self.auth)
        self.drive = FeishuDrive(config, auth=self.auth)

    def token(self, refresh: bool = False) -> str:
        """取当前 tenant_access_token（带缓存）。"""
        return self.auth.token(refresh=refresh)

    @classmethod
    def from_mapping(cls, mapping, **overrides) -> "Feishu":
        """从 ``feishu_info[0]`` / ``notify_info[0]`` 这类字典直接构造。"""
        from ..config import FeishuConfig

        return cls(FeishuConfig.from_mapping(mapping, **overrides))
