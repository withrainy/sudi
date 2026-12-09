# -*- coding: utf-8 -*-
"""配置对象。

设计原则：**不读全局变量、不读环境变量、不落任何密钥默认值**。
速递部署（``make_mail_client`` / ``make_feishu``）的账号密码、飞书密钥由**调用方传入的 dict** 提供（如设计器变量 ``glv``、流程入参），不在包内解析 ``os.environ``。
配置既可以显式构造，也可以从现有应用里那套 ``feishu_info`` / ``notify_info``
字典一键转换，方便老流程平滑迁移。

现有资源里的字典有两种风格（见项目梳理报告）：

* 一类是 ``feishu_info = [{app_id, app_secret, doc_id, sheet_id, group_id}]``
* 一类是 ``notify_info = [{feishu_key, feishu_secret, feishu_group_id,
  SMTP_server, SMTP_port, IMAP_port, SMTP_sender, SMTP_password, receiver_email}]``

:meth:`FeishuConfig.from_mapping` 和 :meth:`MailConfig.from_mapping` 两种键名都认。
"""
from __future__ import annotations

import warnings
from dataclasses import dataclass
from typing import Any, Mapping, Optional, Sequence, Tuple, Union

from .exc import ConfigError

__all__ = [
    "DEFAULT_FEISHU_BASE_URL",
    "SMTP_SSL_PORT",
    "SMTP_STARTTLS_PORT",
    "IMAP_SSL_PORT",
    "IMAP_STARTTLS_PORT",
    "FeishuConfig",
    "MailConfig",
    "split_notify_info",
    "load_deployment_config",
    "mail_config_from_mapping",
    "feishu_config_from_mapping",
]

DEFAULT_FEISHU_BASE_URL = "https://open.feishu.cn/open-apis"

SMTP_SSL_PORT = 465
SMTP_STARTTLS_PORT = 587
IMAP_SSL_PORT = 993
IMAP_STARTTLS_PORT = 143


def _first(mapping: Mapping[str, Any], *keys: str, default: Any = None) -> Any:
    """按顺序取第一个「存在且非 None」的键值。"""
    for key in keys:
        if key in mapping:
            value = mapping[key]
            if value is not None:
                return value
    return default


def _as_int(value: Any, field_name: str) -> int:
    if value is None or value == "":
        return 0
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        raise ConfigError(f"{field_name} 必须是整数，当前值：{value!r}") from None


def _as_receiver(value: Any) -> Union[str, Sequence[str]]:
    """收件人支持 ``"a@b.com"``、``"a@b.com,c@d.com"``、``["a", "b"]``。"""
    if not value:
        return ""
    if isinstance(value, str):
        parts = [item.strip() for item in value.replace("；", ";").replace(";", ",").split(",")]
        parts = [item for item in parts if item]
        if len(parts) <= 1:
            return parts[0] if parts else ""
        return parts
    if isinstance(value, (list, tuple)):
        return [str(item).strip() for item in value if str(item).strip()]
    raise ConfigError(f"receiver_email 类型不支持：{type(value)!r}")


@dataclass
class FeishuConfig:
    """飞书自建应用配置。

    :param app_id: 自建应用 App ID。
    :param app_secret: 自建应用 App Secret。
    :param base_url: 开放平台地址，私有化部署可改。
    :param timeout: 单次 HTTP 超时（秒）。
    :param max_retries: 网络/限流重试次数。
    :param chat_id: 默认接收群 ``chat_id``（老配置里的 ``group_id``）。
    :param doc_id: 默认多维表格 ``app_token`` 或电子表格 ``spreadsheet_token``。
    :param sheet_id: 默认数据表 ``table_id`` 或工作表 ``sheet_id``。
    :param folder_token: 默认云空间文件夹 token。
    """

    app_id: str = ""
    app_secret: str = ""
    base_url: str = DEFAULT_FEISHU_BASE_URL
    timeout: float = 30.0
    max_retries: int = 3
    chat_id: str = ""
    doc_id: str = ""
    sheet_id: str = ""
    folder_token: str = ""

    def __post_init__(self):
        self.base_url = (self.base_url or DEFAULT_FEISHU_BASE_URL).rstrip("/")
        self.timeout = float(self.timeout or 30.0)
        self.max_retries = int(self.max_retries if self.max_retries is not None else 3)

    def validate(self) -> "FeishuConfig":
        """校验必要字段，返回自身以便链式调用。"""
        if not self.app_id:
            raise ConfigError("FeishuConfig.app_id 不能为空")
        if not self.app_secret:
            raise ConfigError("FeishuConfig.app_secret 不能为空")
        if self.timeout <= 0:
            raise ConfigError(f"FeishuConfig.timeout 必须大于 0，当前 {self.timeout}")
        if self.max_retries < 0:
            raise ConfigError(f"FeishuConfig.max_retries 不能为负，当前 {self.max_retries}")
        return self

    def replace(self, **changes: Any) -> "FeishuConfig":
        """返回一份改了若干字段的新配置（dataclass 不可变式用法）。"""
        data = dict(
            app_id=self.app_id,
            app_secret=self.app_secret,
            base_url=self.base_url,
            timeout=self.timeout,
            max_retries=self.max_retries,
            chat_id=self.chat_id,
            doc_id=self.doc_id,
            sheet_id=self.sheet_id,
            folder_token=self.folder_token,
        )
        data.update(changes)
        return FeishuConfig(**data)

    @classmethod
    def from_mapping(cls, mapping: Mapping[str, Any], **overrides: Any) -> "FeishuConfig":
        """从老配置字典构造。

        兼容键名：``app_id``/``feishu_key``、``app_secret``/``feishu_secret``、
        ``group_id``/``chat_id``/``feishu_group_id``。
        """
        if mapping is None:
            raise ConfigError("FeishuConfig.from_mapping 收到 None")
        config = cls(
            app_id=str(_first(mapping, "app_id", "feishu_key", "appId", default="") or ""),
            app_secret=str(
                _first(mapping, "app_secret", "feishu_secret", "appSecret", default="") or ""
            ),
            base_url=str(_first(mapping, "base_url", default=DEFAULT_FEISHU_BASE_URL)),
            timeout=float(_first(mapping, "timeout", default=30.0) or 30.0),
            max_retries=int(_first(mapping, "max_retries", default=3)),
            chat_id=str(
                _first(mapping, "chat_id", "group_id", "feishu_group_id", default="") or ""
            ),
            doc_id=str(_first(mapping, "doc_id", "app_token", default="") or ""),
            sheet_id=str(_first(mapping, "sheet_id", "table_id", default="") or ""),
            folder_token=str(_first(mapping, "folder_token", default="") or ""),
        )
        for key, value in overrides.items():
            setattr(config, key, value)
        return config

    @classmethod
    def from_sequence(cls, items: Sequence[Mapping[str, Any]], index: int = 0) -> "FeishuConfig":
        """老流程的 ``feishu_info`` 是「只有一个元素的列表」，这里按位置取。"""
        if not items:
            raise ConfigError("feishu_info 为空列表")
        try:
            return cls.from_mapping(items[index])
        except IndexError:
            raise ConfigError(f"feishu_info 没有第 {index} 项（长度 {len(items)}）") from None


@dataclass
class MailConfig:
    """邮箱收发配置。

    与老代码的关键差异：**SMTP 端口和 IMAP 端口彻底分开**。
    老实现把 ``SMTP_port`` 同时当成 IMAP 端口（例如 993），
    一旦真的调 ``send_email`` 就会用明文 SMTP 连 993 而必然失败。

    :param smtp_host: SMTP 服务器地址。
    :param smtp_port: SMTP 端口；465=SSL，587=STARTTLS，其余=明文。
    :param smtp_sender: 发件邮箱（同时用作 IMAP 登录名）。
    :param smtp_password: 邮箱密码/授权码。
    :param imap_host: IMAP 服务器地址，留空时回退到 ``smtp_host``。
    :param imap_port: IMAP 端口；993=SSL，143=STARTTLS。
    :param receiver: 默认收件人，支持字符串或列表。
    :param smtp_use_ssl: 强制覆盖 SSL 判断。
    :param smtp_starttls: 强制覆盖 STARTTLS 判断。
    """

    smtp_host: str = ""
    smtp_port: int = 0
    smtp_sender: str = ""
    smtp_password: str = ""
    imap_host: str = ""
    imap_port: int = 0
    receiver: Union[str, Sequence[str]] = ""
    smtp_use_ssl: Optional[bool] = None
    smtp_starttls: Optional[bool] = None
    timeout: float = 30.0
    # 内网 SMTP 中继（如 10.3.15.204:25）可无账号密码，发信时不 login
    allow_smtp_without_auth: bool = False

    def __post_init__(self):
        self.smtp_host = (self.smtp_host or "").strip()
        self.imap_host = (self.imap_host or "").strip()
        self.smtp_port = _as_int(self.smtp_port, "smtp_port")
        self.imap_port = _as_int(self.imap_port, "imap_port")
        self.receiver = _as_receiver(self.receiver)
        self.timeout = float(self.timeout or 30.0)
        if not self.imap_host:
            self.imap_host = self.smtp_host

    def replace(self, **changes: Any) -> "MailConfig":
        """返回一份改了若干字段的新配置。"""
        data = dict(
            smtp_host=self.smtp_host,
            smtp_port=self.smtp_port,
            smtp_sender=self.smtp_sender,
            smtp_password=self.smtp_password,
            imap_host=self.imap_host,
            imap_port=self.imap_port,
            receiver=self.receiver,
            smtp_use_ssl=self.smtp_use_ssl,
            smtp_starttls=self.smtp_starttls,
            timeout=self.timeout,
            allow_smtp_without_auth=self.allow_smtp_without_auth,
        )
        data.update(changes)
        return MailConfig(**data)

    # ---- 端口语义 -------------------------------------------------------
    @property
    def resolved_smtp_ssl(self) -> bool:
        if self.smtp_use_ssl is not None:
            return bool(self.smtp_use_ssl)
        return self.smtp_port == SMTP_SSL_PORT

    @property
    def resolved_smtp_starttls(self) -> bool:
        if self.resolved_smtp_ssl:
            return False
        if self.smtp_starttls is not None:
            return bool(self.smtp_starttls)
        return self.smtp_port == SMTP_STARTTLS_PORT

    @property
    def resolved_imap_ssl(self) -> bool:
        return self.imap_port == IMAP_SSL_PORT

    @property
    def resolved_imap_starttls(self) -> bool:
        return not self.resolved_imap_ssl and self.imap_port == IMAP_STARTTLS_PORT

    def validate_for_send(self) -> "MailConfig":
        missing = []
        if not self.smtp_host:
            missing.append("smtp_host(SMTP_server)")
        if not self.smtp_port:
            missing.append("smtp_port(SMTP_port)")
        if not self.smtp_sender:
            missing.append("smtp_sender(SMTP_sender)")
        if not self.smtp_password and not self.allow_smtp_without_auth:
            missing.append("smtp_password(SMTP_password)")
        if missing:
            raise ConfigError("发信配置缺失：" + "、".join(missing))
        # 收件人在 MailClient.send(to=...) 时传入；配置 receiver 仅为默认，不在此强制
        return self

    def validate_for_fetch(self) -> "MailConfig":
        missing = []
        if not self.imap_host:
            missing.append("imap_host(IMAP_server 或 SMTP_server)")
        if not self.imap_port:
            missing.append("imap_port(IMAP_port)")
        if not self.smtp_sender:
            missing.append("smtp_sender(SMTP_sender)")
        if not self.smtp_password and not self.allow_smtp_without_auth:
            missing.append("smtp_password(SMTP_password)")
        if missing:
            raise ConfigError(
                "收信配置缺失："
                + "、".join(missing)
                + "（注意 IMAP 端口不能复用 SMTP 端口，993 是 IMAP、465/587/25 是 SMTP）"
            )
        return self

    @staticmethod
    def recipients_of(receiver: Union[str, Sequence[str]]) -> list:
        if isinstance(receiver, (list, tuple)):
            return list(receiver)
        return [receiver] if receiver else []

    @classmethod
    def from_mapping(cls, mapping: Mapping[str, Any], **overrides: Any) -> "MailConfig":
        """从老配置字典构造，兼容 ``SMTP_server`` 等大写键名。"""
        if mapping is None:
            raise ConfigError("MailConfig.from_mapping 收到 None")

        smtp_port = _as_int(_first(mapping, "smtp_port", "SMTP_port", default=0), "SMTP_port")
        imap_port = _first(mapping, "imap_port", "IMAP_port", default=None)

        if imap_port is None or imap_port == "":
            # 老配置没有 IMAP_port 时，历史行为是复用 SMTP_port。
            # 这里保留兼容但发出警告，避免再次踩 SMTP/IMAP 端口混用的坑。
            imap_port = smtp_port
            if smtp_port:
                warnings.warn(
                    "notify_info 里缺少 IMAP_port，已回退使用 SMTP_port="
                    f"{smtp_port} 作为 IMAP 端口；建议显式配置 IMAP_port（993/143），"
                    "否则一旦启用 send_email 会用错端口。",
                    stacklevel=2,
                )

        config = cls(
            smtp_host=str(_first(mapping, "smtp_host", "SMTP_server", default="") or ""),
            smtp_port=smtp_port,
            smtp_sender=str(_first(mapping, "smtp_sender", "SMTP_sender", default="") or ""),
            smtp_password=str(
                _first(mapping, "smtp_password", "SMTP_password", default="") or ""
            ),
            imap_host=str(_first(mapping, "imap_host", "IMAP_server", default="") or ""),
            imap_port=_as_int(imap_port, "IMAP_port"),
            receiver=_first(mapping, "receiver", "receiver_email", default="") or "",
            timeout=float(_first(mapping, "timeout", default=30.0) or 30.0),
        )
        for key, value in overrides.items():
            setattr(config, key, value)
        return config

    @classmethod
    def from_sequence(cls, items: Sequence[Mapping[str, Any]], index: int = 0) -> "MailConfig":
        if not items:
            raise ConfigError("notify_info 为空列表")
        try:
            return cls.from_mapping(items[index])
        except IndexError:
            raise ConfigError(f"notify_info 没有第 {index} 项（长度 {len(items)}）") from None

    @classmethod
    def from_deployment_mapping(cls, data: Mapping[str, Any]) -> "MailConfig":
        """速递部署里的 ``mail`` 段（内网/外网仅配置值不同，结构相同）。"""
        password = str(
            _first(data, "password", "smtp_password", "SMTP_password", default="") or ""
        )

        smtp_security = str(_first(data, "smtp_security", default="auto") or "auto").lower()
        smtp_port = _as_int(_first(data, "smtp_port", default=25), "smtp_port")
        smtp_use_ssl: Optional[bool] = None
        smtp_starttls: Optional[bool] = None
        if smtp_security == "ssl":
            smtp_use_ssl = True
        elif smtp_security == "starttls":
            smtp_starttls = True
        elif smtp_security == "none":
            smtp_use_ssl = False
            smtp_starttls = False

        imap_host = str(_first(data, "imap_host", default="") or "").strip()
        smtp_host = str(_first(data, "smtp_host", default="") or "").strip()
        if not imap_host:
            imap_host = smtp_host

        imap_port = _as_int(_first(data, "imap_port", default=IMAP_SSL_PORT), "imap_port")
        imap_security = str(_first(data, "imap_security", default="ssl") or "ssl").lower()
        # imap_security=none 时用明文 143（若不配 IMAP 则收信 validate 会拦）
        if imap_security == "none" and imap_port == IMAP_SSL_PORT:
            imap_port = IMAP_STARTTLS_PORT

        sender = str(_first(data, "address", "smtp_sender", default="") or "").strip()
        allow_anon = bool(not password and smtp_security == "none")

        return cls(
            smtp_host=smtp_host,
            smtp_port=smtp_port,
            smtp_sender=sender,
            smtp_password=password,
            imap_host=imap_host,
            imap_port=imap_port,
            receiver=_first(data, "receiver", "receiver_email", default="") or "",
            smtp_use_ssl=smtp_use_ssl,
            smtp_starttls=smtp_starttls,
            timeout=float(_first(data, "timeout", default=30.0) or 30.0),
            allow_smtp_without_auth=allow_anon,
        )


def load_deployment_config(path: Optional[str] = None) -> dict:
    """从 JSON 文件读 ``mail`` / ``feishu`` 部署结构（可选）。密钥应在文件中或由调用方在内存里合并后传入。

    ``path`` 未指定时，尝试 ``sudi_rpa/toolkit/config/local.json``（可选）。
    流程里更推荐直接把 dict 传给 :func:`make_mail_client` / :func:`make_feishu`，不依赖本函数。
    """
    import json
    from pathlib import Path

    if path:
        candidates = [Path(path)]
    else:
        here = Path(__file__).resolve().parent
        candidates = [
            here / "config" / "local.json",
            here.parent / "config" / "local.json",
        ]
    for candidate in candidates:
        if candidate.is_file():
            with candidate.open("r", encoding="utf-8") as handle:
                return json.load(handle)
    tried = ", ".join(str(p) for p in candidates)
    raise ConfigError(
        f"部署配置文件不存在（已尝试：{tried}）。"
        "请复制 config/example.json 为 config/local.json"
    )


def mail_config_from_mapping(data: Mapping[str, Any]) -> "MailConfig":
    """从调用方传入的 ``mail`` 配置 dict 构造（内网/外网各传一份不同参数即可）。"""
    if data is None:
        raise ConfigError("mail 配置不能为 None")
    return MailConfig.from_deployment_mapping(data)


def feishu_config_from_mapping(
    data: Mapping[str, Any], **overrides: Any
) -> FeishuConfig:
    """从调用方传入的 ``feishu`` 配置 dict 构造。"""
    if data is None:
        raise ConfigError("feishu 配置不能为 None")
    return FeishuConfig.from_mapping(data, **overrides)


def split_notify_info(
    mapping: Mapping[str, Any],
) -> Tuple[MailConfig, FeishuConfig]:
    """一份 ``notify_info[0]`` 同时拆出邮件与飞书两套配置。

    ``notify_info`` 里飞书用 ``feishu_key``/``feishu_secret``/``feishu_group_id``，
    邮件用 ``SMTP_*`` 一套，正好各自都能识别。
    """
    return MailConfig.from_mapping(mapping), FeishuConfig.from_mapping(mapping)
