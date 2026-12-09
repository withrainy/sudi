# -*- coding: utf-8 -*-
"""邮件收发（SMTP + IMAP），只用标准库。

对应老代码 ``消息通知.py`` 里的 ``send_email`` / ``fetch_emails`` /
``download_attachment``。修掉的问题：

===================== ========================================== ======================
问题                  老代码                                      现在
===================== ========================================== ======================
端口混用              ``mail_prot`` 同时当 SMTP/IMAP 端口          ``smtp_port`` 与
                                                                  ``imap_port`` 分离
中文主题搜索          ``SUBJECT "中文".encode("utf-8")`` 非标准   服务端 UTF-8 搜索，
                                                                  失败自动回退「取最近 N 封
                                                                  本地过滤」
主题解码              只取 ``decode_header(...)[0]``              全部片段拼回
正文解码              忽略 charset，只 errors="ignore"            按 charset 解码并多级回退
附件名                ``part.get_filename()`` 可能为 None/编码串    RFC 2231 + 清洗
附件落盘              直接用邮件里的文件名拼路径                    basename + 非法字符
                                                                  清洗 + 重名加序号
收件人                ``sendmail`` 传原值                          统一转成列表
===================== ========================================== ======================
"""
from __future__ import annotations

import email
import hashlib
import imaplib
import logging
import os
import smtplib
import re
import datetime as _dt
from dataclasses import dataclass, field
from email import encoders
from email.header import Header, decode_header, make_header
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import collapse_rfc2231_value
from typing import Any, Dict, Iterable, List, Literal, Optional, Sequence, Tuple, Union

from .config import MailConfig
from .exc import MailError

_IMAP_MONTHS = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]


def imap_since_date(day: _dt.date) -> str:
    """IMAP SINCE 日期（固定英文月份，不依赖 locale）。"""
    return f"{day.day:02d}-{_IMAP_MONTHS[day.month - 1]}-{day.year:04d}"


SubjectMatchMode = Literal["contains", "equals"]


def subject_matches(pattern: Optional[str], subject: str, mode: SubjectMatchMode = "contains") -> bool:
    """主题过滤：默认子串；``equals`` 为去首尾空白后全文相等。"""
    if not pattern:
        return True
    if mode == "equals":
        return (pattern or "").strip() == (subject or "").strip()
    return pattern in (subject or "")


@dataclass
class MailUidSummary:
    """按 IMAP UID 列出的邮件摘要（摆渡轮询用）。"""

    uid: str
    subject: str
    sender: str
    date: str
    message_id: str
    # IMAP INTERNALDATE 原文，如 08-Dec-2026 10:00:00 +0800；头 Date 缺失时作回退
    internal_date: str = ""


__all__ = [
    "MailClient",
    "EmailMessage",
    "Attachment",
    "MailUidSummary",
    "decode_mime_header",
    "sanitize_filename",
    "unique_path",
    "imap_since_date",
    "subject_matches",
    "SubjectMatchMode",
]

log = logging.getLogger(__name__)

_TEXT_TYPES = ("text/plain", "text/html")
_CHARSET_FALLBACK = ("utf-8", "gb18030", "big5", "shift_jis", "latin-1")


# ----------------------------------------------------------------------
def decode_mime_header(raw: Optional[str]) -> str:
    """完整解码 MIME 头（老代码只取第一段）。"""
    if not raw:
        return ""
    try:
        return str(make_header(decode_header(raw)))
    except Exception:  # noqa: BLE001 - 兜底，宁可原样返回
        return str(raw)


def sanitize_filename(name: str, fallback: str = "attachment") -> str:
    """只保留文件名本身，去掉路径与非法字符。"""
    text = os.path.basename(str(name or "")).strip()
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text)
    text = text.strip(". ")
    if not text:
        return fallback
    if len(text) > 180:
        stem, ext = os.path.splitext(text)
        text = stem[: 180 - len(ext)] + ext
    return text


def unique_path(path: str) -> str:
    """同名文件自动加 ``_1``、``_2`` 后缀。"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    index = 1
    while True:
        candidate = f"{base}_{index}{ext}"
        if not os.path.exists(candidate):
            return candidate
        index += 1


def _decode_payload(part) -> str:
    payload = part.get_payload(decode=True)
    if payload is None:
        return ""
    charset = part.get_content_charset()
    candidates = ([charset] if charset else []) + list(_CHARSET_FALLBACK)
    for encoding in candidates:
        if not encoding:
            continue
        try:
            return payload.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return payload.decode("utf-8", errors="replace")


def _part_filename(part, index: int) -> str:
    name = part.get_filename()
    if isinstance(name, tuple):
        name = collapse_rfc2231_value(name)
    if not name:
        name = part.get_param("name") or f"attachment_{index}"
    if isinstance(name, tuple):
        name = collapse_rfc2231_value(name)
    return sanitize_filename(decode_mime_header(name), fallback=f"attachment_{index}")


# ----------------------------------------------------------------------
@dataclass
class Attachment:
    """一个附件。"""

    filename: str
    content_type: str
    content: bytes

    def save(self, save_dir: str = ".", filename: Optional[str] = None) -> str:
        """落盘，返回实际保存路径（同名自动加序号）。"""
        os.makedirs(save_dir or ".", exist_ok=True)
        target = unique_path(os.path.join(save_dir or ".", sanitize_filename(filename or self.filename)))
        with open(target, "wb") as handle:
            handle.write(self.content)
        log.info("附件已保存：%s", target)
        return target

    def as_dict(self) -> Dict[str, Any]:
        """兼容老代码的字典形态。"""
        return {
            "filename": self.filename,
            "content_type": self.content_type,
            "content": self.content,
        }


@dataclass
class EmailMessage:
    """解析后的邮件。"""

    uid: str = ""
    subject: str = ""
    sender: str = ""
    recipients: str = ""
    date: str = ""
    message_id: str = ""
    body_text: str = ""
    body_html: str = ""
    attachments: List[Attachment] = field(default_factory=list)

    def attachment_digests(self) -> List[Tuple[str, str]]:
        """``(文件名, sha256)`` 列表，供摆渡幂等组合业务键。"""
        return [(item.filename, hashlib.sha256(item.content).hexdigest()) for item in self.attachments]

    def attachment_payload_digest(self) -> str:
        """全部附件按「文件名+内容」排序拼接后的 sha256（无附件时为空串）。"""
        if not self.attachments:
            return ""
        parts: List[str] = []
        for name, digest in sorted(self.attachment_digests(), key=lambda item: item[0]):
            parts.append(f"{name}\0{digest}")
        return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()

    def as_dict(self) -> Dict[str, Any]:
        """转成老代码 ``fetch_emails`` 返回的字典结构，方便逐步迁移。"""
        return {
            "id": self.uid,
            "subject": self.subject,
            "from": self.sender,
            "to": self.recipients,
            "date": self.date,
            "message_id": self.message_id,
            "body_text": self.body_text,
            "body_html": self.body_html,
            "attachments": [item.as_dict() for item in self.attachments],
        }


# ----------------------------------------------------------------------
class MailClient:
    """一封邮箱的收发客户端。"""

    def __init__(self, config: MailConfig):
        self.config = config

    # ================= 发信 =================
    def send(
        self,
        subject: str,
        body_text: str = "",
        body_html: Optional[str] = None,
        attachments: Optional[Iterable[Union[str, Attachment]]] = None,
        to: Optional[Union[str, Sequence[str]]] = None,
        cc: Optional[Union[str, Sequence[str]]] = None,
        *,
        text: Optional[str] = None,
    ) -> List[str]:
        """发送一封邮件，返回收件人列表。

        ``text`` 为 ``body_text`` 的兼容别名（历史调用）。
        """
        if text is not None and not (body_text or "").strip():
            body_text = text
        config = self.config.validate_for_send()
        recipients = MailConfig.recipients_of(to if to is not None else config.receiver)
        if not recipients:
            raise MailError("收件人为空")

        message = MIMEMultipart()
        message["Subject"] = Header(subject or "", "utf-8")
        message["From"] = config.smtp_sender
        message["To"] = ", ".join(recipients)
        cc_list = MailConfig.recipients_of(cc) if cc else []
        if cc_list:
            message["Cc"] = ", ".join(cc_list)
        message.attach(MIMEText(body_text or "", "plain", "utf-8"))
        if body_html:
            message.attach(MIMEText(body_html, "html", "utf-8"))

        for item in attachments or []:
            self._attach(message, item)

        envelope = recipients + cc_list
        server = None
        try:
            if config.resolved_smtp_ssl:
                server = smtplib.SMTP_SSL(config.smtp_host, config.smtp_port, timeout=config.timeout)
            else:
                server = smtplib.SMTP(config.smtp_host, config.smtp_port, timeout=config.timeout)
                if config.resolved_smtp_starttls:
                    server.starttls()
            if config.smtp_password:
                server.login(config.smtp_sender, config.smtp_password)
            server.sendmail(config.smtp_sender, envelope, message.as_string())
            log.info("邮件已发送 -> %s：%s", ", ".join(envelope), subject)
            return envelope
        except (smtplib.SMTPException, OSError) as exc:
            raise MailError(f"邮件发送失败（{config.smtp_host}:{config.smtp_port}）：{exc}") from exc
        finally:
            if server is not None:
                try:
                    server.quit()
                except (smtplib.SMTPException, OSError):
                    pass

    @staticmethod
    def _attach(message: MIMEMultipart, item: Union[str, Attachment]) -> None:
        if isinstance(item, Attachment):
            filename, content, content_type = item.filename, item.content, item.content_type
        else:
            path = str(item)
            if not os.path.isfile(path):
                raise FileNotFoundError(f"附件不存在：{path}")
            with open(path, "rb") as handle:
                content = handle.read()
            filename = os.path.basename(path)
            content_type = "application/octet-stream"

        maintype, _, subtype = (content_type or "application/octet-stream").partition("/")
        part = MIMEBase(maintype or "application", subtype or "octet-stream")
        part.set_payload(content)
        encoders.encode_base64(part)
        # RFC 2231：中文文件名
        part.add_header("Content-Disposition", "attachment", filename=("utf-8", "", filename))
        message.attach(part)

    # ================= 收信 =================
    def fetch(
        self,
        subject: Optional[str] = None,
        limit: int = 1,
        mailbox: str = "INBOX",
        unseen_only: bool = False,
        match: str = "auto",
        scan_limit: int = 100,
        with_attachments_only: bool = False,
        subject_mode: SubjectMatchMode = "contains",
        since: Optional[_dt.date] = None,
    ) -> List[EmailMessage]:
        """取邮件（默认 UID 从新到旧）。

        :param subject: 主题过滤；``None``/空表示不过滤。
        :param limit: 最多返回几封匹配结果。
        :param match: ``auto``（先 UID 服务端 SUBJECT 搜、空则本地兜底）/ ``server`` / ``client``。
        :param scan_limit: 本地兜底时在时间窗口内最多扫描多少 UID。
        :param subject_mode: ``contains`` 子串 / ``equals`` 全文相等（服务端搜仅对 ``contains`` 有效）。
        :param since: 只在该日（含）之后的邮件里搜（IMAP SINCE）。
        """
        config = self.config.validate_for_fetch()
        connection = None
        try:
            connection = self._imap_connect(config)
            connection.select(mailbox, readonly=True)

            used_server = False
            if subject and subject_mode == "contains" and match in ("auto", "server"):
                candidates = self._search_server(connection, subject, unseen_only, since=since)
                used_server = True
            elif subject:
                candidates = self._recent_uids(connection, unseen_only, scan_limit, since=since)
            else:
                candidates = self._all_uids(connection, unseen_only, since=since)

            results = self._collect(
                connection,
                candidates,
                subject,
                limit,
                with_attachments_only,
                subject_mode=subject_mode,
            )

            # auto：服务端搜到了但本地按解码主题复核后一封都不剩（编码差异导致），
            # 再扫最近 N 封兜底一次。
            if not results and used_server and match == "auto" and subject:
                log.info("服务端搜索结果复核后为空，回退扫描最近 %s 封", scan_limit)
                fallback = self._recent_uids(connection, unseen_only, scan_limit, since=since)
                results = self._collect(
                    connection,
                    fallback,
                    subject,
                    limit,
                    with_attachments_only,
                    subject_mode=subject_mode,
                )

            if not results:
                log.info("没有符合条件的邮件（subject=%r）", subject)
            else:
                log.info("取到 %s 封邮件（subject=%r）", len(results), subject)
            return results
        except (imaplib.IMAP4.error, OSError) as exc:
            raise MailError(f"邮件读取失败（{config.imap_host}:{config.imap_port}）：{exc}") from exc
        finally:
            if connection is not None:
                try:
                    connection.logout()
                except (imaplib.IMAP4.error, OSError):
                    pass

    def _collect(
        self,
        connection,
        candidates: List[bytes],
        subject: Optional[str],
        limit: int,
        with_attachments_only: bool,
        subject_mode: SubjectMatchMode = "contains",
    ) -> List[EmailMessage]:
        """从新到旧解析候选 UID，按解码后的主题做最终复核。"""
        results: List[EmailMessage] = []
        for uid in reversed(candidates):
            if len(results) >= limit:
                break
            raw = self._fetch_raw(connection, uid)
            if raw is None:
                continue
            uid_s = uid.decode() if isinstance(uid, bytes) else str(uid)
            parsed = self.parse(raw, uid=uid_s)
            if subject and not subject_matches(subject, parsed.subject, subject_mode):
                continue
            if with_attachments_only and not parsed.attachments:
                continue
            results.append(parsed)
        return results

    def fetch_one(self, subject: Optional[str] = None, **kwargs) -> Optional[EmailMessage]:
        """只取一封，取不到返回 ``None``（老流程最常见的用法）。"""
        messages = self.fetch(subject=subject, limit=1, **kwargs)
        return messages[0] if messages else None

    def fetch_attachments(
        self,
        subject: Optional[str] = None,
        save_dir: str = ".",
        limit: int = 1,
        **kwargs,
    ) -> List[str]:
        """取最新一封匹配邮件的附件并落盘，返回本地路径列表。

        等价于老代码::

            emails = fetch_emails(subject=..., limit=1)
            files = download_attachment(emails[0]["attachments"], save_folder)
        """
        message = self.fetch_one(subject=subject, limit=limit, **kwargs)
        if message is None:
            log.warning("未匹配到邮件，主题：%r", subject)
            return []
        return [item.save(save_dir) for item in message.attachments]

    # ---------------- 按 UID 浏览（不改变已读） ----------------
    def list_uid_summaries(
        self,
        mailbox: str = "INBOX",
        since: Optional[_dt.date] = None,
        subject: Optional[str] = None,
        subject_contains: Optional[str] = None,
        subject_mode: SubjectMatchMode = "contains",
        limit: int = 100,
        order: Literal["uid_desc", "uid_asc"] = "uid_desc",
        unseen_only: bool = False,
    ) -> List[MailUidSummary]:
        """摆渡轮询：按 UID 列举候选（仅 PEEK 头，不改已读）。

        :param limit: 最多返回多少封**匹配**摘要（不是扫描 UID 上限）。
        :param order: ``uid_desc`` 新信优先（默认）；``uid_asc`` 旧信在前。
        """
        pattern = subject if subject is not None else subject_contains
        config = self.config.validate_for_fetch()
        connection = None
        try:
            connection = self._imap_connect(config)
            connection.select(mailbox, readonly=True)
            uids = self._all_uids(connection, unseen_only, since=since)
            ordered = sorted(uids, key=lambda item: int(item))
            if order == "uid_desc":
                ordered = list(reversed(ordered))
            results: List[MailUidSummary] = []
            for uid in ordered:
                if len(results) >= limit:
                    break
                summary = self._peek_header_summary(connection, uid)
                if summary is None:
                    continue
                if pattern and not subject_matches(pattern, summary.subject, subject_mode):
                    continue
                results.append(summary)
            if order == "uid_asc":
                results.sort(key=lambda item: int(item.uid))
            return results
        except (imaplib.IMAP4.error, OSError) as exc:
            raise MailError(f"UID 列表失败：{exc}") from exc
        finally:
            if connection is not None:
                try:
                    connection.logout()
                except (imaplib.IMAP4.error, OSError):
                    pass

    def fetch_by_uid(self, uid: Union[str, int], mailbox: str = "INBOX") -> EmailMessage:
        """按 UID 拉取整封邮件（BODY.PEEK，不改变已读）。"""
        config = self.config.validate_for_fetch()
        connection = None
        try:
            connection = self._imap_connect(config)
            connection.select(mailbox, readonly=True)
            raw = self._fetch_raw(connection, uid)
            if not raw:
                raise MailError(f"UID={uid} 无内容")
            return self.parse(raw, uid=str(uid))
        except (imaplib.IMAP4.error, OSError) as exc:
            raise MailError(f"读取 UID={uid} 失败：{exc}") from exc
        finally:
            if connection is not None:
                try:
                    connection.logout()
                except (imaplib.IMAP4.error, OSError):
                    pass

    def fetch_uid_attachments(
        self,
        uid: Union[str, int],
        save_dir: str,
        mailbox: str = "INBOX",
    ) -> List[str]:
        """按 UID 下载附件到目录（BODY.PEEK 全文，不改变已读）。"""
        os.makedirs(save_dir or ".", exist_ok=True)
        parsed = self.fetch_by_uid(uid, mailbox=mailbox)
        return [item.save(save_dir) for item in parsed.attachments]

    # ------------------------------------------------------------------
    def _imap_connect(self, config: MailConfig):
        if config.resolved_imap_ssl:
            connection = self._with_timeout(imaplib.IMAP4_SSL, config)
        else:
            connection = self._with_timeout(imaplib.IMAP4, config)
            if config.resolved_imap_starttls:
                connection.starttls()
        if config.smtp_password:
            connection.login(config.smtp_sender, config.smtp_password)
        return connection

    @staticmethod
    def _with_timeout(factory, config: MailConfig):
        try:
            return factory(config.imap_host, config.imap_port, timeout=config.timeout)
        except TypeError:  # Python < 3.9 的 imaplib 没有 timeout 参数
            connection = factory(config.imap_host, config.imap_port)
            try:
                connection.sock.settimeout(config.timeout)
            except (AttributeError, OSError):
                pass
            return connection

    def _recent_uids(
        self,
        connection,
        unseen_only: bool,
        scan_limit: int,
        since: Optional[_dt.date] = None,
    ) -> List[bytes]:
        """时间窗口内按 UID 升序，取末尾 ``scan_limit`` 个（较新）。"""
        uids = self._all_uids(connection, unseen_only, since=since)
        if scan_limit and len(uids) > scan_limit:
            return uids[-scan_limit:]
        return uids

    @staticmethod
    def _search_server(
        connection,
        subject: str,
        unseen_only: bool,
        since: Optional[_dt.date] = None,
    ) -> List[bytes]:
        """服务端 SUBJECT 搜索。

        中文主题必须走 ``search(charset, *criteria)``；服务器不支持 ``UTF8=ACCEPT``
        时会拒绝，此时退回不带 charset 的写法（ASCII 主题可用，中文通常失败），
        失败一律返回空列表，由调用方决定是否本地兜底。
        """
        parts: List[str] = []
        if unseen_only:
            parts.append("UNSEEN")
        if since is not None:
            parts.extend(["SINCE", imap_since_date(since)])
        parts.extend(["SUBJECT", f'"{subject}"'])
        attempts: List[Optional[str]] = ["UTF-8", None]
        for charset in attempts:
            try:
                if charset:
                    status, data = connection.uid("SEARCH", charset, *parts)
                else:
                    status, data = connection.uid("SEARCH", None, *parts)
            except (imaplib.IMAP4.error, UnicodeEncodeError, TypeError):
                continue
            if status != "OK":
                continue
            raw = data[0] if data and data[0] else b""
            uids = raw.split()
            if uids:
                return sorted(uids, key=lambda item: int(item))
        return []

    @staticmethod
    def _all_uids(
        connection,
        unseen_only: bool,
        since: Optional[_dt.date] = None,
    ) -> List[bytes]:
        parts: List[str] = []
        if unseen_only:
            parts.append("UNSEEN")
        if since is not None:
            parts.extend(["SINCE", imap_since_date(since)])
        if not parts:
            parts = ["ALL"]
        status, data = connection.uid("SEARCH", None, *parts)
        if status != "OK" or not data or not data[0]:
            return []
        uids = data[0].split()
        return sorted(uids, key=lambda item: int(item))

    @staticmethod
    def _fetch_raw(
        connection,
        uid: Union[bytes, str, int],
        headers_only: bool = False,
    ) -> Optional[bytes]:
        spec = "(BODY.PEEK[HEADER])" if headers_only else "(RFC822)"
        uid_token = uid.decode() if isinstance(uid, bytes) else str(uid)
        status, data = connection.uid("FETCH", uid_token, spec)
        if status != "OK" or not data:
            return None
        for part in data:
            if isinstance(part, tuple):
                return part[1]
        return None

    @staticmethod
    def _peek_header_summary(connection, uid: Union[bytes, str]) -> Optional[MailUidSummary]:
        uid_token = uid.decode() if isinstance(uid, bytes) else str(uid)
        status, msg_data = connection.uid(
            "FETCH",
            uid_token,
            "(INTERNALDATE BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE MESSAGE-ID)])",
        )
        if status != "OK":
            return None
        raw = None
        internal_date = ""
        for part in msg_data or []:
            if isinstance(part, tuple):
                raw = part[1]
                meta = part[0]
                if isinstance(meta, (bytes, bytearray)):
                    meta_text = meta.decode("utf-8", "replace")
                else:
                    meta_text = str(meta or "")
                # 形如：1 (UID 12 INTERNALDATE "08-Dec-2026 10:00:00 +0800" BODY[...]
                marker = "INTERNALDATE "
                pos = meta_text.upper().find(marker)
                if pos >= 0:
                    rest = meta_text[pos + len(marker) :].lstrip()
                    if rest.startswith('"'):
                        end = rest.find('"', 1)
                        if end > 1:
                            internal_date = rest[1:end]
                    else:
                        internal_date = rest.split()[0] if rest.split() else ""
                break
        if not raw:
            return None
        header = email.message_from_bytes(raw)
        return MailUidSummary(
            uid=uid_token,
            message_id=(header.get("Message-ID") or "").strip(),
            subject=decode_mime_header(header.get("Subject")),
            sender=decode_mime_header(header.get("From")),
            date=decode_mime_header(header.get("Date")),
            internal_date=internal_date,
        )

    # ------------------------------------------------------------------
    @staticmethod
    def parse(raw: bytes, uid: str = "") -> EmailMessage:
        """把原始 RFC822 字节解析成 :class:`EmailMessage`。"""
        message = email.message_from_bytes(raw)
        result = EmailMessage(
            uid=str(uid or decode_mime_header(message.get("Message-ID"))),
            subject=decode_mime_header(message.get("Subject")),
            sender=decode_mime_header(message.get("From")),
            recipients=decode_mime_header(message.get("To")),
            date=decode_mime_header(message.get("Date")),
            message_id=decode_mime_header(message.get("Message-ID")),
        )

        index = 0
        for part in message.walk():
            if part.is_multipart():
                continue
            content_type = part.get_content_type()
            disposition = (part.get("Content-Disposition") or "").lower()
            filename = part.get_filename()

            if content_type in _TEXT_TYPES and "attachment" not in disposition and not filename:
                text = _decode_payload(part)
                if content_type == "text/plain" and not result.body_text:
                    result.body_text = text
                elif content_type == "text/html" and not result.body_html:
                    result.body_html = text
                continue

            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            index += 1
            result.attachments.append(
                Attachment(
                    filename=_part_filename(part, index),
                    content_type=content_type,
                    content=payload,
                )
            )
        return result
