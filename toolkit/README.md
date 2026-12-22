# rpa_toolkit —— RPA 统一工具模块（飞书 / 邮件）

从设计器现有 **7 个应用 + 7 个组件** 里 19 份重复的通知代码中提炼出来的独立 Python 包。
**不依赖任何应用内部模块**（原来每个文件开头都要 `from .func_temp import glv`、
`from core.logger import logger`，现在都不需要了），可以单独 `import`、单独测试、单独管版本。

```
rpa_toolkit/
├── __init__.py            对外统一出口
├── config.py              FeishuConfig / MailConfig / split_notify_info
├── exc.py                 ToolkitError 及 4 个子类
├── http.py                FeishuHTTP：超时、重试、错误映射
├── mail.py                MailClient：SMTP 发信 + IMAP 收信
├── feishu/
│   ├── auth.py            tenant_access_token 缓存
│   ├── im.py              发消息 / 发文件 / 拉群消息 / 下载群文件
│   ├── bitable.py         多维表格（含按主键 upsert）
│   ├── sheets.py          电子表格
│   └── drive.py           云文档导入导出、权限、doc_records.json
├── config/example.json    mail / feishu 结构模板
├── tests/                 离线单测（含 test_deployment）
```

---

## 一、怎么在 RPA 项目里用

设计器的流程文件在 `subflows/*.py`，通过 `import_root` 找同级包。两种接入方式：

**方式 A（推荐，先这样用）**：把整个 `rpa_toolkit/` 目录放到应用的 `import_root` 下，
与组件目录平级：

```
<import_root>/
├── rpa_toolkit/            ← 本包
├── 处理率分析表格写入/
└── 我的应用/
```

流程里直接：

```python
from rpa_toolkit import Feishu, FeishuConfig
```

**方式 B（后续）**：把本包发布成一个设计器组件（组件名 `rpa_toolkit`），
各应用静态 `import` 即可自动跟随组件激活版本升级。目录需变成
`packages_root/rpa_toolkit/rpa_toolkit/`，并补 `subflows/main.py` 与 `variables.py`。

> 设计器运行时自带 `requests`；本包只用 `requests` + 标准库，与原代码依赖一致。

---

## 二、快速开始

### 飞书

```python
from rpa_toolkit import Feishu, FeishuConfig

feishu = Feishu(FeishuConfig(
    app_id="cli_xxx",
    app_secret="xxx",
    chat_id="oc_xxx",            # 老配置里的 group_id
))

# 文本（超长自动分片）
feishu.im.send_text("处理完成，共 12 条")

# 文件
feishu.im.send_file(r"D:\RPA\结果.xlsx")

# 图片（聊天中直接显示图片）
feishu.im.send_image(r"D:\RPA\结果.png")

# 多维表格：按主键有则更新、无则新增
records = [
    {"fields": {"业务名称": "申诉量（件）", "2026-10-08": 1234}},
]
result = feishu.bitable.upsert(
    records,
    primary_field="业务名称",
    app_token="I9rnbE7f6a0AtpsNAT3cyjLYnSd",
    table_id="tblXXXX",
)
print(result.summary())   # 共 1 条：新增 1、更新 0、失败 0

# 电子表格读取
rows = feishu.sheets.read_table(spreadsheet_token="UKCpwDvl...", sheet_id="6167b8")
data = feishu.sheets.to_column_map(rows, header_row=1, key_column="省份")

# 云文档：本地 Excel -> 在线表格
info = feishu.drive.import_to_online(r"D:\RPA\拆分.xlsx", folder_token="Uo6zfLe...")
print(info["url"])

# 群文件下载（自动翻页找）
path = feishu.im.find_and_download_file("10月数据.xlsx", chat_id="oc_xxx", save_dir=r"D:\RPA")
```

### 邮件

```python
from rpa_toolkit import MailClient, MailConfig

mail = MailClient(MailConfig(
    smtp_host="mail.ems.com.cn",
    smtp_port=25,          # SMTP 端口：465 / 587 / 25
    imap_port=993,         # IMAP 端口：993 / 143  ← 与 SMTP 严格分开
    smtp_sender="someone@chinapost.com.cn",
    smtp_password="***",
))

# 取一封 + 落盘附件（等价老代码 fetch_emails + download_attachment）
paths = mail.fetch_attachments(
    subject="服务质量部投诉受理情况2026-10-01-2026-10-31",
    save_dir=r"D:\RPA",
)

# 需要正文时
msg = mail.fetch_one(subject="理赔质量通报2026-10-30")
print(msg.subject, msg.sender, msg.date)
print(msg.body_text[:200])

# 发信（老代码这条链路因为 SMTP/IMAP 端口混用一直是坏的）
mail.send("测试主题", "正文", attachments=[r"D:\RPA\结果.xlsx"], to="a@b.com")
```

### 速递内外网部署（84/86 摆渡）

结构见 `config/example.json`。**mail / feishu 各一段 dict 由设计器变量传入**：

```python
from rpa_toolkit import make_mail_client, make_feishu

mail = make_mail_client(glv["mail"])
mail.send(...)
mail.fetch_attachments(subject="[84-FZ]", save_dir=".")

make_feishu(glv["feishu"]).im.send_file("结果.xlsx")

for item in mail.list_uid_summaries(subject_contains="[84-FZ]"):
    mail.fetch_uid_attachments(item.uid, save_dir=".")
```

内网、外网设计器上的 `glv["mail"]` 内容不同即可，API 相同。

**发送方可能重复发信**：用 `list_uid_summaries` 列举匹配信（默认 UID 新→旧）→ 按 UID `fetch_by_uid` / `fetch_uid_attachments`；包内提供 `message_id`、``attachment_payload_digest()`` 便于应用层做幂等，**不内置幂等表**。

### 复用老配置字典

```python
from rpa_toolkit import split_notify_info, MailClient

mail_cfg, feishu_cfg = split_notify_info(glv["notify_info"][0])
mail = MailClient(mail_cfg)
```

也支持 `feishu_info[0]`：

```python
from rpa_toolkit import Feishu
feishu = Feishu.from_mapping(glv["feishu_info"][0])
```

---

## 三、老接口 → 新接口对照

| 老代码（`消息通知.py` / `飞书接口操作.py` / …） | 现在 |
|---|---|
| `send_email(receiver_email, subject, content_text, content_html, file_list)` | `MailClient.send(subject, body_text, body_html=, attachments=, to=)` |
| `fetch_emails(subject, limit) -> list[dict]` | `MailClient.fetch(subject, limit) -> list[EmailMessage]`；需要老字典结构就 `.as_dict()` |
| `download_attachment(attachment, save_folder)` | `msg.attachments[i].save(dir)` 或 `MailClient.fetch_attachments(subject, dir)` |
| `feishu_get_access_token(app_id, app_secret)` | `FeishuAuth.token()` / `Feishu.token()`（带缓存） |
| `feishu_send_msg(token, receive_id, type, msg)` | `im.send_text(text, receive_id=, receive_id_type=)` |
| `feishu_upload_file(token, path)` | `im.upload_file(path)` |
| `feishu_send_file(token, receive_id, type, path)` | `im.send_file(path, receive_id=)` |
| `feishu_get_group_msg(token, group_id, only_file)` | `im.list_messages(chat_id, only_file=)`（自动翻页） |
| `feishu_download_msg_file(token, msg_id, file_id, name, folder)` | `im.download_message_file(message_id, file_key, name, dir)` |
| `feishu_get_msg_file_pro(token, group_id, name, folder)` | `im.find_and_download_file(name, chat_id, dir)` |
| `get_access_token` + `get_sheet_info`（多维表格） | `bitable.tables(app_token)` |
| `get_field_info` / `add_field` / `update_field` / `del_field` | `bitable.fields()` / `add_field()` / `ensure_fields()` |
| `add_records_pro(..., primary_field)` | `bitable.upsert(records, primary_field)` |
| `get_records(...)` | `bitable.records()` / `iter_records()`（全量翻页） |
| `add_records` / `update_record` / `del_records` | `bitable.create_records()` / `update_records()` / `delete_records()`（批量） |
| `get_files` / `create_file` / `create_file_pro` | `drive.list_files()` / `bitable.create_app()` / `bitable.create_table()` |
| `飞书表格数据获取.get_sheet_info/values_get/values_prepend/values_set` | `sheets.sheet_list()` / `values_get()` / `values_prepend()` / `values_set()` / `values_append()` |
| `read_excel_data(res)`（依赖 pandas） | `sheets.to_column_map(rows, header_row=1, key_column="省份")`（纯标准库） |
| `FeiShuSheetAPI.import_excel_to_online` | `drive.import_to_online(path, folder_token=)` |
| `FeiShuSheetAPI.export_online_to_local` | `drive.export_to_local(doc_token, save_path)` |
| `FeiShuSheetAPI.add_permission_member` | `drive.add_permission(doc_token, member_id, ...)` |
| `doc_records.json` 手工读写 | `DocumentRecordStore(path).put/get/update` |
| `send_msg_main(title, msg, file_list)`（多渠道群发，无人调用） | 未移植；按需自己组合 `mail.send` + `im.send_text` + `im.send_file` |

---

## 四、相对老代码的行为变化（都是有意为之）

1. **SMTP / IMAP 端口分离**
   `MailConfig` 有独立的 `smtp_port` 与 `imap_port`。老配置缺 `IMAP_port` 时仍回退到
   `SMTP_port`（保持兼容），但会 `warnings.warn` 提示，不再静默把 993 当 SMTP 用。

2. **多维表记录全量翻页**
   `get_records` 老实现只取 `page_size=200` 且不翻页，表超过 200 行会把已有记录重复
   `batch_create`。现在 `iter_records` 一直翻到 `has_more=false`。

3. **主键取值归一化**
   老代码写死 `fields[primary][0]["text"]`，主键为空会 `IndexError`、主键是数字/多选取不到。
   现在 `cell_text()` 统一处理（`1.0` → `"1"`，`[{"name":"张三"}]` → `"张三"`）。
   主键为空的记录会进 `result.failed` 并说明原因，不会写脏数据。

4. **token 缓存与失效重试**
   老代码每次调用重新取 token；现在进程内缓存、提前 120s 刷新、遇到 `99991663` 自动刷新重试一次。

5. **失败可见**
   全部用标准 `logging`（logger 名 `rpa_toolkit`），不再只 `print`。
   飞书 `code != 0` 抛 `FeishuAPIError`（带 `code` / `log_id`），网络问题抛 `HTTPError`。

6. **重试与限流**
   429 / 5xx / 网络异常指数退避重试，尊重 `Retry-After`。

7. **邮件健壮性**
   主题全片段解码；正文按 charset 解码并多级回退；附件名走 RFC 2231 并清洗非法字符
   （防目录穿越）、重名自动加序号；收件人统一转列表。

8. **长文本分片**
   `im.send_text` 超过 15000 字自动按行分片，并加 `（1/3）` 序号。

9. **可测试**
   全部网络调用可通过 `session=` 注入替身，`mail` 解析是纯函数，77 个单测零网络。

---

## 五、运行测试

```bash
# 在包含 rpa_toolkit 的目录下
python -m unittest discover -s rpa_toolkit/tests -t .
```

覆盖：

| 测试文件 | 内容 |
|---|---|
| `test_config.py` | 老字典兼容、端口语义、收件人解析、IMAP 回退告警 |
| `test_http.py` | 429/5xx 重试、网络异常、非 JSON、业务错误码、二进制下载、鉴权头 |
| `test_bitable.py` | **翻页回归**、自动建字段、空主键拒绝、数字主键匹配、分批、重复主键告警 |
| `test_mail.py` | GBK 主题/正文解析、RFC2231 附件名、附件落盘与重名、路径穿越 |
| `test_mail_fetch.py` | 假 IMAP：服务端搜索失败→本地兜底、只读 SELECT、附件过滤 |
| `test_feishu_im.py` | 文本分片、上传+发送文件、群消息翻页与 `max_pages` |
| `test_utils.py` | 长文本分片、表头清洗、列映射、`doc_records.json` |
| `test_package.py` | 所有子模块可导入、`__all__` 完整、老配置构造客户端 |

---

## 六、设计约定

- **配置只进不出**：模块不读全局变量、不读环境变量、不内置任何真实密钥。
- **异常单一根**：全部继承 `ToolkitError`。
- **一实例一配置**：`Feishu(config)` / `MailClient(config)`，多账号就多实例。
- **子能力可单独用**：不需要聚合入口时，可直接 `FeishuIM(cfg)`、`FeishuBitable(cfg)`。
- **超时默认 30s**，`max_retries` 默认 3，都可在 config 里改。
