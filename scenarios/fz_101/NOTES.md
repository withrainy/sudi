# FZ-101 抖音正向工单未解决明细（外网获取 + 整理文件）

需求来源：`source_documents/-FZ101/需求及模板文件/服务质量部-抖音正向业务工单未解决明细导出需求书.docx`。
设计器应用：
- 外网：`抖音正向工单未解决明细提取`（获取、清洗、发结果邮件到内网）
- 内网：不单独新建应用；场景提供步骤码 `FZ-101-1`，由现有服质内网壳
  （同 FZ-97 的交付形式）按步骤码调用（收邮件→平台匹配→回最终邮件）
- 外网发飞书：设计器应用 `抖音正向工单未解决明细发送飞书` + 本场景 `run_ferry`
  （内部调用 `ferry_feishu`；也可用通用组件 `外网邮箱内容发送飞书`）

## 输入来源

- **表1 看板**：飞书群 `抖音正向物流-邮政客服质量沟通群`
  （`chat_id=oc_ea392066480ac6c02babd2ba5c5a7d58`）中**前一日发送**的
  `邮政正向yyyyMMdd工单履约解决率明细.xlsx` 卡片「查看数据明细」静态链接。
  同一天多条时按 `create_time` 取最晚版本；日期按东八区换算。
  录制的 `msgs.json` 显示 2026-12-27 23:48 发送的文件是 `20261221`，所以自动模式
  按**消息发送日（运行日前一日）**选消息，结果日期仍由表1第一个【工单完结时间】决定。
- **表2 共享文档**：《邮政未解决明细》
  `wiki=BIK2wjx3uimlw6kxV8Ocd9KZnBb`。优先 `drive/v1/export_tasks` 导出 xlsx；
  当前飞书应用导出任务返回 `job_status=2`（无错误信息），因此实现了 Sheets API 回退：
  读取 metainfo → 从后往前找 `派送地址错误…` sheet → 读 A:I → 找包含目标日期的 sheet
  → 写本地 xlsx。回退时会按 Excel 序列还原 `工单完结时间`/`工单创建时间`。

## 清洗规则（与需求书一致）

- 表1：删除【解决类型】【是否物流商超时标识】；`工单ID→工单号`、`运单ID→邮件号`；
  邮件号数值 0 位小数；`是否重复进线标识` 1→是/0→否；筛选
  【解决结果-来源质检】= `未解决`；输出 11 列（保留两个【工单完结时间】）。
- 表2：按表1第一个【工单完结时间】日期取 sheet 并筛选同日期；保留
  `是否72小时内再次进线=1` 或 `=0 且 工单客观规则信号=0`；两列 1→是/0→否；
  输出 8 列：邮件号、工单号、工单完结时间、工单创建时间、三级工单名称、
  处理方快递商、工单客观规则信号、是否72小时内再次进线。
- 结果文件名：`抖音正向业务X月X日未解决工单明细（签收未收到&虚假签收）.xlsx`、
  `抖音正向业务X月X日未解决工单明细（派送地址错误&催派送）.xlsx`（`X月X日` 不补 0）。

## 实现要点

- 飞书接口全部走 `requests`，不依赖浏览器/登录态；app 凭据读
  `{配置路径}/feishu_config.json` 的 `FZ101抖音正向工单未解决明细RPA`。
- 表1 下载到 `.tmp_table1.xlsx` 后先 `read_table1` 校验表头/日期，再 `os.replace`
  原子落盘；表2 同样先校验/清洗再落盘；两张结果表都写成功后才写 `ready.flag`。
- 单表下载/校验失败重试 `DOWNLOAD_RETRY_TIMES=3`；失败返回 failure outcome，
  不发异常邮件预警。
- 自动补数：无历史只跑运行日前一日；有历史在近 10 日窗口内补未处理消息日；
  群里本就没有看板文件的日期记入 `.processed_days.json`（status=no_data）并静默跳过。
  手工传 `数据日期` 时强制重做并校验表1日期与手工日期一致。
- 结果表用 openpyxl 新建工作簿、单 sheet（`Sheet1`），表2 的日期列保留 datetime，
  邮件号写数值；表1 邮件号设置数字格式 `0`。

## 验证

- 单测：`scenarios/fz_101/tests/test_fz_101.py`（8 条：清洗、sheet 选择、消息版本选择、
  Sheets API 回退、补数规划、完整运行幂等、重试 3 次）。
- 样例核对：用 `source_documents/-FZ101` 的 12-16 表2 清洗得到 422 行，与客户结果文件
  `Sheet2` 的 422 条（邮件号+工单号）集合完全一致；表1（20261221）清洗得到 2501 行。
- 真实飞书联调（2026-12-28）：前一日消息表1 `20261221` 下载正常；表2 Drive 导出失败后
  Sheets API 回退成功，选出 `派送地址错误（12.28-31）` sheet，生成 451 行结果2。

## 外网发邮件 / 内网阶段（第二轮）

- 外网结果邮件：主题 `[FZ-101][RESULT][数据日期]`，一张邮件带两张结果表；流程参数
  `邮箱账号`（即发件邮箱）/`邮箱密码`、`目标邮箱`；外网固定 `mail.ems.com.cn`；
  `目标邮箱` 留空时默认发给 `邮箱账号` 自己（内网从同一收件箱取件）。
  发信配置在场景内强制为 `mail.ems.com.cn` **SMTP 465 SSL / IMAP 993 SSL**，
  不信任旧内核 `build_mail` 的默认端口；旧内核/旧参数若把 SMTP 端口写成 993，
  会自动纠正为 465（否则发结果邮件会连 993 超时）。
- 表1 看板文件下载：卡片里的链接是 `lf3-static.bytednsdoc.com` 静态文件地址，
  下载先匿名（带浏览器 UA/Referer），只有匿名返回 401/403 才带飞书鉴权重试；
  失败信息包含 `host`、`file`、`Server`/`Via`/`Content-Type` 与响应体片段。
  处理日志会标出 `message_date/file_date/file=...`（表1 待下载/下载完成、
  表2 开始处理/下载完成/导出回退），不再只有“表1/表2”。
  卡片标注链接有效期 24 小时；自动补数窗口会尝试历史消息链接，失败按消息日逐个记录。
- 内网收邮件：参数 `收件邮箱`（IMAP，地址/密码/imap_host 等）、`发件邮箱`（内网 SMTP，
  缺省 `10.3.15.204:25`）、`目标邮箱`；步骤码 `FZ-101-1`，壳 `OpenBrowser` 打开浏览器，
  登录服质平台后直接在同源页面用异步 fetch 调平台接口。
- 退出账号（同 FZ-97）：`run_items` 在用过浏览器登录的 `finally` 中调用
  `restore_quality_home()`（见 `_platform.py`），导航回服质主页面并轮询到
  `//div[contains(@class,"avatar-wrapper")]` 与 `//ul[@role="menubar"]` 同时出现；
  场景内只回主页不自行注销，由壳在业务结束后统一 `logout`
  （点头像 → `//span[text()="退出登录"]`）。报表/接口直链页没有菜单，不回主页
  会导致 `quality_platform.logout` 的 `already_in_system` 检查跳过注销。
- 平台接口（录制 HAR）：
  - 上传：`POST /jdfz/so-novel-biz/douyinMailQuery/uploadFile`，multipart 字段 `uploadFile`，
    须使用指定模板（两列：邮件号、抖音工单号）；
  - 任务列表：`POST /jdfz/so-novel-biz/customQuery/getTaskUrlList?size=20&current=1`；
  - 下载：`GET /jdfz/so-novel-biz/customQuery/download/{id}`，响应为嵌套 zip，内含 xlsx；
  - 请求头带 `X-Token`（页面 localStorage.loginInfo.token / cookie auth_token）、
    `Functionid`、`Rand-Code`。
- 合并：按 邮件号+工单号 把平台查询出的 `收寄省/收寄市/收寄区/收寄网点机构/
  收寄网点机构机构编码` 追加到原结果表（保留原列原格式）；未匹配行保留、收寄列留空。
- 最终摆渡邮件：主题 `[FZ-101][未解决明细][日期~日期][FEISHU]`，正文固定话术+`[FERRY_META]`，
  附件两张最终结果表；成功后写 `.ferry_done.json`。
- 飞书摆渡：场景导出 `ferry_feishu` / `FERRY_KEY="FZ101抖音正向工单未解决明细下发RPA"` /
  `FERRY_MAIL_EARLIEST="2026-12-28"`，参考 FZ-84 外网飞书交付形式；
  独立应用 `抖音正向工单未解决明细发送飞书` 调用 `run_ferry(params)`：参数
  `基础文件夹路径`/`邮箱账号`/`邮箱密码`/`配置路径`/`扫描上限`，只处理
  `demand_allow={"FZ-101"}` 的 `[FEISHU]` 摆渡邮件，避免顺带推送其它需求；
  **本机配置需填全国业务对接群 chat_id**（当前仅新增了空占位，未填前管线不会启用 FZ-101）。
- 单元测试：新增 `tests/test_fz_101_mail_inner.py`，覆盖外网发信、模板生成、查询合并、
  嵌套 zip 解析、邮箱发现与完整内网流程（mock 平台/邮箱）、飞书 ferry_feishu。

## 外网发飞书旧内核兼容

外网前置机上的 `sudi_rpa` 可能仍是 `0.1.1`：

- 该版本 `extranet_pipeline.process_mailbox` 没有 `params` 参数，且管线按
  `feishu_const` 内的固定映射自行发飞书，不会调用场景的 `ferry_feishu`；
- `_ferry.run_ferry` 先用 `inspect.signature` 判断管线是否接受 `params`：
  接受时走新管线（`demand_allow={"FZ-101"}`），不接受时回退到场景内兼容扫描，
  直接使用 toolkit 邮件客户端 + `idempotency` + `ferry_feishu` 发送；
- 已用仓库初版（VERSION 0.1.1）重建运行环境验证：只处理 FZ-101 摆渡邮件，
  重复运行按 `ferry_processed.json` 跳过。
- 旧回退扫描同时兼容 ISO（`FERRY_MAIL_EARLIEST` 的 `yyyy-MM-dd`）与 RFC 邮件日期；
  此前 ISO 解析失败会退回“今天”，导致超过当天的最早日之后摆渡邮件被误跳过。

## 旧版 sudi_rpa 内核兼容（场景注册失败修复）

设计器 / 前置机可能仍是较早的 `sudi_rpa`：没有 `sudi_rpa.errors`，服质登录仍在
`sudi_rpa.logins.quality_platform`，也可能没有 `sudi_rpa.extranet_const`。
`_compat.py` 做最小兼容（参考 FZ-97）：

- `LoginError` 优先 `sudi_rpa.errors`，缺失时使用本地同字段异常；
- 服质登录优先 `sudi_rpa.platforms.quality_platform`，缺失时回退
  `sudi_rpa.logins.quality_platform`；
- 外网邮件默认配置优先 `sudi_rpa.extranet_const.build_mail`，缺失时使用本地等价默认
  （`mail.ems.com.cn` SMTP 465 SSL / IMAP 993 SSL）。

已用旧版 `sudi_rpa` 工作副本验证 `import sudi_rpa.scenarios.fz_101` 成功且
`FZ-101-1` 可注册。
