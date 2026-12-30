# sudi_rpa

前置机安装的独立 Python 包：基础能力 + 按场景划分的执行入口。

协作 / 新场景接入见本目录 **`AGENTS.md`**（不依赖某一 IDE）。

## FZ-84（服质平台工单；DEMAND=`FZ-84`）

内网/制表入口会在**首次缺表下载前**调用 `sudi_rpa.platforms.quality_platform.login`（流程参数「登录信息」）；壳侧需先 `OpenBrowser`。纯摆渡/外网不登录。步骤码：`FZ-84-1` / `FZ-84-1-1` / `FZ-84-1-2`。

```python
from sudi_rpa.scenarios.fz_84 import IntranetConfig, run_intranet

outcomes = run_intranet(IntranetConfig(
    work_dir=r"D:\RPA\FZ-84",
    user_id="…",
    mail={...},
    target_emails=("relay@example.com",),
))
# outcomes 为 list[dict]：每个业务区间一项；可逐条上传中控台；同批共享 run_id
```

内网入口：`run_intranet` | `run_report` | `run_ferry`（`run_guard` → outcome 数组）。

外网：`run_mailbox_extranet` + `ferry_registry`；场景导出 `ferry_feishu`/`FERRY_KEY`；凭据在壳「配置路径」/`feishu_config.json`（样例 `feishu_config.example.json`）。服务器见 **`extranet_const`**。

**落盘**：`{work_dir}/{start}_{end}/` 一层业务区间目录，原始导出与通报表**同目录平铺**（不拆用途子夹）。补数以区间目录名为准。

**自动补数**（`start_date` / `end_date` 均留空时）：扫描 `work_dir` 下 `{start}_{end}` 目录，目录内 A/B 通报表成对则视为完整；近 **10** 日按日滚动 `calc_window` 找缺口并依次制表（`run_intranet` 每段成功后发摆渡）。无完整区间时只跑当次（数组长度 1）；有记录则从「max(最早区间起点, 近 10 日窗)」补到当次，**每缺口一项 outcome**；已齐返回 `[]`。手工指定起止则只跑该区间。

## FZ-97（服务质量部每周 RPA 取数；DEMAND=`FZ-97`）

每周一取数：登录服务质量平台（`quality_platform`）→ 智能判责 → 按「统计报表」查询并导出 **12 张原始表** → 分两封邮件发送到流程参数「目标邮箱」（发件配置「发件邮箱」）。
**按周**运行：不指定日期时固定取 **`-1w1 ~ -1w7`（上周一 ~ 上周日）**，不是按执行日滚动的 T-7~T-1（2026-12-21 所在周任意一天运行 → 2026-12-14 ~ 2026-12-20）。自动补数只在**周一**锚点近 10 日内补缺口，无历史只跑当次。手工 `start_date` / `end_date` 须同时填或同时留空。

- 第一组（邮件一，主题 `服务质量部每周RPA取数- YYYYMMDD-MMDD`，6 张）：投诉量率、投诉分类、投诉环节、处理机构前十、收寄机构前十、投递机构前十；
- 第二组（邮件二，主题 `服务质量部每周RPA取数（时限）- YYYYMMDD-MMDD`，6 张）：特快时限投诉量率、特快时限投诉环节、特快时限处理机构/收寄机构/投递机构/运输机构前十（基础产品-特快专递 + 时限类）；
- 步骤码：`FZ-97-1`（取数+发信）、`FZ-97-1-1`（仅取数）、`FZ-97-1-2`（仅发信）；`FZ-97` 兼容一步；入口 `intranet` / `report` / `mail`（`ferry` 别名）。
- 落盘：`{基础文件夹路径}/FZ-97/{start}_{end}/` 平铺 12 张需求命名的原始表（`投诉量率20261214-1220.xls` 等）+ `.mail_done.json`（两封邮件按组记录，失败可只补发）。
- 每张表下载异常重试 **3 次**；12 张齐后才发信；**忽略需求 4.1 的异常邮件预警**（失败只记日志并返回失败 outcome）。
- 登录成功后由壳通用 `logout(login_kinds)` 调 `quality_platform.logout`（头像 `//div[contains(@class,"avatar-wrapper")]` → `//span[text()="退出登录"]`）；场景结束前会先回服质主页面（报表直链页无菜单/头像），确保 logout 能点到。
- 兼容旧版 `sudi_rpa` 内核（无 `errors.py` / 服质登录仍在 `logins.quality_platform`）；`runner` 加载场景失败会打出完整 traceback，并在下次调用重试失败模块。

## FZ-101（抖音正向业务工单未解决明细；DEMAND=`FZ-101`）

需求来源：`source_documents/-FZ101`。全流程分三段：

1. **外网获取整理**（设计器应用 `抖音正向工单未解决明细提取`，入口 `extranet`）
2. **内网平台匹配**（步骤码 `FZ-101-1` / 入口 `intranet`，复用现有服质内网壳，
   不单独新建设计器应用，交付方式同 FZ-97）
3. **外网发飞书**（设计器应用 `抖音正向工单未解决明细发送飞书` 扫描摆渡邮件并
   调用场景 `run_ferry` / `ferry_feishu`；配置键 `FERRY_KEY`）

### 外网获取整理

- 飞书群 `抖音正向物流-邮政客服质量沟通群`：取**前一日发送**的最新版本看板
  `邮政正向yyyyMMdd工单履约解决率明细.xlsx`（卡片「查看数据明细」静态链接）；
- 置顶共享文档《邮政未解决明细》（wiki token 固定）：优先 Drive 导出任务，导出失败时
  自动回退 Sheets API 读取包含目标日期的 `派送地址错误…` sheet；
- 清洗生成两张结果表，文件名日期取表1第一个【工单完结时间】列（`X月X日`）：
  - `抖音正向业务X月X日未解决工单明细（签收未收到&虚假签收）.xlsx`
  - `抖音正向业务X月X日未解决工单明细（派送地址错误&催派送）.xlsx`
- 落盘：`{基础文件夹路径}/FZ-101/{数据日期}/`，原始表与结果表平铺；两张结果表齐后写
  `ready.flag`。单表下载/校验失败重试 **3 次**。
- 日志会按 `message_date/file_date/file=...` 标出正在处理的看板文件；表1 看板链接
  下载先匿名（浏览器 UA），401/403 再带飞书鉴权重试，失败信息包含域名、响应头和
  响应片段，便于排查外网代理/网络拦截。
- 自动（`数据日期` 留空）：取运行日前一日群消息；无历史只跑当次；有历史在近 10 日补
  未处理的消息日（群里本来没有看板文件的日期静默跳过并记台账）。手工 `数据日期` 强制重做。
- 飞书凭据：`{配置路径}/feishu_config.json` 的键 `FZ101抖音正向工单未解决明细RPA`
  （`app_id` / `app_secret` / `chat_id` / `群聊名`；`chat_id` 留空时用群 ID 兜底）。
- 结果发送：流程参数 `邮箱账号`（即发件邮箱）/`邮箱密码`（外网 `mail.ems.com.cn`），
  发给 `目标邮箱`（留空默认发给 `邮箱账号` 自己，方便内网同一收件箱取件）；
  主题 `[FZ-101][RESULT][数据日期]`，附件为两张结果表；
  成功后写 `.intranet_mail_done.json`，自动补发已完成但未发邮件的数据日。
  外网发信配置在场景内固定为 `mail.ems.com.cn` **SMTP 465 SSL / IMAP 993 SSL**，
  不依赖旧内核 `build_mail` 的默认值（旧内核可能把 SMTP 端口误配成 993）。

### 内网平台匹配（步骤码 `FZ-101-1`）

- 流程参数：`基础文件夹路径`、`数据日期`（留空自动扫描收件邮箱未处理邮件）、
  `登录信息`（服质平台，服务调度/智能判责）、`收件邮箱`（IMAP，收结果邮件）、
  `发件邮箱`（内网 SMTP，默认 `10.3.15.204:25`）、`目标邮箱`（外网收件邮箱）。
- 从收件邮箱取 `[FZ-101][RESULT][日期]` 邮件附件 → 输入放 `input/`；
  按平台指定模板 `邮件号/抖音工单号` 生成上传模板 → 调平台接口
  `douyinMailQuery/uploadFile` 上传 → 轮询 `customQuery/getTaskUrlList` →
  下载 `customQuery/download/{id}`（嵌套 zip）→ 解出 xlsx；
- 合并：把平台返回的 `收寄省/收寄市/收寄区/收寄网点机构/收寄网点机构机构编码`
  追加到原结果表（保留原列与原格式，按 邮件号+工单号 匹配），输出同名结果表到日期目录；
- 最终邮件：主题 `[FZ-101][未解决明细][日期~日期][FEISHU]`，正文固定话术
  （`[FERRY_META]` 包裹），附件两张最终结果表；成功后写 `.ferry_done.json`。
- 浏览器：壳 `OpenBrowser` 打开；登录由 `platforms.quality_platform.login` 完成；
  执行结束壳按 `login_kinds` 调通用 `logout`（头像 `//div[contains(@class,"avatar-wrapper")]`
  → `//span[text()="退出登录"]`）。

### 外网发飞书

- 设计器应用 `抖音正向工单未解决明细发送飞书`：参数 `基础文件夹路径`、`邮箱账号`、
  `邮箱密码`、`配置路径`、`扫描上限`；场景入口 `run_ferry(params)` 只用
  `demand_allow={"FZ-101"}` 扫描外网邮箱的摆渡邮件（不处理同机其它需求），
  再调 `ferry_feishu` 发送正文话术 + 两张最终结果文件到配置群。
- 旧版 `sudi_rpa`（如 0.1.1）的 `extranet_pipeline.process_mailbox` 没有 `params`
  参数且不调用场景 `ferry_feishu`：`run_ferry` 会自动回退到场景内兼容扫描
  （底层邮件/幂等/飞书 API），只处理 FZ-101 的 `[FEISHU]` 摆渡邮件。
- 场景导出 `ferry_feishu`、`FERRY_KEY = "FZ101抖音正向工单未解决明细下发RPA"`、
  `FERRY_MAIL_EARLIEST = "2026-12-28"`；也可使用通用组件 `外网邮箱内容发送飞书`
  （扫描邮箱主题按 `FZ-101` 路由，但会处理所有已启用需求）。
- 本机 `feishu_config.json` 需要为该键配置 `app_id` / `app_secret` / `chat_id`（全国业务对接群）/
  `群聊名`；未配置 `chat_id` 时该场景不会被邮箱管线启用（避免发错群）。
- 场景入口：`sudi_rpa.scenarios.fz_101`（`config_for_entry("extranet", params)` +
  `run_extranet(config)`；内网 `config_for_entry("intranet", params)` + `run_intranet(config)`）。

## 新一代寄递（platforms/xinyidai）

登录/同源下载与服质分离（`SERVER_BASE=https://10.4.188.1`）。内网一步场景（下载+制表+直发邮件）共用壳步骤码=`DEMAND`，落盘 `{基础路径}/{DEMAND}/{数据日}/`，模板随包 `scenarios/<slug>/templates/template_{DEMAND}.xlsx`；收件人只来自流程参数「目标邮箱」。

| DEMAND | 旧 task | 登记册 | 频率 / 数据日 | 场景包 |
|--------|---------|--------|---------------|--------|
| **GJ-8** | 107 | 8-GJ | 每日；默认 T−2；近 **10** 日补缺 | `gj_8` |
| **GJ-9** | 108 | 9-GJ | 每周五；滚存 offset=0；规划只取周五 | `gj_9` |
| **GJ-75** | 122 | 75-GJ | 每日；默认 T−7；近 **10** 日补缺 | `gj_75` |
| **GJ-18** | 117 | 18-GJ | 每月 5 号；报告月=上月 | `gj_18` |
| **GN-32** | 201 | 32-GN | 每月 4 号；报告月=上月（待联调验证项） | `gn_32` |
| **GJ-24** | 121 | 24-GJ | 每月 20 号；报告月=上月 | `gj_24` |
| **GJ-22** | 119+120 | 22-GJ | 每月 15 号；报告月=上月；**原场景19下载+20制表一步合并**（不单立 GJ-23） | `gj_22` |
| **GJ-83** | 125 | 83-GJ | 每周四；窗=周二～周一；手工数据日期必填**周二** | `gj_83` |
| **GJ-12** | 独立旧应用 | 12-GJ | 每周一；窗=周六～周五；手工数据日期必填**周六**；留空时从最近完成周逐周补齐 | `gj_12` |
| **GJ-13** | 独立旧应用 | 13-GJ | 每周一；窗=周六～周五；手工数据日期必填**周六**；以上一周周报为底稿累积，留空时逐周补齐（不套 10 日窗）；先跑 GJ-12（实际值取其周报 N21；没有时找旧应用目录，参数「场景十结果路径」，默认 `D:/FGRPA`） | `gj_13` |
| **GJ-77** | 124 | 77-GJ | 先按旧注册每日；默认 T−1；近 **10** 日补缺。台账频率待确认 | `gj_77` |
| **GN-41** | 209 | 41-GN | 每周五；统计窗=周五−30～周五−1；手工数据日期必填**周五** | `gn_41` |

## TY-01（通用需求：新一代批量账密检测）

流程参数「登录信息」传对象数组，逐条检测能否登录：有 `机构代码` 的额外校验目标机构，没有的只校验认证是否成功。例如：

```json
[
  {"用户编号": "…", "用户密码": "…"},
  {"用户编号": "…", "用户密码": "…", "机构代码": "00003500", "备注": "…"}
]
```

异常账号（含平台错误原因）生成简易 HTML 报告，**邮件正文直接使用该 HTML**；登录信息含 `备注` 字段时，异常明细增加备注列；无异常账号时不发邮件。报告落盘 `{基础文件夹路径}/TY-01/{时间戳}/账号检测结果.html`。步骤码/需求号：`TY-01`；场景包 `scenarios/ty_01/`。

## CRM（platforms/crm）

站点 `http://sd.crm.chinapost.com.cn`。壳用 `OpenBrowserByExtension`。账密来自流程参数「登录信息」（`用户编号` / `用户密码`）；平台地址可留空，包内写死。登录后从页面 `userInfo` 读身份。

帆软内嵌页不点菜单，直接打开：

```text
{BASE}/WebReport_SD/ReportServer?fine_username=…&crmStaffCode=…&staffName=…&operatorCode=…&orgLevel=…&serviceCode=…&orgId=…&exportFlag=0&reportlet=…[&op=view]
```

业务条件（统计月份等）不进 URL，开页后在帆软参数面板填写。CRM 自己的 Vue 页用 `open_page('/retention/...')`，通常没有 query。

```python
from sudi_rpa.platforms.crm import login_from_params, open_report, open_page

# params 即壳传入的流程参数，含「登录信息」
session = login_from_params(params)
open_report("ps/jd_fbis/202212_yx/002_….cpt", session["identity"])
open_page("/retention/customerAlertRiseRule/alertBriefReport")
```

注销走包内通用入口 `sudi_rpa.logout`，壳不写 CRM 点选步骤。已接入场景：`gn_93`、`gn_94`、`gn_96`（GN-96-1）、`sc_21`（市场部两法通报取数：`SC-21-月报`、`SC-21-周报`、`SC-21-周报-月度`）。

## 版本

包根 ``VERSION`` 为唯一版本源，可读 ``sudi_rpa.__version__``。同步到前置机后改该文件即可核对。

单测：`python3 -m unittest discover -s toolkit/tests -t toolkit`（在 `sudi_rpa` 目录下）。
