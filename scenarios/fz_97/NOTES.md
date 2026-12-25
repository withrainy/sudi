# FZ-97 服务质量部「每周 RPA 取数」

需求来源：`source_documents/8483-FZ97/需求及模板文件/服务质量部-每周RPA取数需求书.docx`
（用户口述的 `8481-FZ97` 为目录号口误；仓库里实际目录是 `8483-FZ97`）。
登记册目录 `8483-FZ97`，代码 / 步骤码统一 `FZ-97`。

## 调度与日期

- 需求：每周一早上 7 点（由调度器约束）跑 **上一自然周**。按业务最新口径：
  **不指定日期时固定取 `-1w1 ~ -1w7`（上周一 ~ 上周日）**，不按实际执行日滚动
  T-7~T-1。例：执行日落在 2026-12-21（周一）这一周内（12-21~12-27 任意一天）→
  查询 `2026-12-14 ~ 2026-12-20`；周中周四运行也仍是上周一~上周日。
- `calc_window(run_date)`：以当前日期所在周的**本周一**为锚点，取
  `本周一-7天 ~ 本周一-1天` = 上一自然周；周一~周日运行结果相同，返回 ISO 日期。
- 文件/邮件主题日期段 `period_tag(start, end)` = `YYYYMMDD-MMDD`，如
  `20261214-1220`（止日只取月日）。
- `start_date` / `end_date` 都填 = 指定查询窗口（手工，须同时填或同时留空）；
  都留空 = 自动：无历史只跑当次（当前日期所在周的上一自然周）；有历史仅按
  **周一**调度锚点在近 10 日补缺口（锚点日对应上一自然周窗口），周中运行不会产生
  滚动重叠窗口；已齐返回 `[]`。
- 目录：`{基础文件夹路径}/FZ-97/{start}_{end}/`，12 张原始表与
  `.mail_done.json` 同目录平铺。

## 原始表（12 张）与录制的查询条件

录制文件：`source_documents/8483-FZ97/网络录制及下载文件/*.har`、`表*.html`、`表*.xlsx`。
页面为 FineReport（`10.5.166.250:8012`），用登录后 `localStorage.loginInfo` 的
`token` / `userId` 拼 `ReportServer?reportlet=...&...&auth_token=...` 直链打开；
条件用参数面板 `getWidgetByName(...).setValue(...)` 后 `parameterCommit()`；
导出走页面内 `op=export&sessionID=...&format=excel&extype=simple`。

| 表 | 文件名（`{TAG}`=日期段） | reportlet | 组 | 关键条件 |
|----|--------------------------|-----------|----|----------|
| 1 | 投诉量率{TAG}.xls | `dutyreport/report_mail_duty_complain/report_mail_duty_comp_prov.cpt` | 一 | 全部 |
| 2 | 投诉分类{TAG}.xls | `dutyreport/report_duty_cause_point/report_duty_cause_points_classify.cpt` | 一 | 全部 |
| 3 | 投诉环节{TAG}.xls | `dutyreport/report_duty_judge_analysis/report_duty_leg_prov.cpt` | 一 | 全部 |
| 4 | 处理机构前十{TAG}.xls | `dutyreport/report_duty_judge_analysis/report_duty_dept_rank.cpt` | 一 | `DUTY_LINK=CL_1`（分拣环节） |
| 5 | 收寄机构前十{TAG}.xls | 同上 | 一 | `DUTY_LINK=LS_1`（收寄环节） |
| 6 | 投递机构前十{TAG}.xls | 同上 | 一 | `DUTY_LINK=TD_1`（投递环节） |
| 7 | 特快时限投诉量率{TAG}.xls | 同表1 | 二 | `APPEAL_TYPE=timelimit` + `DIMENSION_SECOND=9`（基础产品-特快专递） |
| 8 | 特快时限投诉环节{TAG}.xls | 同表3 | 二 | 时限 + 特快专递 |
| 9 | 特快时限处理机构前十{TAG}.xls | 同表4 | 二 | 时限 + 特快专递 + `CL_1` |
| 10 | 特快时限收寄机构前十{TAG}.xls | 同上 | 二 | 时限 + 特快专递 + `LS_1` |
| 11 | 特快时限投递机构前十{TAG}.xls | 同上 | 二 | 时限 + 特快专递 + `TD_1` |
| 12 | 特快时限运输机构前十{TAG}.xls | 同上 | 二 | 时限 + 特快专递 + `YS_1`（运输环节） |

所有表共同条件（录制 `parameters_d` 实际提交值）：

- `BEGIN_DATE` / `END_DATE` = 窗口起止 `YYYY-MM-DD`；
- `TICKET_FROM` = `out_complain`，`TICKET_FROM1` = 外部投诉渠道编码串
  （11 个固定编码，录制里各报表顺序略有不同，`_reports.py` 原样记录）；
- `DIMENSION_FIRST` = `1`（基础产品）；
- `APPEAL_TYPE` = `all` / `timelimit`；`DIMENSION_SECOND` = `9`（仅第二组）；
- `DUTY_LINK` 见上表（仅机构排名表）；
- 其余控件（工单类型、投诉原因、`RANK_NUM=100` / `RANK_TYPE=desc` /
  `RANK_WEIDU=duty_item_cnt` 等）保持页面默认，不去改。

「分拣环节 → 处理机构前十（表4/表9）」的映射已用样例表确认：表4/9 的机构类型是
「处理中心」，表5/10、6/11 是「揽投部」，表12 是「处理中心」。

文件扩展名：需求书明确写 `.xls`（例如 `投诉量率yyyyMMdd-MMdd.xls`），
但平台实际导出是 OOXML xlsx。实现按**需求文件名**落盘为 `.xls`，内容原样不改；
`validate_report_bytes` 用 xlsx 方式校验，读盘时也兼容手工放入的 `.xlsx` 同名文件。

## 下载实现要点

- **异步查询等待**：录制中大表（机构排名，6 万多行）的 `page_content` 要约 20 秒。
  不能用固定 sleep（FZ-84 旧版 8 秒不够）。`_page.JS_SET_PARAMS` 在调用
  `parameterCommit()` 前给报表窗口的 `fetch` / `XMLHttpRequest` 加计数，只统计
  `op=page_content`、`op=dbcommit`、`parameters_d`、`fr_dialog`、`fr_form`、
  `op=widget` 这类报表请求；Python 轮询到计数归零且静默 1.5 秒后再导出。
  如果环境不支持 patch（`started` 一直为 0），退化为固定等待 35 秒。
- **导出**：页面内 `check_register` → `export/check/font` → `dbcommit`
  → `op=export&format=excel&extype=simple`，与 FZ-84 相同的 FineReport 导出协议。
- **大文件回传**：单张 xlsx 最大约 6MB，base64 约 8MB。槽位里存 base64，
  `JS_POLL_SLOT` 只返回状态/长度，Python 用 `JS_READ_CHUNK` 按 512KB 分块读回，
  避免一次 `execute_script` 返回超大字符串；完成后清空槽位。
- **内容校验**（`validate_report_bytes`）：xlsx 魔数、zip 结构、工作表存在、
  表内标题（客户投诉情况表 / 客户投诉分类表 / 投诉环节细分表 / 生产机构排名表）
  以及开始/结束日期与查询窗口一致；通过后 `.part` → `os.replace` 原子落盘。
  已存在非空结果文件直接跳过（断点续跑友好）。
- **重试**：`DOWNLOAD_RETRY_TIMES = 3`；每张表独立 try/except，失败不影响其它表，
  每次重试重新打开/设置条件；最终把失败表号收集到 `errors`。全部 12 张都成功
  才 `ok=True` 并进入发信；否则不发送任何邮件（也不发预警邮件）。
- 同 reportlet 的相邻表（4→5→6、9→10→11→12）复用同一报表页，只重设条件；
  切换 reportlet 时重新打开。

## 邮件

两封，收件人来自流程参数「目标邮箱」（壳注入 `_target_emails` 则优先），
发件配置来自「发件邮箱」（或「邮箱」首条映射），走 `toolkit.make_mail_client` 内网直发。

| 组 | 主题 | 附件 |
|----|------|------|
| 1 | `服务质量部每周RPA取数- {YYYYMMDD-MMDD}` | 表1-6 六张 |
| 2 | `服务质量部每周RPA取数（时限）- {YYYYMMDD-MMDD}` | 表7-12 六张 |

主题里的 `- ` 空格按需求书原文保留。正文为空（需求未要求正文）。
每封成功后在区间目录 `.mail_done.json` 的 `groups` 里按组记录（subject / 附件名 /
finished_at）；第二封失败不影响第一封的标记，下次只补发未成功的组。
若 12 张表不齐 / 仍有下载失败，不发任何邮件。

## 异常

按用户明确要求**忽略异常邮件预警**：不实现需求 4.1 的“给业务发预警邮件”。
下载单表失败按需求重试 3 次；仍失败则记日志并返回 `ok=False` 的 outcome
（`code=platform_error`，`errors_json` 记录表号与原因）；发信失败为 `mail_error`。
登录失败 `raise LoginError` 中止后续，由 `runner.execute_step` 收成登录失败 outcome。

## 旧版 sudi_rpa 内核兼容（2026-12-25 注册失败修复）

设计器 / 前置机可能仍是旧版 ``sudi_rpa``：早期包没有 ``sudi_rpa.errors``（也就没有
``LoginError``），服质登录还在 ``sudi_rpa.logins.quality_platform`` 而不是
``sudi_rpa.platforms.quality_platform``。新版 FZ-97 原来在顶层直接 import 这两个
路径，旧内核里会 ``ModuleNotFoundError``，被 runner 记成「加载场景失败: fz_97」，
随后步骤码报「未知步骤代码」。

``scenarios/fz_97/_compat.py`` 做最小兼容：优先用新版 ``errors`` / ``platforms``；
旧版没有时用本地同字段 ``LoginError`` 兜底，服质登录从 ``logins.quality_platform``
取。已用 git 初始提交（旧内核）验证：``import sudi_rpa.scenarios.fz_97`` 成功，
旧 runner 也能注册 `FZ-97 / FZ-97-1 / FZ-97-1-1 / FZ-97-1-2` 并进入场景入口。

同时 ``runner._ensure_registered`` 的两处小改：加载失败日志带异常类型/消息/traceback；
有场景加载失败时不再因 `_SCENARIOS` 非空而永久短路，下一次调用会重试失败模块
（新增场景后同一个设计器进程不重启也能注册）。

## 入口 / 步骤码

- `intranet`：取数 + 两封邮件（默认）；`report`：仅取数；`mail`：仅发信；
  `ferry` 为 `mail` 的兼容别名。
- 步骤码：`FZ-97-1`（intranet）、`FZ-97-1-1`（report）、`FZ-97-1-2`（mail）、
  `FZ-97`（兼容一步 intranet）。
- `plan_work_items` 供 `runner.plan_step`：手工日期返回指定区间；自动按上述补数
  规划返回待跑区间；空 = 近窗已齐。
- 登录成功后在 `login_session.by_login_kind.quality_platform = True`（同一次调度
  与 FZ-84 共用只登一次）。注销由壳按 `login_kinds` 调
  `sudi_rpa.logout` → `quality_platform.logout`：点
  `//div[contains(@class,"avatar-wrapper")]` 展开，再点
  `//span[text()="退出登录"]`（已有实现，本场景未改平台代码）。
- **回主页面再交给壳注销**：`quality_platform.logout()` 的 `already_in_system()`
  先检查当前页 `//ul[@role="menubar"]`；报表直链页面没有菜单/头像，若不处理，
  logout 会直接跳过，影响下次登录。因此 `run_periods` 在用过浏览器登录的
  finally 里调 `_page.restore_quality_home()`：`wc.open(HOME_PAGE)` 并轮询到
  `avatar-wrapper` 与 `menubar` 都出现（只导航、不在场景内注销；同一次
  execute_step 串多个服质场景时仍由壳在所有业务结束后统一 logout）。
- outcome 沿用统一列：`start_date` / `end_date` / `work_dir` / `modules_json`
  （已完成的表号）/ `ferry_status`（sent / skipped / failed） / `ferry_count`
  （发出几封）/ `ferry_subjects_json` / `errors_json`。

## 测试

`scenarios/fz_97/tests/test_fz_97.py`（42 条，不依赖真实浏览器 / SMTP）：

- 日期窗口、文件命名、邮件主题与附件；
- 12 张表的 reportlet / 控件条件与录制一致；
- 补数规划（无历史只跑当次、周一锚点、已齐空跑、手工）；邮件标记增量；
- 用 `FakeWebClient` 按 JS 契约模拟 FineReport 页面：完整跑 12 张导出 → 校验落盘、
  重复运行跳过；单表失败重试 3 次；失败两次第三次成功；
- 用真实录制样例 `表1.xlsx` 校验日期/标题不符会拒绝；
- 发信：完整 12 张 → 两封 6 附件、只补缺失组、单封失败保留标记并只补发、
  下载失败不发任何邮件（无预警）、登录失败传播、共用登录跳过、仅发信入口等。
