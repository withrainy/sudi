# sudi_rpa — 协作规范

> 本仓库是**前置机业务包**真源。任何 AI / 协作者改本包前先读完并遵守。  
> 约定只维护在本文件（不要放到仅某一 IDE 的 rules 目录）。

---

## 1. 项目定位

- `sudi_rpa`：场景逻辑、登录、邮箱/飞书 toolkit、`runner` / `result`。
- **不包含**：各需求过程资料目录、设计器壳工作副本、本机需求管理工具。
- 版本：根目录 `VERSION` → `sudi_rpa.__version__`（`begin_run` 会打印）。不要引入 `pyproject.toml`。

---

## 2. 编号双轨（必守）

| 用途 | 形式 | 例 |
|------|------|-----|
| 资料目录 / 登记册 | `{序号}-{部门简码}` | `84-FZ`、`22-GJ` |
| 代码 `DEMAND` / 步骤码 / 落盘需求号 | `{部门简码}-{序号}` | `FZ-84`、`GJ-22` |

部门简码：GJ 国际、FZ 服质、CW 财务、HB 华北、YH 邮航、WL 物流、GN 国内、YG 运营、RL 人力、SC 市场。  
勿混用；旧邮件主题 `84-FZ` 仅兼容读取。

---

## 3. 目录

```
sudi_rpa/
├── AGENTS.md          # 本文件
├── VERSION / README.md
├── runner.py / result.py / flow_params.py / …
├── platforms/         # 按系统：quality_platform / xinyidai / crm …
├── toolkit/           # 邮箱/飞书等
└── scenarios/<slug>/  # 场景包（包名勿 _ 开头）
    ├── __init__.py      # 导出 DEMAND、STEP_CODES、ENTRY_RUNNERS 等
    ├── _const.py / _config.py / _disk.py / _intranet.py …
    └── templates/       # 随包同步
```

---

## 4. 分层

| 层级 | 职责 |
|------|------|
| **本包** | 业务规则、取数/制表/邮件、登录、补数与幂等 |
| **壳应用**（仓外设计器） | 薄壳：流程参数 → `plan_step` / `execute_step`；**不写业务** |
| **需求资料目录**（仓外） | 规格、样例、录制；不进本仓 |

登录信息键（壳 → `flow_params.login_info`）：`平台地址`、`用户编号`、`用户密码`。地址写死在包内时可留空「平台地址」。系统扩展键（如新一代 `机构代码`）另加，勿改账密键名。

---

## 5. 新开场景

1. `scenarios/<slug>/`，导出 `DEMAND`、`STEP_CODES`、`ENTRY_RUNNERS`。  
   - 一步可用 `GJ-8`；多入口可用 `GN-34-日报` / `GN-34-月报`。  
2. **推荐** `plan_work_items(entry, params) -> list`（空 = 近窗已齐）。  
3. `NEEDS_BROWSER_ENTRIES`；新一代 / CRM 壳 `OpenBrowserByExtension`；服质壳 `OpenBrowser`。  
4. 调度：`runner` 自动发现带 `DEMAND`+`STEP_CODES` 的包。外网邮箱**不写步骤码**，走 `extranet_pipeline` + `ferry_registry`。  
5. 外网飞书：场景自管并注册 `ferry_feishu` + `FERRY_KEY` + `FERRY_MAIL_EARLIEST`；管线按主题 DEMAND 路由；凭据在壳「配置路径」/`feishu_config.json`。外网 IMAP → `extranet_const`；日志 → `logger`；结果 → `begin_run` / `finish_run`。  
6. 前置机同步**整个包**（含 `VERSION`）；壳发版 ≠ 包已更新。

参考：`scenarios/gj_8/`、`gn_34/`、`fz_84/`。

---

## 6. 壳与场景约定

### 6.1 推荐壳编排

1. 壳解析日期（`DateParamAutoParse`）→ 写回流程参数（`glv`）；**包不 import glv**。  
2. `plan_step` → `continue` / `ok` / `code` / `need_browser` / `browser_url` / `work_items`。  
3. 若需浏览器则打开。  
4. `execute_step` → `outcomes` + **`logged_in`** + **`login_kinds`**；登录失败收成 `login_failed` 并中止后续区间。  
5. **仅当 `logged_in`** 调用通用入口 `logout(execute_step结果)`；具体系统怎么注销由包内按 `login_kinds` 分发，壳不 import 某一平台的 logout。  
6. `summarize` → `stop_success` / `stop_failure`。

兼容：旧服质壳可用 `browser_open_plan` + `run_step`（返回 `list[outcome]`）。

### 6.2 场景

- 对外 `run_*` + `config_for_entry` + `STEP_CODES` + `ENTRY_RUNNERS`；推荐 `plan_work_items`。  
- 合法性、默认业务日、补数、幂等、单步重试在场景内。  
- **日报 / 按数据日**留空时必须自动补数。  
- 统一 `run_guard` / `finish_run` → `list[outcome]`；登录失败 `raise LoginError`（或写一条 outcome 后 break）。

### 6.3 日期含义（错填报错，禁止静默对齐）

| 类型 | 手工 | 留空 |
|------|------|------|
| 按日 | 目标业务日 | 补数；已齐跳过 |
| 按周 | 目标周**起始日**（周一～周日周→周一；周二～周一周→周二） | 当前应跑周起始日 |
| 按月 | 报告月**1 号**（填了即强制重做） | 通常上月 1 号；已齐跳过 |

### 6.4 补数

- `BACKFILL_LOOKBACK_DAYS = 10`；**无历史禁止扫空 10 日**。  
- 无成功证据 → 只跑当次；有历史 → 近窗只补缺口；已齐 → `[]`。  
- 落盘：`{基础路径}/{DEMAND}/{yyyy-MM-dd}/` 或 `{start}_{end}/`；幂等看 `ready.flag` 等。

### 6.5 outcome

`run_step` 恒返回 `list[dict]`。信封：`run_id`、`ok`、`code`、`message`、`demand`、`entry`、`step_code`、时间字段。业务扩展：`start_date`/`end_date`、`biz_key`、`work_dir` 等。

### 6.6 重试

壳不重试；场景可对瞬态失败重试；toolkit 可做 HTTP 退避。

### 6.7 单测

```bash
cd sudi_rpa && python3 -m unittest discover -s toolkit/tests -t toolkit
```

飞书：场景包导出 `ferry_feishu`/`FERRY_KEY`；凭据在壳「配置路径」/`feishu_config.json`。`toolkit` 不读环境变量。

---

## 7. 不要做

- 不要把业务复制进壳的 `python_module`。  
- 不要为外网再造步骤码；不要用「号-部门」作 `DEMAND`。  
- 不要引入 `pyproject.toml`。  
- 用户未要求不要 `git commit`。  
- 不要把需求中间数据、下载、临时文件放进本仓。  
- 不要把本机「需求管理 / 基础数据」工具塞进本仓。

---

## 8. 与仓外工作区

本机可能另有资料根（登记册、`84-FZ/` 等、壳检出）。那些**不是本仓内容**；改包只依赖本目录约定。壳联调、编号查询在仓外完成即可。
