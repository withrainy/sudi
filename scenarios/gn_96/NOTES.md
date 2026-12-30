# GN-96 国内业务客户变动情况监控（GN96-1 / GN96-2）

* **GN96-1**（入口 `intranet`，步骤码 `GN-96-1`）：需求 3.1「CRM 客户明细表下载」，见下文；
* **GN96-2**（入口 `margin`，步骤码 `GN-96-2`）：需求 3.2「边际贡献客户明细报表」，见文末。

需求 4.1 的「异常邮件预警」按业务要求忽略；下载完成后**只发送提醒邮件，不附带文件**。

## 报表与文件（每个报告月 24 张）

| 报表 | 入口 | 当月 6 张 | 去年同期 6 张 |
|------|------|-----------|----------------|
| 寄递业务协议客户交寄情况表 | `15_ST_CNPS_AGREE_CUST_CONSIGN_INFO_YYYYMM_2.cpt`（明细，viewlet） | `寄递业务协议客户交寄情况表_{快包\|特快\|特快专递汇总\|标准快递\|电商标快\|即日专递}_YYYYMM.xlsx` | 同上，`YYYYMM` 为报告年 −1 |
| 客户收入趋势分析（月） | `10_ST_CNPS_CUST_INCOME_TREND_DTL_ANALY_YYYYMM_1.cpt` | `客户收入趋势分析表_{同上 6 类}_YYYYMM.xlsx` | 同上，`YYYYMM` 为报告年 −1 |

报告月默认上一自然月；手工「数据日期」必须是报告月 1 号。

## 查询口径（来自录制 `parameters_d`）

* 协议客户交寄明细：`TOTAL_TYPE_1=0`（按区划）、`TOTAL_LEVEL_1=4`（网点）、
  `STATISTICAL_UNIT_1=0`（个）、`TOP_1=1000000`；统计/对比月份使用
  `STATIS_START_MON_1` / `STATIS_CON_START_MON_1`。
* 客户收入趋势：`TOTAL_LEVEL_1=1`（省）、`STATISTICAL_UNIT_1=1`（万）、
  `STATISTICAL_UNIT_2=0`（个）、`CUST_LEVEL_1=1`（法定客户）、
  `STOCK_INCREASE_1=2`（全部）；统计月份使用 `STATIS_START_DATE_1` 等。
* 快包 `SPEC_TYPE_ID_1=02`（产品层级为空）；特快 `01`（产品层级为空）；
  特快专递汇总 / 标准快递 / 电商标快 / 即日专递 在 `01` 基础上产品四级分别为
  `CP070101-P` / `CP070103` / `CP070104` / `CP070105`（一~三级 `CP`、`CP07-P`、`CP0701-P`）。
* 去年同期表：统计/对比月份整体再向前一年（例：报告月 2026-11 →
  当月表统计 2026-11/对比 2025-11；同比表统计 2025-11/对比 2024-11）。

## 登录身份参数

登录 CRM 后从 `sessionStorage.USER_INFO` 读取并同时写入大写/小写两套 URL 键：

| USER_INFO | URL 参数 |
|-----------|----------|
| `username` | `STAFFNAME` / `staffName` |
| `staffCode`（或 `code`） | `OPERATORCODE` / `operatorCode` |
| `orgLevel` | `ORGLEVEL` / `orgLevel` |
| `serviceCode` | `SERVICECODE` / `serviceCode` |
| `crmStaffCode` | `CRMSTAFFCODE` / `crmStaffCode` |
| `orgId` | `ORGID` / `orgId` |

## 落盘与邮件

相对「基础文件夹路径」按需求落盘：

* `RPA/CRM客户明细表/寄递业务协议客户交寄情况表/{YYYY-MM}/`
* `RPA/CRM客户明细表/客户收入趋势分析表下载/{YYYY-MM}/`

`{YYYY-MM}` 为报告月（如 2026-11；当月表和去年同期表都放在该报告月子目录内）。
按报告月隔离的 `.state/YYYYMM/` 存放 `downloaded/processed/ready.flag` 与发信记录。
24 张表全部校验通过才写 `ready.flag`；手工指定报告月会清掉该月 24 张表后重做。
邮件主题 `【CRM客户明细表下载 YYYY年M月】`，正文列明两个本地目录与文件清单，
`file_list` 恒为空。

## 实现选择

录制中的流程是「主表查询 → 点击合计行客户数链接 → 明细表」；由于明细 viewlet 可由
其录制 URL 直接带查询参数打开（与 GN-94 明细直开一致），导出时直接打开明细
viewlet，避免依赖帆软动态链接 DOM。`agree_main_query_params` / `build_agree_main_url`
仍按录制保留主表查询口径，供后续需要真实点击联调时使用。

单表失败重试 3 次（需求 4.1）；失败只返回失败 outcome / 日志，不发异常预警邮件。
查询等待超时（查询按钮就绪 / 查询结果就绪）为 300 秒（5 分钟）；
导出文件等待超时为 600 秒。

报表就绪校验读取参数控件真实显示值：`SPEC_TYPE_ID_1` 只显示「专业」（快包/特快），
产品口径（特快专递汇总/标准快递/电商标快/即日专递）显示在
`FBIS_PRD_4TH_CATE_ID_1`，不能用产品名去比对 `SPEC_TYPE_ID_1`。

---

# GN96-2 边际贡献客户明细报表（寄递资费管理平台 · 离线下载）

## 入口与平台

`STEP_CODES["GN-96-2"] = "margin"`，`BROWSER_HOME_PAGES["margin"]` 为寄递资费登录页
`https://10.4.233.215:9001/login`（登录代码复用 `platforms/ems_postage`）。
登录后进入客户损益服务 portal「边际贡献查询」，再走
`POST /ems-postage-app/menu/addPostageRecord/119` 取得「经营分析-客户明细报表-普通查询」
（rptweb 报表页隐藏域 `rptId=643`）。

## 12 张表（当月 6 张 + 去年同期 6 张）

| 需求表号 | 文件名（`YYYYMM`=202611 / 202511） | 产品编码 `hid_productCode` |
|----------|--------------------------------------|-----------------------------|
| 1 / 6 | `边际贡献客户明细报表_单项业务_国内特快专递_YYYYMM.xlsx` | `'51'` |
| 2 / 7 | `边际贡献客户明细报表_单项业务_快递包裹_YYYYMM.xlsx` | `'58'` |
| 3 / 8 | `边际贡献客户明细报表_单项业务_国内即日专递_YYYYMM.xlsx` | `'62'` |
| 4 / 9 | `边际贡献客户明细报表_单项业务_国内标准快递_YYYYMM.xlsx` | `'63'` |
| 5 / 10 | `边际贡献客户明细报表_单项业务_国内电商标快_YYYYMM.xlsx` | `'64'` |
| 11 / 12 | `边际贡献客户明细报表_合并汇总_YYYYMM.xlsx` | `'51','62','63','64'`（不含快递包裹） |

* 机构固定为「中国」（`hid_clctOrgCode='100000'`），时间字段 `monthCode_start/end` 形如 `2026-11`；
  去年同期整体年份 −1（2025-11）。
* 触发离线下载的 44 个表单字段取自录制 `offLineDownLoad`：
  `hid_productCode`/`productCodeId`、`aliasRptName`、`rptId`（运行时页面隐藏域）/
  `userId`（portal 返回）/`itemCode`，其余固定字段与 `rptIdx`/`rptDim` 与录制一致。

## 离线下载任务规则

1. 触发时把 `aliasRptName` 指定为需求文件名去掉 `.xlsx` 的部分；平台实际任务名为
   `{aliasRptName}_{userId}_{时间戳}.xlsx`。
2. **每次任务执行先查离线下载列表**（`10.3.51.208:8002/pcsChild/task/list`，表单
   `sqlCurrentPage` + `fileName=<alias>`），按 alias 过滤文件名：
   * 存在 `已下载` 且有 `sid` → 点击下载等价
     `GET /pcsChild/task/download?sid=...`，落盘为需求文件名；
   * 存在 `下载中` 等非失败任务 → 轮询等待，不重复触发；
   * 没有任务或仅 `下载失败` → 回到报表页 POST `offLineDownLoad` 重新触发；触发后再轮询。
3. 单表（触发/下载）异常重试 3 次；状态轮询间隔 5 秒，总等待超时 3600 秒；
   下载大文件请求超时 900 秒。
4. 下载后用 openpyxl 只读校验：`数据1`+`参数` 两个 sheet；`参数`页
   机构=中国、产品种类=对应产品（合并汇总为逗号拼接）、起止时间=`YYYYMM`；
   `数据1` 关键表头含 客户名称/客户代码/业务收入(不含税)/边际贡献额。

## 落盘与邮件

* 路径：`{基础文件夹路径}/RPA/CRM客户明细表/边际贡献客户明细报表/{YYYY-MM}/<文件名>.xlsx`
  （`{YYYY-MM}` 为报告月，如 2026-11；当月与去年同期 12 张表都放在该报告月子目录内）
* 该目录下 `.state/YYYYMM/` 存 `downloaded/processed/ready.flag` 与发信记录；
* 邮件主题 `【边际贡献客户明细报表 YYYY年M月】`，正文列出路径与 12 个文件清单，
  **不附带附件**（`file_list=[]`）。
