# GN-96（GN96-1）CRM 客户明细表下载

本期只实现需求 3.1「CRM 客户明细表下载」；GN96-2 的「边际贡献客户明细报表」不在本期。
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

* `RPA/CRM客户明细表/寄递业务协议客户交寄情况表/`
* `RPA/CRM客户明细表/客户收入趋势分析表下载/`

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
