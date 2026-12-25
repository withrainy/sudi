# GN-100 量收日报实现注意点与踩坑记录

> 适用场景：新一代寄递平台 + 两跳门户 + FineReport 日/月报表取数 + 结果表月度累计填写。
> 记录时间：2026-12；对应需求：`8476-GN100`《量收日报》。

## 1. 页面进入：必须两跳，不能直接跳最终报表 URL

1. 先登录新一代寄递平台（`https://10.4.188.1`，机构代码 `00003500`）。
2. **第一跳**：在新一代门户 `https://10.4.188.1/portal/a` 上：
   - 先点击 `//*[@title="业务量收报表"]` 才能触发接口；
   - 触发 `buildThirdSystemAccessUrl` 请求，从其响应 JSON 中取 `accessUrl`。
   - 若菜单折叠，兼容点击「更多」后再点击标题元素 / 「寄递业务量收报表」。
3. **第二跳**：打开第一跳返回的 `accessUrl`（`http://10.5.136.19//?...jdptOrgCode=00003500...`），进入量收分析门户。
4. 门户最终会以隐藏表单 POST 打开 `10.2.99.234:8800` 报表页，表单参数：
   - `viewlet=ycyt_ls/ls_ywfx_base_analysis_day.cpt`
   - `user_code=<门户 sessionStorage/localStorage 中的 userCode，取不到则回退登录用户编号>`
5. 最终报表地址来自 `url.txt`：
   `http://10.2.99.234:8800/webroot/decision/view/report`
   跳转最终报表页时仍要携带 `viewlet` 与 `user_code`，不要只跳裸地址。
6. 第二跳可能自动打开新窗口；若当前浏览器句柄仍在门户页，则在门户页读取 `userCode` 后自行用表单 POST 打开报表页，避免依赖新窗口切换。

## 2. 参数面板与查询

- 参数名与录制值：
  - `_START_DAY`、`_END_DAY`：查询日（默认数据日为运行日前一天）。
  - `_DISPLAY=区划`、`_DISTRICT=100000`（全国）。
  - `_DISTRICT_LVL=prov`、`_DISTRICT_LVL_NAME=省`。
  - `_DYNAMIC_INDEX=1,2`（业务量、业务收入）、`_UNIT=1`、`_TARGET_PERIOD=day`。
  - 产品分类代码：
    - 特快专递汇总/标准快递/电商标快/即日专递：`CP070101-P, CP070103, CP070104, CP070105`
    - 快递包裹：`CP070102`
- **关键坑**：修改 `_DISTRICT` 后，`_DISTRICT_LVL` 的选项会异步刷新。必须：
  1. 先设置其他条件（包括 `_DISTRICT`）；
  2. 等待约 0.5 秒；
  3. 再显式选择 `_DISTRICT_LVL=prov`（省）并校验 `getValue()` 生效；
  4. 最后点击查询按钮。
  若顺序反了，`省` 会被依赖刷新重置为空，查询无法正常执行。
- 查询完成判断：拦截 `op=page_content` 响应，而不是固定 sleep。
- 异常按业务要求忽略「异常邮件预警」，失败只通过 outcome 返回，不额外发预警邮件。

## 3. 下载 Excel

- 按录制导出顺序：
  1. `GET /webroot/decision/view/report?op=export&cmd=check_register`
  2. `POST /webroot/decision/export/check/font`，body `format=excel`
  3. `POST /webroot/decision/view/report`，body `op=export&cmd=export_polling&type=excel&data=<时间戳>`
  4. `POST /webroot/decision/view/report`，body `op=export&sessionID=...&format=excel&extype=simple`
- 请求头需带 `sessionID`（从 `FR.SessionMgr` / `Report.SessionMgr` / `contentPane` 获取）。
- 导出响应必须是 ZIP 魔数 `PK\x03\x04`，否则视为失败。
- 单表导出失败重试三次，并在落盘后立即校验数据期间、产品分类、全国/省份行。
- 原始文件命名固定为：
  - `原始数据1.xlsx`（特快业务）
  - `原始数据2.xlsx`（快包业务）

## 4. 读取导出 Excel

- 导出的 xlsx 表结构：
  - 第 1 行：报表标题；
  - 第 2 行：`统计期间：yyyy-MM-dd至yyyy-MM-dd`；
  - 第 3 行：`省 / 当期`；
  - 第 4 行：产品分组，含 `产品选项汇总` 及对应产品分类；
  - 第 5 行：`业务量（万件）`、`业务收入（万元）`；
  - 第 6 行起：`合计` + 31 省数据；
  - 末尾：查询条件说明行。
- **关键坑**：FineReport 导出的 sheet 维度信息可能不完整，`openpyxl` 若使用 `read_only=True` 只能读到第一行。必须用 `load_workbook(path, data_only=True)` 正常模式读取。
- 只取当前期 `产品选项汇总` 列组的「业务量（万件）」「业务收入（万元）」。
- 数据标准化：
  - 行标签 `合计`/`全国合计`/`全国` 统一映射为 `全国`；
  - 省份去掉 `省/市/自治区/特别行政区` 后缀，与结果表表头按简称匹配；
  - 统计期间和产品分类必须与目标数据日/数据集一致，否则直接报错重试。

## 5. 结果表模板与月度累计

- 随包模板：
  - `templates/template_1_top8.xlsx`
  - `templates/template_2_top6.xlsx`
- **坑**：文件名仍叫 `TOP8省`，但特快模板实际配置了 10 个省份列（全国 + 广东/江苏/浙江/河南/山东/四川/安徽/湖南/湖北/福建），必须按表头动态定位省份列，不能按文件名想当然。
- 结果文件日期口径：
  - 数据日 = 运行日 − 1；
  - 结果文件名日期 = 运行日（数据日 + 1），格式 `mm月DD日`；
  - 结果表内部标题 `C4` 日期 = 数据日。
- 月度累计底表查找逻辑：
  - 扫描 `{基础路径}/GN-100/` 下 `yyyy-MM-dd` 数据日目录；
  - 只取同年月、早于当前数据日的目录；
  - 检查该日结果文件是否存在、非空且为有效 zip；
  - 取最近一天的结果表作为底表；没有则使用随包空白模板。
  - 跨月不继承，重新从模板开始。
- 底表处理：
  - 更新标题日期、月份表头；
  - 按目标月份重写 `B` 列日期序列、`C` 列 `N日`、`D` 列星期；
  - 清除当月不存在的日期行（如 2 月 29/30/31 日）；
  - 按第 6 行省名 + 第 7 行「量/价」定位列；
  - 写入量、价并保存到当前数据日目录。
- 数值口径：
  - 量：业务量取整数部分（截断小数）；
  - 价：`业务收入（万元）/ 业务量（万件）`，四舍五入保留两位小数。
- 星期着色：仅结果文件1（特快表）按目标月份真实星期判断，星期六、星期日行整行（B 列至最后一列数据列）填充淡灰色 `FFD9D9D9`；结果文件2（快包表）所有日期行不填充。其它日期行清空填充；切换月份时必须重算，不能沿用模板里的旧周末填充。
- 隐藏的汇总/验证行不参与填写，只写对应日期行；openpyxl 重存模板可能丢失模板里的绘图/文本框，但数据、样式、合并单元格、隐藏行保留。

## 6. 幂等、补数与手工重跑

- 默认数据日 = 昨日；`BACKFILL_LOOKBACK_DAYS = 10`。
- 无历史就绪目录时只跑当前数据日；有历史时在近 10 日窗口内补缺。
- 幂等标记：`ready.flag`、`processed.flag`、`downloaded.flag`。
- 手工指定 `数据日期` 时清空当天的原始 Excel、结果表、标记和 `.mail_sent`，强制重做并重发。
- 发送前检查原始 Excel 是否完整；发信失败保留文件，下次可补发。

## 7. 相关文件

- 场景入口：`scenarios/gn_100/__init__.py`
- 常量/筛选条件：`_const.py`
- 参数配置：`_config.py`
- 日期规划与文件命名/历史底表查找：`_disk.py`
- 页面两跳、参数、查询、导出：`_page.py`
- Excel 读取与结果表填写：`_report.py`
- 流程 handler 与邮件：`_handler.py`
- 流程编排：`_intranet.py`
- 单元测试：`tests/test_gn_100.py`

## 8. 外网邮箱 → 飞书摆渡

- 壳应用：`外网邮箱内容发送飞书`，走 `extranet_pipeline.run_mailbox_extranet`。
- 内网发信主题必须符合摆渡主题格式：
  `[GN-100][量收日报][<数据日>~<数据日>][FEISHU]`
  由 `contracts.ferry_subject` 生成，外网管线按主题中的 `GN-100` 路由。
- 邮件正文使用 `contracts.build_ferry_body` 写入 `[FERRY_META]`（含 `DEMAND_CODE/MODULE/PERIOD`）。
- 场景导出：
  - `ferry_feishu(...)`：从外网邮件附件中取结果表，发送到飞书群；
  - `FERRY_KEY = "GN100量收日报RPA"`：对应 `{配置路径}/feishu_config.json` 顶层键；
  - `FERRY_MAIL_EARLIEST = "2026-12-21"`：外网扫描邮件的最早日期。
- `feishu_config.json` 需要存在同键配置（`app_id`、`app_secret`、`chat_id`、`群聊名`），否则该场景不会被启用。
- 外网收到邮件后：先把结果 Excel 的数据区域转成 PNG，再发送正文文本（若有）并逐个发送 PNG 图片到飞书群。
- 飞书发图片必须走图片消息接口，不能用文件接口：`FeishuIM.upload_image()`（`/im/v1/images`，`image_type=message`）+ `send_image()`（`msg_type=image`）；用 `send_file()` 会显示成文件卡片而不是聊天内直接查看的图片。
- 无附件或附件文件不存在会直接报错，不静默跳过。

## 9. 外网结果表数据区域转 PNG（已实现）

- 参考脚本：`TextToPng_NoRemark.py`（WPS COM 复制区域到剪贴板 CF_DIB → Pillow 保存 PNG）。
- 实现位置：`scenarios/gn_100/_image.py` 的 `xlsx_data_area_to_png()`。
- 数据区域按结果表标题合并范围动态确定：
  - 特快表：`C4:V38`
  - 快包表：`C4:Q38`
  （不含隐藏的 B 列日期序列、隐藏的 W:Z 列和右侧 AB 列注意事项。）
- COM 程序 ID 依次尝试：`ket.Application`、`KET.Application`、`Excel.Application`、`et.Application`、`ET.Application`。
- 转换后 PNG 与结果 xlsx 同目录、同名 `.png`；外网 `ferry_feishu` 发送的是 PNG 图片，原始 xlsx 在返回值 `source_files` 中保留。
- 依赖：Windows + WPS/Excel COM（`win32com`/`pythoncom`）+ 剪贴板（`win32clipboard`）+ Pillow；缺依赖或剪贴板无图会明确报错，不静默跳过。
