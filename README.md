# sudi_rpa

前置机安装的独立 Python 包：基础能力 + 按场景划分的执行入口。

协作/新场景接入见仓库根目录 **`AGENTS.md`**（不依赖某一 IDE）。

## FZ-84（服质平台工单；DEMAND=`FZ-84`）

内网/制表入口会在**首次缺表下载前**调用 `sudi_rpa.logins.quality_platform.login`（流程参数「登录信息」）；壳侧需先 `OpenBrowser`。纯摆渡/外网不登录。步骤码：`FZ-84-1` / `FZ-84-1-1` / `FZ-84-1-2`。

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

外网：`run_mailbox_extranet`（主题 `[FZ-84][模块][区间][FEISHU]`）；壳「服质外网邮箱摆渡飞书」只传邮箱账号/密码。配置见 **`extranet_const`** / **`feishu_const`**。

**落盘**：`{work_dir}/{start}_{end}/` 一层业务区间目录，原始导出与通报表**同目录平铺**（不拆用途子夹）。补数以区间目录名为准。

**自动补数**（`start_date` / `end_date` 均留空时）：扫描 `work_dir` 下 `{start}_{end}` 目录，目录内 A/B 通报表成对则视为完整；近 **10** 日按日滚动 `calc_window` 找缺口并依次制表（`run_intranet` 每段成功后发摆渡）。无完整区间时只跑当次（数组长度 1）；有记录则从「max(最早区间起点, 近 10 日窗)」补到当次，**每缺口一项 outcome**；已齐返回 `[]`。手工指定起止则只跑该区间。

## 新一代寄递（platforms/xinyidai）

登录/同源下载与服质分离（`SERVER_BASE=https://10.4.188.1`）。试点场景 **`GJ-8`**（原 task_id 107）：一步内网下载+制表+直发邮件，步骤码=`GJ-8`，落盘 `{基础路径}/GJ-8/{数据日}/`，模板随包 `scenarios/gj_8/templates/template_GJ-8.xlsx`；数据日默认今日 T−2，自动补数对齐服质（无历史只跑一次，有历史再近 **10** 日补缺）；收件人只来自流程参数「目标邮箱」。

## 版本

包根 ``VERSION`` 为唯一版本源，可读 ``sudi_rpa.__version__``。同步到前置机后改该文件即可核对。

单测：`python3 -m unittest discover -s toolkit/tests -t toolkit`（在 `sudi_rpa` 目录下）。