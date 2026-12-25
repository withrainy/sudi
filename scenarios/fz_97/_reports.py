# -*- coding: utf-8 -*-
"""FZ-97 的 12 张原始表定义（来自录制 HAR / 页面 HTML）。

报表与页面参数（``getWidgetByName``）的对应关系：

- 投诉量率（表1、表7）  -> ``report_mail_duty_comp_prov.cpt``  “客户投诉情况表”
- 投诉分类（表2）        -> ``report_duty_cause_points_classify.cpt`` “客户投诉分类表”
- 投诉环节（表3、表8）  -> ``report_duty_leg_prov.cpt`` “投诉环节细分表”
- 机构前十（表4-6、9-12）-> ``report_duty_dept_rank.cpt`` “生产机构排名表”

查询条件录制值：

- ``BEGIN_DATE`` / ``END_DATE`` = 窗口起止（YYYY-MM-DD）
- ``TICKET_FROM`` = ``out_complain``（外部投诉渠道）
- ``TICKET_FROM1`` = 外部渠道编码串（录制里各报表顺序不同，集合相同）
- ``APPEAL_TYPE`` = ``all``（全部） / ``timelimit``（时限类）
- ``DIMENSION_FIRST`` = ``1``（基础产品）
- ``DIMENSION_SECOND`` = ``9``（特快专递），仅第二组
- ``DUTY_LINK`` = ``CL_1`` 分拣环节 / ``LS_1`` 收寄环节 / ``TD_1`` 投递环节 /
  ``YS_1`` 运输环节
- 其余（工单类型、投诉原因、RANK_* 等）保持默认

注意：分拣环节 → “处理机构前十”（表4/表9），收寄 → 表5/10，投递 → 表6/11，
运输 → 表12。已用随需求样例的 表4-6、表9-12 机构类型（处理中心/揽投部）核对。
"""
from __future__ import annotations

from dataclasses import dataclass

from sudi_rpa.scenarios.fz_97._const import REPORT_EXT
from sudi_rpa.scenarios.fz_97._dates import period_tag

# ---------------------------------------------------------------------------
# reportlet
# ---------------------------------------------------------------------------
REPORTLET_COMPLAINT = "dutyreport/report_mail_duty_complain/report_mail_duty_comp_prov.cpt"
REPORTLET_CLASSIFY = "dutyreport/report_duty_cause_point/report_duty_cause_points_classify.cpt"
REPORTLET_LEG = "dutyreport/report_duty_judge_analysis/report_duty_leg_prov.cpt"
REPORTLET_RANK = "dutyreport/report_duty_judge_analysis/report_duty_dept_rank.cpt"

SHEET_COMPLAINT = "客户投诉情况表"
SHEET_CLASSIFY = "客户投诉分类表"
SHEET_LEG = "投诉环节细分表"
SHEET_RANK = "生产机构排名表"

# ---------------------------------------------------------------------------
# 查询控件取值（录制）
# ---------------------------------------------------------------------------
TICKET_FROM_EXTERNAL = "out_complain"
APPEAL_TYPE_ALL = "all"
APPEAL_TYPE_TIMELIMIT = "timelimit"
DIMENSION_FIRST_BASE_PRODUCT = "1"
DIMENSION_SECOND_EXPRESS = "9"

# 投诉环节（DUTY_LINK）与名称
DUTY_LINK_CODES: dict[str, str] = {
    "分拣环节": "CL_1",
    "收寄环节": "LS_1",
    "投递环节": "TD_1",
    "运输环节": "YS_1",
}

# 外部投诉渠道隐藏域 TICKET_FROM1：录制中每个报表的拼接顺序略有不同，集合一致。
# 原样记录，提交时与实际录制一致。
TICKET_FROM1_COMP = "'18','53','50','16','54','51','21','42','17','46','60'"
TICKET_FROM1_CLASSIFY = "'46','18','53','16','54','21','42','17','50','51','60'"
TICKET_FROM1_LEG = "'21','42','17','46','60','16','54','18','53','50','51'"
TICKET_FROM1_RANK_ALL = "'16','54','21','42','17','51','60','18','53','46','50'"
TICKET_FROM1_RANK_TIMELIMIT = "'51','16','54','21','42','17','18','53','46','50','60'"


@dataclass(frozen=True)
class ReportSpec:
    """一张原始导出表的查询条件与需求文件命名。"""

    key: str  # 需求书表号 "1".."12"
    title: str  # 需求里的文件名前缀（投诉量率 / 特快时限投诉量率 …）
    group: int  # 1=邮件一（常规），2=邮件二（时限）
    reportlet: str
    sheet_title: str  # 导出文件内标题，用于下载内容校验
    appeal_type: str  # all / timelimit
    dimension_second: str = ""  # "9" = 特快专递；空 = 不限制
    duty_link: str = ""  # CL_1 / LS_1 / TD_1 / YS_1；空 = 不限制
    ticket_from1: str = ""

    @property
    def report_name(self) -> str:
        """reportlet 文件名（不带 .cpt），页面 title 也是它。"""
        name = self.reportlet.rsplit("/", 1)[-1]
        return name[:-4] if name.endswith(".cpt") else name


def _spec(
    key: str,
    title: str,
    group: int,
    reportlet: str,
    sheet_title: str,
    *,
    appeal_type: str,
    dimension_second: str = "",
    duty_link: str = "",
    ticket_from1: str,
) -> ReportSpec:
    return ReportSpec(
        key=key,
        title=title,
        group=group,
        reportlet=reportlet,
        sheet_title=sheet_title,
        appeal_type=appeal_type,
        dimension_second=dimension_second,
        duty_link=duty_link,
        ticket_from1=ticket_from1,
    )


# ---------------------------------------------------------------------------
# 12 张表（顺序即需求表1..表12）
# ---------------------------------------------------------------------------
REPORTS: tuple[ReportSpec, ...] = (
    _spec(
        "1", "投诉量率", 1, REPORTLET_COMPLAINT, SHEET_COMPLAINT,
        appeal_type=APPEAL_TYPE_ALL, ticket_from1=TICKET_FROM1_COMP,
    ),
    _spec(
        "2", "投诉分类", 1, REPORTLET_CLASSIFY, SHEET_CLASSIFY,
        appeal_type=APPEAL_TYPE_ALL, ticket_from1=TICKET_FROM1_CLASSIFY,
    ),
    _spec(
        "3", "投诉环节", 1, REPORTLET_LEG, SHEET_LEG,
        appeal_type=APPEAL_TYPE_ALL, ticket_from1=TICKET_FROM1_LEG,
    ),
    _spec(
        "4", "处理机构前十", 1, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_ALL,
        duty_link=DUTY_LINK_CODES["分拣环节"],
        ticket_from1=TICKET_FROM1_RANK_ALL,
    ),
    _spec(
        "5", "收寄机构前十", 1, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_ALL,
        duty_link=DUTY_LINK_CODES["收寄环节"],
        ticket_from1=TICKET_FROM1_RANK_ALL,
    ),
    _spec(
        "6", "投递机构前十", 1, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_ALL,
        duty_link=DUTY_LINK_CODES["投递环节"],
        ticket_from1=TICKET_FROM1_RANK_ALL,
    ),
    _spec(
        "7", "特快时限投诉量率", 2, REPORTLET_COMPLAINT, SHEET_COMPLAINT,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        ticket_from1=TICKET_FROM1_COMP,
    ),
    _spec(
        "8", "特快时限投诉环节", 2, REPORTLET_LEG, SHEET_LEG,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        ticket_from1=TICKET_FROM1_LEG,
    ),
    _spec(
        "9", "特快时限处理机构前十", 2, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        duty_link=DUTY_LINK_CODES["分拣环节"],
        ticket_from1=TICKET_FROM1_RANK_TIMELIMIT,
    ),
    _spec(
        "10", "特快时限收寄机构前十", 2, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        duty_link=DUTY_LINK_CODES["收寄环节"],
        ticket_from1=TICKET_FROM1_RANK_TIMELIMIT,
    ),
    _spec(
        "11", "特快时限投递机构前十", 2, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        duty_link=DUTY_LINK_CODES["投递环节"],
        ticket_from1=TICKET_FROM1_RANK_TIMELIMIT,
    ),
    _spec(
        "12", "特快时限运输机构前十", 2, REPORTLET_RANK, SHEET_RANK,
        appeal_type=APPEAL_TYPE_TIMELIMIT,
        dimension_second=DIMENSION_SECOND_EXPRESS,
        duty_link=DUTY_LINK_CODES["运输环节"],
        ticket_from1=TICKET_FROM1_RANK_TIMELIMIT,
    ),
)

REPORTS_BY_KEY: dict[str, ReportSpec] = {spec.key: spec for spec in REPORTS}

# 分组：邮件一 / 邮件二
GROUP1_KEYS: tuple[str, ...] = ("1", "2", "3", "4", "5", "6")
GROUP2_KEYS: tuple[str, ...] = ("7", "8", "9", "10", "11", "12")


@dataclass(frozen=True)
class MailGroup:
    key: str  # "1" / "2"
    subject_prefix: str
    report_keys: tuple[str, ...]

    @property
    def report_specs(self) -> tuple[ReportSpec, ...]:
        return tuple(REPORTS_BY_KEY[k] for k in self.report_keys)


MAIL_GROUPS: tuple[MailGroup, ...] = (
    MailGroup("1", "服务质量部每周RPA取数", GROUP1_KEYS),
    MailGroup("2", "服务质量部每周RPA取数（时限）", GROUP2_KEYS),
)
MAIL_GROUPS_BY_KEY: dict[str, MailGroup] = {g.key: g for g in MAIL_GROUPS}


# ---------------------------------------------------------------------------
# 命名
# ---------------------------------------------------------------------------
def report_filename(spec: ReportSpec | str, start: str, end: str, *, ext: str = REPORT_EXT) -> str:
    """需求文件名：``{title}{YYYYMMDD-MMDD}{ext}``。"""
    s = REPORTS_BY_KEY[spec] if isinstance(spec, str) else spec
    return "%s%s%s" % (s.title, period_tag(start, end), ext)


def report_filename_candidates(spec: ReportSpec | str, start: str, end: str) -> tuple[str, ...]:
    """按优先级列出现有文件可能的文件名（.xls 为需求指定，.xlsx 兼容手工放入）。"""
    from sudi_rpa.scenarios.fz_97._const import REPORT_EXT_ACCEPT

    return tuple(report_filename(spec, start, end, ext=ext) for ext in REPORT_EXT_ACCEPT)


def mail_subject(group: MailGroup | str, start: str, end: str) -> str:
    """需求邮件主题（保留原文 “取数- ” 与 “（时限）- ” 的空格）。"""
    g = MAIL_GROUPS_BY_KEY[group] if isinstance(group, str) else group
    return "%s- %s" % (g.subject_prefix, period_tag(start, end))


def mail_attachment_names(group: MailGroup | str, start: str, end: str) -> tuple[str, ...]:
    g = MAIL_GROUPS_BY_KEY[group] if isinstance(group, str) else group
    return tuple(report_filename(s, start, end) for s in g.report_specs)
