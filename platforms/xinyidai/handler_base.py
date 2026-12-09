# -*- coding: utf-8 -*-
"""场景 handler 统一基类（多场景统一调度 P1 收敛，方案 §4）。

固化七方法契约与场景无关公共逻辑，新增场景只需子类化本基类并实现业务差异：
- 注册信息（task_id / 频率 / 序号 / 绑定用户名 username / 目标机构 org_code / 收件人 recipients）唯一来源是 registry.py 入口绑定表：
  装配时以构造参数注入实例（入口绑定优先/覆盖类级默认），场景文件是纯业务实现，不声明注册元数据；
- 业务配置常量（default_offset_days / message_keys 等）允许留作场景类级属性；收件人 recipients
  统一由 registry.py 绑定表注入，不在场景代码中配置；
- frequency_hit / resolve_data_date / scene_dir（目录推导）/ mark_ready / is_ready / send_mail
  提供通用实现，download 为抽象钩子（场景下载逻辑差异）；
- process() 统一返回 {'output_path', 'messages'}，并通过 self.process_result 与 send_mail
  显式交接（替代原 ad-hoc 的 _proc_output_path/_proc_messages 实例属性模式）；
  已处理（processed.flag 存在）时返回 {'output_path': None, 'messages': {}}（幂等跳过）。

新增场景模板（注册信息登记在 registry.py 绑定表一行，本文件只写业务钩子与业务配置）：
    class ScenarioN(HandlerBase):
        default_offset_days = 2   # 业务配置：数据日期推导偏移（非注册信息）
        scene_name = '场景中文名称' # 业务配置：邮件标题/正文展示名（不体现需求代码编码）
        message_keys = ()         # 业务配置：邮件正文消息键
        def download(self, data_date=None): ...    # 必实现：增量下载，返回 'success'/'skipped'
        def _generate_report(self, folder, data_date):     # 可选：有报表场景覆写，返回 {'output_path','messages'}
            ...
"""

import datetime
import hashlib
import os
import traceback

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.mail_notify import notify
from sudi_rpa.platforms.xinyidai.download import is_valid_download_file
from sudi_rpa.platforms.xinyidai.status import write_local_status
from sudi_rpa.platforms.xinyidai.runtime import get_root_dir
import datetime as _dt_mod




def _to_date(value):
    if isinstance(value, _dt_mod.datetime):
        return value.date()
    if isinstance(value, _dt_mod.date):
        return value
    text = str(value or "").strip()[:10]
    return _dt_mod.datetime.strptime(text, "%Y-%m-%d").date()


def _frequency_hit(run_date, frequency):
    """简化频次：每日恒 True；其它描述暂恒 True（由调度/定时器约束）。"""
    return True

class HandlerBase:
    """场景 handler 统一契约基类。

    注册信息（task_id / 频率 / 序号 / 绑定用户名 username / 目标机构 org_code / 收件人 recipients）唯一来源是 registry.py 入口绑定表：
    装配时以构造参数注入实例（self.task_id / self.frequency / self.sequence_no / self.username /
    self.recipients），
    入口绑定优先/覆盖类级默认；
    场景类无需也不应声明这几项注册元数据，只需实现 download() 等业务钩子；
    其余方法（frequency_hit / resolve_data_date / process / mark_ready / is_ready / send_mail）
    由基类固化，场景差异经 _generate_report / _mail_attachments / _mail_title / _mail_body 钩子表达。
    """

    # ---- 注册信息（唯一来源=registry.py 入口绑定表；装配时构造参数注入覆盖，类级默认仅兜底）----
    task_id = ''            # 注册键（调度器与 SCENARIOS 的键）；默认空=未装配态
    frequency = '每日'      # 频次描述（每日/每周X/每月N号）；默认仅兜底，实际值由绑定表注入
    sequence_no = 0         # 展示序号（SCENARIOS 值 '序号' 字段，当前无调度消费，保留等价）
    username = ''           # 绑定用户名（授权）：非空=仅流程参数 glv['username'] 精确匹配才执行；空=不限制
    org_code = '00003500'   # 登录后选择的目标机构；注册表未填写时使用默认值
    recipients = None       # 收件人（str/list）；由 registry.py 绑定表注入，空值时 send_mail 明确失败
    # ---- 业务配置默认（非注册信息，场景类可声明/覆写；注册表装配时不注入）----
    default_offset_days = 2 # 默认数据日期推导：运行日期 - N 天（如 107 T−2，R3 待业务确认）
    scene_name = ''         # 场景中文名称（邮件标题/正文展示用，不体现需求代码编码；空=回退 task_id）
    message_keys = ()       # process() 交付 messages 中用于邮件正文的消息键（按序拼接）
    download_required = True  # 是否存在独立下载阶段；纯本地报表场景覆写为 False
    DOWNLOAD_FLAG_NAME = 'downloaded.flag'  # 下载完成标识（与 processed.flag / ready.flag 分离）

    def __init__(self, task_id=None, frequency=None, sequence_no=None, username=None,
                 recipients=None, org_code=None):
        # 注册装配注入：registry.py 绑定表显式登记的值经构造参数注入实例（注册信息唯一来源），
        # 入口绑定优先/覆盖类级默认；未注入（直接实例化/自检等）时回退类级默认，
        # 保证场景类不写注册元数据也能正常注册与调度。
        if task_id is not None:
            self.task_id = task_id
        if frequency is not None:
            self.frequency = frequency
        if sequence_no is not None:
            self.sequence_no = sequence_no
        if username is not None:
            self.username = username
        if org_code is not None:
            self.org_code = str(org_code).strip() or '00003500'
        # recipients 即使为空也要覆盖类级默认，确保注册表是收件人配置唯一来源。
        self.recipients = recipients
        self.mail_config = {}
        # 本次运行已解析的数据日期（resolve_data_date 落位，download/process/mark_ready/send_mail 复用）
        self._data_date = None
        # process() → send_mail() 显式交接：{'output_path', 'messages'}
        self.process_result = {'output_path': None, 'messages': {}}

    # ================= 日期 / 目录公共逻辑 =================

    def _today(self):
        """今天 yyyy-MM-dd（运行日期）。"""
        return datetime.datetime.now().strftime('%Y-%m-%d')

    def scene_dir(self, data_date):
        """场景数据目录：数据根目录/<task_id>/<数据日期>/（数据根目录 读调度层注入的运行上下文，见 runtime.py）。"""
        return os.path.join(get_root_dir(), self.task_id, data_date)

    def _ensure_data_date(self, data_date=''):
        """统一数据日期落位并缓存到 self._data_date：空 → 按默认推导（运行日期 - default_offset_days）；非空 → 直接用。"""
        if not data_date:
            self._data_date = self.resolve_data_date(self._today(), specified_date='')
        else:
            self._data_date = data_date
        return self._data_date

    # ================= 统一契约七方法 =================

    def frequency_hit(self, run_date):
        """判断运行日期是否该跑本场景：读 self.frequency（由 registry.py 绑定表装配注入）。"""
        return _frequency_hit(run_date, self.frequency)

    def resolve_data_date(self, run_date, specified_date=''):
        """推导数据日期（yyyy-MM-dd）并缓存到 self._data_date，返回该日期。

        - specified_date 非空 → 直接用指定日期（数据日期 参数非空，入口 C 指定日期）；
        - 未指定 → 按场景配置 default_offset_days 推导（运行日期 - N 天，如 107 T−2）。
        """
        if specified_date:
            self._data_date = specified_date
        else:
            d = _to_date(run_date) - datetime.timedelta(days=self.default_offset_days)
            self._data_date = d.strftime('%Y-%m-%d')
        return self._data_date

    def download(self, data_date=None):
        """增量下载（场景专属，子类必须实现）：按数据日期目录逐文件"已存在则跳过"（P3）。

        Returns:
            str: 'success'（本次有实际下载）或 'skipped'（全部文件已存在，未下载）。
        """
        raise NotImplementedError('%s 未实现 download()' % type(self).__name__)

    def download_flag_path(self, data_date):
        """下载完成标识路径：数据根目录/<task_id>/<数据日期>/downloaded.flag。"""
        data_date = self._ensure_data_date(data_date)
        return os.path.join(self.scene_dir(data_date), self.DOWNLOAD_FLAG_NAME)

    def has_download_flag(self, data_date):
        """判断下载完成标识是否存在。"""
        return os.path.isfile(self.download_flag_path(data_date))

    def _download_files_complete(self, data_date):
        """检查场景源文件是否已完整存在；有下载文件的场景可覆写用于旧数据迁移。"""
        return False

    def is_download_complete(self, data_date):
        """判断下载阶段是否完成。

        有独立下载动作的场景优先使用 downloaded.flag；未带标识的历史目录可由场景的
        _download_files_complete() 通过源文件完整性兜底识别。无独立下载动作的场景视为完成。
        """
        data_date = self._ensure_data_date(data_date)
        if not self.download_required:
            return True
        # downloaded.flag 只能说明上次流程走到了下载阶段结束，不能替代文件内容校验。
        # 会话失效时平台可能返回登录 HTML 并被旧版本写成 .xls；此时必须重新进入
        # download()，不能因为标记文件存在而直接跳过。
        if self.has_download_flag(data_date):
            folder = self.scene_dir(data_date)
            if os.path.isdir(folder):
                for filename in os.listdir(folder):
                    if not filename.lower().endswith(('.xls', '.xlsx', '.xlsm', '.zip', '.pdf')):
                        continue
                    path = os.path.join(folder, filename)
                    if not is_valid_download_file(path):
                        slog.warning(
                            '场景[%s]检测到无效下载文件，将重新下载：%s',
                            self.task_id, path)
                        return False
            return True
        return self._download_files_complete(data_date)

    def mark_download_complete(self, data_date=None):
        """下载阶段成功后写 downloaded.flag；已存在时保持原标识不改写。"""
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        os.makedirs(folder, exist_ok=True)
        flag = self.download_flag_path(data_date)
        if not os.path.isfile(flag):
            with open(flag, 'w', encoding='utf-8') as f:
                f.write('downloaded task_id=%s data_date=%s time=%s' % (
                    self.task_id, data_date,
                    datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        return flag

    def process(self, data_date=None):
        """统一处理入口（幂等）：调用场景 _generate_report 钩子生成报表，成功后才写 processed.flag。

        失败（源文件/模板缺失或生成异常）不写标记并向上抛出，调度层记录后便于重试；
        重复触发标记已存在则幂等跳过（返回空交接，见下）。

        Returns:
            dict（统一形状，process→send_mail 显式交接）:
                {
                    'output_path': 输出 xlsx 绝对路径（无报表场景 / 幂等跳过时为 None），
                    'messages':    生成消息文本 dict（供 send_mail 正文组装；无则空 dict），
                }
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        flag = os.path.join(folder, 'processed.flag')
        if os.path.exists(flag):
            slog.info(f'场景[{self.task_id}]处理跳过：processed.flag 已存在')
            self.process_result = {'output_path': None, 'messages': {}}
            return self.process_result
        slog.info(
            f'场景[{self.task_id}]开始生成报表：data_date={data_date} folder={folder}')
        try:
            result = dict(self._generate_report(folder, data_date) or {})
        except Exception as exc:
            slog.error(
                f'场景[{self.task_id}]生成报表异常：{exc}\n{traceback.format_exc()}')
            raise
        result.setdefault('output_path', None)
        result.setdefault('messages', {})
        # 生成成功后才写 processed.flag；失败（异常）不写，以便重试
        os.makedirs(folder, exist_ok=True)
        with open(flag, 'w', encoding='utf-8') as f:
            f.write('processed task_id=%s data_date=%s time=%s' % (
                self.task_id, data_date,
                datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        slog.info(
            f'场景[{self.task_id}]报表生成成功：output_path={result.get("output_path")}')
        self.process_result = result
        return self.process_result

    def _generate_report(self, folder, data_date):
        """场景报表钩子（可覆写）：默认无报表（纯下载类场景）。

        有报表场景覆写，例如：return generate_report(data_folder=目录)
        （generate_report 由场景文件 scenarioN.py 自身定义，"一个场景 = 一个文件"；
        不再依赖 report/scenarioN.py —— report/ 目录与按场景报表文件已整体移除）
        返回 {'output_path', 'messages'}（对齐报表入口现有返回形状）。
        """
        return {'output_path': None, 'messages': {}}

    def mark_ready(self, data_date=None):
        """写"数据就绪"标识：数据根目录/<task_id>/<数据日期>/ready.flag，返回标识文件路径。"""
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)
        os.makedirs(folder, exist_ok=True)
        flag = os.path.join(folder, 'ready.flag')
        with open(flag, 'w', encoding='utf-8') as f:
            f.write('ready task_id=%s data_date=%s time=%s' % (
                self.task_id, data_date,
                datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        slog.info(f'场景[{self.task_id}]已写入 ready.flag：{flag}')
        return flag

    def is_ready(self, data_date):
        """查询当日数据是否已就绪：ready.flag 是否存在。"""
        return os.path.exists(os.path.join(self.scene_dir(data_date), 'ready.flag'))

    def send_mail(self, data_date=None):
        """发送本场景邮件：按场景组装 附件/标题/正文，调用 infrastructure.notify()。

        附件口径：优先 process() 交接的 output_path（self.process_result），未生成/不存在时
        按 _mail_attachments 回退逻辑（默认：数据目录内 .xls 清单；有报表前缀的场景覆写）；
        正文附加 process() 交付的消息文本（正文消息键，按序拼接）。
        收件人来自 registry.py 绑定表注入的 self.recipients，经 notify 的
        msg_data['receiver_email'] 显式传入，收件人按场景绑定（SMTP 配置已固化为代码常量），
        不再有统一清单回退；
        recipients 为空/未配置时按明确失败语义处理（mail_status=failed，remark 指明
        "注册表 recipients 未设置"），邮件不会发出；
        同一场景、数据日期、收件人的成功邮件写入数据目录下的 .mail_sent 标记；重跑跳过已成功
        的收件人，若上次部分失败则只重试失败收件人；
        发送结果写入本地状态 mail 组（mail_status=sent/failed + send_time + remark），
        返回 'sent' / 'failed' 供调度层写状态。
        """
        data_date = self._ensure_data_date(data_date)
        folder = self.scene_dir(data_date)

        # 以场景目录（task_id/data_date）隔离发送记录，再按收件人哈希分别记账。
        # 这样部分收件人发送失败时，重跑只会重试失败的地址，不会重发给已成功的地址。
        configured_recipients = (
            [self.recipients] if isinstance(self.recipients, str)
            else list(self.recipients or [])
        )
        pending_recipients = []
        already_sent = []
        seen = set()
        for recipient in configured_recipients:
            if isinstance(recipient, str):
                identity = recipient.strip().casefold()
                if identity in seen:
                    continue
                seen.add(identity)
                marker = self._mail_sent_marker(folder, recipient)
                if os.path.isfile(marker):
                    already_sent.append(recipient)
                    continue
            pending_recipients.append(recipient)

        if configured_recipients and not pending_recipients:
            remark = '邮件已发送，跳过重复发送：%s' % already_sent
            slog.info('场景[%s]同一数据日期邮件已发送，跳过：%s', self.task_id, already_sent)
            write_local_status(
                self.task_id, data_date,
                {'run_date': self._today(), 'mail_status': 'sent', 'remark': remark},
            )
            return 'sent'

        attachments = self._mail_attachments(folder, data_date)
        title = self._mail_title(data_date)
        body = self._mail_body(data_date)
        if isinstance(self.recipients, str):
            receiver_email = pending_recipients[0] if pending_recipients else None
        else:
            receiver_email = pending_recipients
        result = notify({
            'receiver_email': receiver_email,
            'title': title,
            'msg': body,
            'file_list': attachments,
        }, mail=getattr(self, 'mail_config', None) or {})
        for recipient in result['sent']:
            if isinstance(recipient, str):
                self._mark_mail_sent(folder, data_date, recipient)
        if result['failed']:
            mail_status = 'failed'
            remark = '邮件发送失败：%s' % result['failed']
        elif result['sent']:
            mail_status = 'sent'
            remark = '邮件发送成功：%s' % result['sent']
        else:
            # recipients 为空/未配置：明确失败语义（注册表收件人缺失，邮件不会发出）
            mail_status = 'failed'
            remark = '邮件未发送：注册表 recipients 未设置'
        # 中控台不可达：逐封容错结果记入本地状态 mail 组（send_time 由 write_local_status 自动补齐）
        write_local_status(
            self.task_id, data_date,
            {'run_date': self._today(), 'mail_status': mail_status, 'remark': remark},
        )
        return mail_status

    @staticmethod
    def _mail_sent_marker(folder, recipient):
        """成功发送标记路径；folder 已按 task_id/data_date 隔离。"""
        recipient_key = recipient.strip().casefold().encode('utf-8')
        digest = hashlib.sha256(recipient_key).hexdigest()
        return os.path.join(folder, '.mail_sent', digest + '.sent')

    def _mark_mail_sent(self, folder, data_date, recipient):
        """记录一位收件人的邮件发送成功，避免同日期重跑时重复发送。"""
        marker = self._mail_sent_marker(folder, recipient)
        os.makedirs(os.path.dirname(marker), exist_ok=True)
        # O_EXCL 保证标记文件原子创建，避免多个进程同时写出不完整标记。
        try:
            fd = os.open(marker, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            return marker
        with os.fdopen(fd, 'w', encoding='utf-8') as f:
            f.write('sent task_id=%s data_date=%s time=%s' % (
                self.task_id, data_date,
                datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        return marker

    # ================= send_mail 组装钩子（可覆写） =================

    def _mail_attachments(self, folder, data_date):
        """默认附件口径：process() 交接的 output_path 存在则用之；否则数据目录内 .xls 清单。

        有报表前缀（如 '国内段指标通报-'）的场景覆写本方法追加 xlsx 扫描回退。
        """
        output = (self.process_result or {}).get('output_path')
        if output and os.path.isfile(output):
            return [output]
        if os.path.isdir(folder):
            return sorted(
                os.path.join(folder, filename)
                for filename in os.listdir(folder)
                if filename.endswith('.xls') and os.path.isfile(os.path.join(folder, filename))
            )
        return []

    def _mail_title(self, data_date):
        """默认标题：'<场景中文名称> 报表（数据日期 <数据日期>）'（scene_name 空=回退 task_id）。"""
        return '%s 报表（数据日期 %s）' % (self.scene_name or self.task_id, data_date)

    def _mail_body(self, data_date):
        """默认正文：提示报表已生成 + process() messages 中 正文消息键 按序拼接（名称用场景中文名称）。"""
        body = '数据日期 %s 的%s报表已生成，请查收附件。' % (
            data_date, self.scene_name or self.task_id)
        message_segments = [m for m in (
            ((self.process_result or {}).get('messages') or {}).get(k)
            for k in self.message_keys
        ) if m]
        if message_segments:
            body = body + '\n\n' + '\n\n'.join(message_segments)
        return body
