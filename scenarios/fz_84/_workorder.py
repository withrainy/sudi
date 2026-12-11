# -*- coding: utf-8 -*-
"""84-FZ 平台工单周通报 —— 下载 + 通报生成（包内 workorder，与其它场景同构）。

对外入口
--------
    download_raw(web_client, 'A', start, end, out_dir)   -> 原始导出 xlsx 路径
    build_report(raw_path, 'A', out_dir)                 -> dict（结果表 + 通报文字）
    run(web_client, 'A', start, end, work_dir)           -> dict（下载 + 生成，一站式）
    run_all(web_client, start, end, work_dir)            -> dict（A、B 两个模块全跑）

设计要点
--------
- 下载：页面内 execute_script 三段式（INIT → SET_PARAMS → EXPORT）+ 槽位轮询，
  适配 webClient 同步桥接；参数用 FineReport 参数面板 API 直接 setValue。
- 报表：openpyxl 读写，抽样自需求书与样例表（排序/着色/合并区/通报文字）。
- webClient 通过参数注入（本机可用 mock 跑离线自检），未传时延迟导入
  packages.webdriver.webClient（设计器运行时）。

依赖：openpyxl（设计器 bundled 3.1.5）、标准库。登录不在此文件职责内。
"""
from __future__ import annotations

import base64
import json
import os
import re
import time
from datetime import date, datetime, timedelta
from urllib.parse import quote

from sudi_rpa import logger as slog

# ============================================================================
# 一、配置
# ============================================================================
# 颜色（样例静态填充色）
GREEN = 'FF92D050'
YELLOW = 'FFFFC000'
LIGHT_RED = 'FFFF0000'
DARK_RED = 'FFC00000'

# 原始导出表列索引（0-based，A:T 共 20 列）
COL_PROVINCE = 0        # A 省
COL_CITY = 1            # B 市
COL_TIMELY_RATE = 12    # M 平台工单及时反馈率 -> 处理及时率
COL_ACCURACY = 14       # O 平台工单处理准确率 -> 处理准确率（B 模块整列空）
COL_OVERTIME = 15       # P 超时反馈量

SUMMARY_LABEL = '汇总'
NATIONAL_LABEL = '全国'

# 指标阈值
TIMELY_TARGET = 0.99
ACCURACY_TARGET = 0.98
ACCURACY_LOW = 0.80     # 准确率浅红阈值（80%~98% 留白）

HEADER_A = ['序号', '省份', '工单处理及时率\n（指标≥99%）',
            '工单处理准确率\n（指标≥98%）', '超时反馈量']
HEADER_B = ['序号', '省份', '工单处理及时率\n（指标≥99%）', '超时反馈量']
PCT_FORMAT = '#0.00%'

# 通报文字落位
TEXT_ANCHOR_A, TEXT_RANGE_A = 'H7', 'H7:O20'
TEXT_ANCHOR_B, TEXT_RANGE_B = 'F8', 'F8:M20'
TEXT_LEAD = '\u2005'
INCLUDE_EXTRACT_TIME = False

# 平台来源编码
APPEAL_FROM_CODES = {
    'A': ['75', '65', '46', '67', '70', '66', '71'],   # 抖音逆向系 7 项
    'B': ['76', '45', '72'],                           # 抖音正向/投诉/正向物流商触发 3 项
}

MODULES = {
    'A': {
        'key': 'A', 'name': '抖音退换货业务', 'name_short': '退换货',
        'sheet_index': 0, 'header': HEADER_A, 'sort_col': COL_ACCURACY,
        'has_accuracy': True,
        'text_anchor': TEXT_ANCHOR_A, 'text_range': TEXT_RANGE_A,
        'output_filename': '{start}-{end}抖音退换货业务工单处理情况表.xlsx',
    },
    'B': {
        'key': 'B', 'name': '抖音正向业务', 'name_short': '正向',
        'sheet_index': 1, 'header': HEADER_B, 'sort_col': COL_TIMELY_RATE,
        'has_accuracy': False,
        'text_anchor': TEXT_ANCHOR_B, 'text_range': TEXT_RANGE_B,
        'output_filename': '{start}-{end}抖音正向业务工单处理情况表.xlsx',
    },
}

# 通报文字模板（需求书原文）
TEMPLATE_A_TITLE = '【{name}工单处理情况通报（{period}）{extract_time}】'
TEMPLATE_A_BODY = (
    '{lead}{period}{extract_time}，{name}工单全国处理及时率{national_timely}%，'
    '{full_rate_provs}处理及时率100%；{name}工单全国处理准确率{national_accuracy}%，'
    '{qualified_provs}处理准确率达标。\n'
    '❗❗❗处理及时率较低省份：{low_timely_provs}。\n'
    '❗❗❗处理准确率较低省份：{low_accuracy_provs}。\n'
    '❗❗❗超时反馈量较大的省份：{top_overtime_provs}。\n'
    '⚠⚠⚠上述指标较差省份，须与网运部门及生产机构协同，尽快处理客户投诉，解决客户问题。'
)
TEMPLATE_B_TITLE = '【{name}工单处理情况通报（{period}）{extract_time}】'
TEMPLATE_B_BODY = (
    '{lead}{period}{extract_time}，{name}工单全国处理及时率{national_timely}%，'
    '{qualified_provs}处理及时率达标。\n'
    '❗❗❗处理及时率较低省份：{low_timely_provs}。\n'
    '❗❗❗超时反馈量较大的省份：{top_overtime_provs}。\n'
    '请{urgent_provs}省尽快提升{name}工单处理及时率。'
)

# 着色档位（争议项默认取值）
A_TIMELY_DARK_N = 3
A_ACC_DARK_N = 3
A_OVERTIME_DARK_N = 3
B_TIMELY_RED_N = 5
B_OVERTIME_RED_N = 5

# 下载相关
DEFAULT_BASE = 'http://10.5.166.250:8012'
REPORTLET = 'npsoreport/platform/platform_workorder_dispose/platform_workorder_dispose_situation.cpt'
REPORT_FUNC_ID = 'new.so.report.report.platform_work'
DEFAULT_USER_ID = 'E00000224990'

# 登录后读会话：只认 localStorage.loginInfo.token / .userId
JS_PICK_LOGIN_SESSION = r"""
return (function(){
  try{
    var info = JSON.parse(localStorage.getItem('loginInfo') || '{}');
    return JSON.stringify({
      token: info && info.token ? String(info.token).trim() : '',
      userId: info && info.userId ? String(info.userId).trim() : ''
    });
  } catch (e) {
    return JSON.stringify({token: '', userId: '', err: String(e && e.message || e)});
  }
})();
"""

# ============================================================================
# 二、下载（页面内 execute_script 三段式 + 槽位轮询）
# ============================================================================
JS_INIT = r"""
return (function(){
  try{
    var W = window;
    if (location.href.indexOf('/webroot/ReportServer') === -1) {
      var ifr = document.getElementById('reportFrame')
             || (function(){var a=document.querySelectorAll('iframe');for(var i=0;i<a.length;i++){if(a[i].src&&a[i].src.indexOf('/webroot/ReportServer')!==-1)return a[i];}return null;})();
      if (ifr && ifr.contentWindow) W = ifr.contentWindow;
    }
    function getParamEl(w){
      try{ var g = w._g && w._g(); if(g && g.getParameterContainer) return g.getParameterContainer(); }catch(e){}
      try{ if(w.contentPane && w.contentPane.parameterEl) return w.contentPane.parameterEl; }catch(e){}
      try{ if(w.contentPane && w.contentPane.getParameterContainer) return w.contentPane.getParameterContainer(); }catch(e){}
      return null;
    }
    function getReport(w){ try{ if(w._g) return w._g(); }catch(e){} return w.contentPane||null; }
    function getSid(w){
      try{ if(w.FR&&w.FR.SessionMgr&&w.FR.SessionMgr.getSessionID) return w.FR.SessionMgr.getSessionID(); }catch(e){}
      try{ if(w.contentPane&&w.contentPane.sessionID) return w.contentPane.sessionID; }catch(e){}
      return null;
    }
    var pe = getParamEl(W);
    if(!pe) return JSON.stringify({ok:false, err:'拿不到参数面板（请确认当前页是报表页或含 reportFrame）'});
    window.top.__RPA84 = { W: W, pe: pe, report: getReport(W), sid: getSid(W) };
    return JSON.stringify({ok:true, sid: getSid(W), winType:(W===window?'self':'iframe'), url: location.href});
  }catch(e){ return JSON.stringify({ok:false, err:String(e&&e.message||e)}); }
})();
"""

JS_SET_PARAMS = r"""
return (function(){
  try{
    var st = window.top.__RPA84;
    if(!st) return JSON.stringify({ok:false, err:'未初始化（先跑 INIT）'});
    var pe = st.pe;
    var CODES = __CODES__, START = __START__, END = __END__;
    var af = pe.getWidgetByName('APPEAL_FROM'),
        sd = pe.getWidgetByName('STARTDATE'),
        ed = pe.getWidgetByName('ENDDATE');
    if(!af||!sd||!ed) return JSON.stringify({ok:false, err:'缺 APPEAL_FROM/STARTDATE/ENDDATE 控件'});
    function read(w){ try{ return w.getValue(); }catch(e){ return null; } }
    function matched(v){
      if(v==null) return false;
      var s = (Object.prototype.toString.call(v)==='[object Array]') ? v.join(',') : String(v);
      for(var i=0;i<CODES.length;i++){ if(s.indexOf(CODES[i])===-1) return false; }
      return true;
    }
    var cands = [CODES, CODES.join(','), CODES.join("','")], setOk=false;
    for(var i=0;i<cands.length;i++){
      try{ af.setValue(cands[i]); }catch(e){ continue; }
      if(matched(read(af))){ setOk=true; break; }
    }
    sd.setValue(START); ed.setValue(END);
    if(st.report && typeof st.report.parameterCommit === 'function') st.report.parameterCommit();
    else {
      var btn = pe.getWidgetByName('SEARCH');
      if(btn && btn.doClick) btn.doClick();
      else { var el = st.W.document.getElementById('fr-btn-SEARCH'); if(el) el.click(); }
    }
    return JSON.stringify({ok:true, afSet:setOk, af:String(read(af)), start:String(read(sd)), end:String(read(ed))});
  }catch(e){ return JSON.stringify({ok:false, err:String(e&&e.message||e)}); }
})();
"""

JS_EXPORT = r"""
(function(){
  try{
    window.top.__RPA84DL = {state:'pending'};
    var st = window.top.__RPA84;
    if(!st){ window.top.__RPA84DL = {state:'error', msg:'未初始化（先跑 INIT）'}; return 'error'; }
    var W = st.W, BASE = location.origin, sid = st.sid;
    try{ if(W.FR&&W.FR.SessionMgr&&W.FR.SessionMgr.getSessionID) sid = W.FR.SessionMgr.getSessionID() || sid; }catch(e){}
    var aftertoexcel = null;
    try{
      var html = W.document.documentElement.outerHTML;
      var m = html.match(/dbCommit\(\{jsConfId:"([0-9a-f\-]{30,})"/g) || [];
      if(m.length>1){ aftertoexcel = m[1].match(/"([0-9a-f\-]{30,})"/)[1]; }
    }catch(e){}
    function toB64(bytes){
      var CH=0x8000, s='';
      for(var i=0;i<bytes.length;i+=CH){ s += String.fromCharCode.apply(null, bytes.subarray(i,i+CH)); }
      return btoa(s);
    }
    (async function(){
      try{
        function post(url, body, extra){
          var h = {'Content-Type':'application/x-www-form-urlencoded; charset=UTF-8','X-Requested-With':'XMLHttpRequest'};
          if(extra){ for(var k in extra) h[k]=extra[k]; }
          return W.fetch(url,{method:'POST',headers:h,body:body,credentials:'include'});
        }
        await W.fetch(BASE+'/webroot/decision/view/report?op=export&cmd=check_register',
                      {credentials:'include', headers:{'X-Requested-With':'XMLHttpRequest'}});
        await post(BASE+'/webroot/decision/export/check/font','format=excel',{sessionID:sid});
        if(aftertoexcel){
          await post(BASE+'/webroot/decision/view/report?op=dbcommit',
                     '__parameters__='+encodeURIComponent(JSON.stringify({jsConfId:aftertoexcel})));
        }
        var resp = await post(BASE+'/webroot/decision/view/report',
                     'op=export&sessionID='+encodeURIComponent(sid)+'&format=excel&extype=simple');
        var buf = await resp.arrayBuffer();
        var u8 = new Uint8Array(buf.slice(0,4));
        if(!(u8[0]===80&&u8[1]===75&&u8[2]===3&&u8[3]===4)){
          window.top.__RPA84DL = {state:'error', msg:'非 xlsx，魔数='+u8.join(',')+', bytes='+buf.byteLength};
          return;
        }
        window.top.__RPA84DL = {state:'done', b64: toB64(new Uint8Array(buf)), sid: sid, bytes: buf.byteLength};
      }catch(e){ window.top.__RPA84DL = {state:'error', msg:String(e&&e.message||e)}; }
    })();
    return 'started';
  }catch(e){ window.top.__RPA84DL = {state:'error', msg:String(e&&e.message||e)}; return 'error'; }
})()
"""

JS_POLL_SLOT = 'return JSON.stringify(window.top.__RPA84DL || null)'


def _resolve_web_client(web_client=None):
    """注入优先；未注入时延迟导入设计器运行时 webClient。"""
    if web_client is not None:
        return web_client
    from packages.webdriver import webClient  # noqa: F401
    return webClient


def _as_obj(v):
    if isinstance(v, dict):
        return v
    if isinstance(v, str) and v.strip():
        try:
            return json.loads(v)
        except Exception:
            return {'ok': False, 'err': '返回值非 JSON: %r' % v[:200]}
    return {'ok': False, 'err': '返回值空'}


def _poll_slot(wc, timeout=180.0, interval=0.5):
    deadline = time.time() + timeout
    while True:
        obj = _as_obj(wc.execute_script(JS_POLL_SLOT))
        if isinstance(obj, dict) and obj.get('state') in ('done', 'error'):
            return obj
        if time.time() >= deadline:
            raise TimeoutError('导出槽位轮询超时（%ss），最后状态=%r' % (timeout, obj))
        time.sleep(interval)


def calc_window(run_date=None, start_offset=-14, end_offset=-8):
    """时间窗：默认 T-14 ~ T-8，返回 ('YYYY-MM-DD','YYYY-MM-DD')。"""
    t = run_date or date.today()
    return ((t + timedelta(days=start_offset)).isoformat(),
            (t + timedelta(days=end_offset)).isoformat())


def implied_run_date(start, end, start_offset=-14, end_offset=-8):
    """由业务窗反推运行日锚点：优先 end - end_offset，否则 start - start_offset。"""
    s = date.fromisoformat(str(start)[:10])
    e = date.fromisoformat(str(end)[:10])
    by_end = e - timedelta(days=end_offset)
    by_start = s - timedelta(days=start_offset)
    # 正常窗下两者相同；不一致时取较晚，避免锚点偏早触发补风暴
    return by_end if by_end >= by_start else by_start


def period_dir_name(start, end):
    """业务区间目录名：{start}_{end}（按通报窗，非运行日）。"""
    return '%s_%s' % (str(start)[:10], str(end)[:10])


def period_work_dir(work_dir, start, end):
    """某业务区间的落盘根：{work_dir}/{start}_{end}/。"""
    return os.path.join(work_dir, period_dir_name(start, end))


def prepare_dirs(work_dir, start=None, end=None):
    """准备工作目录：返回 (落盘目录, 落盘目录)，目录已创建。

    传入 start/end 时按业务区间建一层夹，原始导出与通报结果同目录平铺：
        {work_dir}/{start}_{end}/
    未传区间时退化为 work_dir 根下平铺（仅兼容，新流程应传区间）。
    返回二元组是为兼容旧调用方 ``raw_dir, out_dir = prepare_dirs(...)``。
    """
    root = work_dir
    if start and end:
        root = period_work_dir(work_dir, start, end)
    os.makedirs(root, exist_ok=True)
    return root, root


def report_page_url(base=DEFAULT_BASE, user_id=DEFAULT_USER_ID, auth_token: str = ""):
    """FineReport 直链（录制/HAR 中带 auth_token）。"""
    url = ('%s/webroot/ReportServer?reportlet=%s&userId=%s'
           '&prov_code=&city_code=&biz_type=1&isoCustomerService=&levelNo=100'
           % (base.rstrip('/'), REPORTLET, user_id))
    token = (auth_token or "").strip()
    if token:
        url += '&auth_token=' + quote(token, safe='')
    return url


def report_forward_url(base=DEFAULT_BASE, user_id=DEFAULT_USER_ID, auth_token: str = ""):
    """菜单同源入口：ReportUtilAction.reportForward（iframe 壳页 + reportFrame）。"""
    token = (auth_token or "").strip()
    if not token:
        raise ValueError('report_forward_url 需要 auth_token')
    base = base.rstrip('/')
    qs = (
        'method=reportForward&reportlet=%s&userId=%s&funcId=%s&auth_token=%s'
        % (REPORTLET, user_id, REPORT_FUNC_ID, quote(token, safe=''))
    )
    return '%s/so/report/ReportUtilAction.do?%s' % (base, qs)


def _wait_report_ready(wc, *, timeout_s=20.0, interval_s=1.0):
    """打开后轮询 JS_INIT：每 interval_s 秒检查，最多 timeout_s 秒。"""
    deadline = time.time() + max(float(timeout_s), 0.1)
    interval = max(float(interval_s), 0.1)
    last = {}
    while True:
        last = _as_obj(wc.execute_script(JS_INIT))
        if last.get("ok"):
            return last
        if time.time() >= deadline:
            break
        time.sleep(interval)
    raise RuntimeError("报表页未就绪（已轮询 %.0fs）：%s" % (timeout_s, last.get("err")))


def open_report_page(
    web_client,
    base=DEFAULT_BASE,
    user_id=DEFAULT_USER_ID,
    ready_timeout=20.0,
    poll_interval=1.0,
    max_retry=3,
    retry_pause=3.0,
    log=slog.info,
    settle=None,
):
    """登录后读 loginInfo，打开统计表（常态）；已在统计表时仅 INIT。

    报表 ``auth_token`` / ``userId`` **只**取 ``localStorage.loginInfo`` 的
    ``token`` / ``userId``（``user_id`` 参数保留兼容，不再用于拼地址）。
    打开后每 ``poll_interval`` 秒检查就绪，最多 ``ready_timeout`` 秒。
    ``settle`` 已废弃，若传入则当作 ``ready_timeout``。
    """
    if settle is not None:
        ready_timeout = settle
    wc = _resolve_web_client(web_client)
    _ = user_id  # 兼容旧调用签名；报表 userId 只认 loginInfo

    session = _as_obj(wc.execute_script(JS_PICK_LOGIN_SESSION))
    auth = str(session.get('token') or '').strip()
    report_user_id = str(session.get('userId') or '').strip()
    if not auth:
        raise RuntimeError(
            '未读到 loginInfo.token。请先在同一浏览器完成服质登录，再执行内网步骤。'
        )
    if not report_user_id:
        raise RuntimeError(
            '未读到 loginInfo.userId。请先在同一浏览器完成服质登录，再执行内网步骤。'
        )
    log('[页面] 已读取 loginInfo token长度=%d userId=%s' % (len(auth), report_user_id))

    probe = _as_obj(wc.execute_script(JS_INIT))
    if probe.get('ok'):
        log('[页面] 当前已在统计表（少见）winType=%s' % probe.get('winType'))
        return probe

    url = report_forward_url(base, report_user_id, auth)
    last_err = None
    for attempt in range(1, max_retry + 1):
        try:
            log('[页面] 第 %d/%d 次打开「平台工单处理情况统计表」（reportForward）…'
                % (attempt, max_retry))
            wc.open(url)
            probe = _wait_report_ready(
                wc,
                timeout_s=ready_timeout,
                interval_s=poll_interval,
            )
            log('[页面] 就绪 winType=%s sessionID=%s'
                % (probe.get('winType'), probe.get('sid')))
            return probe
        except Exception as exc:
            last_err = exc
            log('[页面] 打开失败：%s' % exc)
            if attempt >= max_retry:
                break
            time.sleep(retry_pause)
    raise RuntimeError('打开报表页连续 %d 次失败：%s' % (max_retry, last_err))


def download_raw(web_client, module, start, end, out_dir,
                 log=slog.info, wait_after_commit=8.0, poll_timeout=180.0,
                 max_retry=3):
    """下载指定模块的原始导出表（含重试），返回落盘路径。

    前置：流程已登录，且浏览器当前页为报表页（或含 reportFrame iframe）。
    """
    key = module.upper()
    if key not in APPEAL_FROM_CODES:
        raise ValueError("module 只能是 'A' 或 'B'")
    codes = APPEAL_FROM_CODES[key]
    tag = '抖音退换货' if key == 'A' else '抖音正向'
    os.makedirs(out_dir, exist_ok=True)

    last_err = None
    for attempt in range(1, max_retry + 1):
        try:
            log('[下载%s] 第 %d/%d 次尝试 %s ~ %s' % (key, attempt, max_retry, start, end))
            wc = _resolve_web_client(web_client)

            r1 = _as_obj(wc.execute_script(JS_INIT))
            if not r1.get('ok'):
                raise RuntimeError('初始化失败：%s' % r1.get('err'))

            js2 = (JS_SET_PARAMS
                   .replace('__CODES__', json.dumps(codes))
                   .replace('__START__', json.dumps(start))
                   .replace('__END__', json.dumps(end)))
            r2 = _as_obj(wc.execute_script(js2))
            if not r2.get('ok'):
                raise RuntimeError('设置参数失败：%s' % r2.get('err'))
            log('  APPEAL_FROM=%s 日期=%s~%s afSet=%s'
                % (r2.get('af'), r2.get('start'), r2.get('end'), r2.get('afSet')))

            time.sleep(wait_after_commit)

            wc.execute_script(JS_EXPORT)
            res = _poll_slot(wc, timeout=poll_timeout)
            if res.get('state') != 'done':
                raise RuntimeError('导出失败：%s' % res.get('msg'))

            data = base64.b64decode(res['b64'])
            if not data.startswith(b'PK\x03\x04'):
                raise ValueError('导出内容不是 xlsx（魔数异常）')

            out_path = os.path.join(out_dir, '%s-%s%s业务_原始导出.xlsx' % (start, end, tag))
            with open(out_path, 'wb') as f:
                f.write(data)
            log('[下载%s] 成功：%s (%d 字节)' % (key, out_path, len(data)))
            return out_path
        except Exception as e:
            last_err = e
            log('[下载%s] 第 %d 次失败：%s' % (key, attempt, e))
            if attempt >= max_retry:
                break
            time.sleep(3)
    raise RuntimeError('下载%s 连续 %d 次失败：%s' % (key, max_retry, last_err))


# ============================================================================
# 三、通报生成
# ============================================================================
class Row(object):
    """一条省/全国汇总行。"""

    __slots__ = ('province', 'timely', 'accuracy', 'overtime')

    def __init__(self, province, timely, accuracy, overtime):
        self.province = province
        self.timely = _to_float(timely)
        self.accuracy = _to_float(accuracy)
        self.overtime = _to_float(overtime) or 0.0


def _to_float(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == '':
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_period_from_raw(ws):
    """从原始表第 1 行『统计日期：A 至 B』解析区间，返回 (start, end, 'X月X日-X月X日')。"""
    head = ''
    for r in range(1, 4):
        v = ws.cell(r, 1).value
        if v and '统计日期' in str(v):
            head = str(v)
            break
    m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})\s*至\s*(\d{4})-(\d{1,2})-(\d{1,2})', head)
    if not m:
        today = date.today()
        s, e = today - timedelta(days=14), today - timedelta(days=8)
    else:
        s = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        e = date(int(m.group(4)), int(m.group(5)), int(m.group(6)))
    return s.isoformat(), e.isoformat(), '%d月%d日-%d月%d日' % (s.month, s.day, e.month, e.day)


def extract_rows(raw_path, module):
    """抽取（省份行列表, 全国汇总行, (start, end, period)）。"""
    import openpyxl
    wb = openpyxl.load_workbook(raw_path, data_only=True)
    idx = module['sheet_index']
    if idx >= len(wb.worksheets):
        idx = 0
    ws = wb.worksheets[idx]
    start, end, period = parse_period_from_raw(ws)

    national = None
    provinces = []
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, COL_PROVINCE + 1).value
        b = ws.cell(r, COL_CITY + 1).value
        a_s = str(a).strip() if a is not None else ''
        b_s = str(b).strip() if b is not None else ''

        if a_s.startswith('说明') or a_s in ('', '--', '——'):
            continue
        # 跳过标题/表头行
        if (a_s.startswith('统计日期') or '统计表' in a_s
                or a_s in ('序号', '省', '省份', '省/市')):
            continue

        timely = ws.cell(r, COL_TIMELY_RATE + 1).value
        accuracy = ws.cell(r, COL_ACCURACY + 1).value if module['has_accuracy'] else None
        overtime = ws.cell(r, COL_OVERTIME + 1).value

        if a_s == SUMMARY_LABEL and b_s == '':
            national = Row(NATIONAL_LABEL, timely, accuracy, overtime)
            continue

        vals_ok = (_to_float(timely) is not None) or (_to_float(overtime) is not None)
        if a_s and b_s == '' and vals_ok:
            provinces.append(Row(a_s, timely, accuracy, overtime))

    if national is None:
        raise ValueError("未找到全国汇总行（A列='%s' 且 B列空）" % SUMMARY_LABEL)
    if not provinces:
        raise ValueError('未抽取到任何省份汇总行')
    return provinces, national, (start, end, period)


def sort_rows(rows, module):
    key = module['sort_col']

    def metric(row):
        v = row.accuracy if key == COL_ACCURACY else row.timely
        return v if v is not None else -1.0
    return sorted(rows, key=metric, reverse=True)


def _bottom_n(rows, attr, n, predicate=None):
    cand = [(getattr(x, attr), x.province) for x in rows
            if getattr(x, attr) is not None and (predicate is None or predicate(getattr(x, attr)))]
    cand.sort(key=lambda t: t[0])
    return set(p for _, p in cand[:n])


def _top_n(rows, attr, n, predicate=None):
    cand = [(getattr(x, attr), x.province) for x in rows
            if getattr(x, attr) is not None and (predicate is None or predicate(getattr(x, attr)))]
    cand.sort(key=lambda t: t[0], reverse=True)
    return set(p for _, p in cand[:n])


def build_color_sets(provinces, module):
    if module['key'] == 'A':
        return {
            'a_timely_dark': _bottom_n(provinces, 'timely', A_TIMELY_DARK_N, lambda v: v < TIMELY_TARGET),
            'a_acc_dark': _bottom_n(provinces, 'accuracy', A_ACC_DARK_N, lambda v: v < ACCURACY_LOW),
            'a_ot_dark': _top_n(provinces, 'overtime', A_OVERTIME_DARK_N, lambda v: v > 0),
        }
    return {
        'b_timely_red': _bottom_n(provinces, 'timely', B_TIMELY_RED_N, lambda v: v < TIMELY_TARGET),
        'b_ot_red': _top_n(provinces, 'overtime', B_OVERTIME_RED_N, lambda v: v > 0),
    }


def color_for(row, col, module, sets):
    p = row.province
    if module['key'] == 'A':
        if col == 'timely':
            t = row.timely
            if t is None:
                return None
            if abs(t - 1.0) < 1e-9:
                return GREEN
            if t < TIMELY_TARGET:
                return DARK_RED if p in sets['a_timely_dark'] else LIGHT_RED
            return None
        if col == 'accuracy':
            a = row.accuracy
            if a is None:
                return None
            if a >= ACCURACY_TARGET:
                return GREEN
            if a < ACCURACY_LOW:
                return DARK_RED if p in sets['a_acc_dark'] else LIGHT_RED
            return None
        if col == 'overtime':
            if row.overtime <= 0:
                return None
            return DARK_RED if p in sets['a_ot_dark'] else None
    else:
        if col == 'timely':
            t = row.timely
            if t is None:
                return None
            if t >= TIMELY_TARGET:
                return GREEN
            return LIGHT_RED if p in sets['b_timely_red'] else YELLOW
        if col == 'overtime':
            if row.overtime <= 0:
                return None
            return LIGHT_RED if p in sets['b_ot_red'] else None
    return None


def _pct(v):
    return '0.0' if v is None else '%.1f' % (v * 100)


def _join_provs(provs):
    """省份简称用『、』连接、末尾加『省』；空集返回『无省份』。"""
    if not provs:
        return '无省份'
    return '、'.join(provs) + '省'


def build_report_text(national, provinces, module, period, extract_time=''):
    name = module['name']
    et = '（%s）' % extract_time if (INCLUDE_EXTRACT_TIME and extract_time) else ''
    ctx = dict(name=name, period=period, extract_time=et, lead=TEXT_LEAD,
               national_timely=_pct(national.timely),
               national_accuracy=_pct(national.accuracy))

    if module['key'] == 'A':
        full = [r.province for r in provinces
                if r.timely is not None and abs(r.timely - 1.0) < 1e-9]
        qualified = [r.province for r in provinces
                     if r.accuracy is not None and r.accuracy >= ACCURACY_TARGET]
        low_t = [p for _, p in sorted((r.timely, r.province) for r in provinces
                                      if r.timely is not None)[:3]]
        low_a = [p for _, p in sorted((r.accuracy, r.province) for r in provinces
                                      if r.accuracy is not None)[:3]]
        top_ot = sorted(((r.overtime, r.province) for r in provinces),
                        key=lambda t: t[0], reverse=True)[:3]
        ctx.update(full_rate_provs=_join_provs(full), qualified_provs=_join_provs(qualified),
                   low_timely_provs='、'.join(low_t), low_accuracy_provs='、'.join(low_a),
                   top_overtime_provs='、'.join('%s（%d单）' % (p, int(v)) for v, p in top_ot if v > 0))
        return TEMPLATE_A_TITLE.format(**ctx) + '\n' + TEMPLATE_A_BODY.format(**ctx)

    qualified = [r.province for r in provinces
                 if r.timely is not None and r.timely >= TIMELY_TARGET]
    low_all = [p for _, p in sorted((r.timely, r.province) for r in provinces
                                    if r.timely is not None)]
    low_t = low_all[:5]
    top_ot = sorted(((r.overtime, r.province) for r in provinces),
                    key=lambda t: t[0], reverse=True)[:5]
    ctx.update(qualified_provs=_join_provs(qualified), low_timely_provs='、'.join(low_t),
               top_overtime_provs='、'.join('%s（%d单）' % (p, int(v)) for v, p in top_ot if v > 0),
               urgent_provs='、'.join(low_t))
    return TEMPLATE_B_TITLE.format(**ctx) + '\n' + TEMPLATE_B_BODY.format(**ctx)


def _build_xlsx(provinces, national, module, sets, out_path, start, end, report_text):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style='thin', color='FFBFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    pct_cols = {3, 4} if module['has_accuracy'] else {3}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '%s-%s%s业务' % (start, end, module['name_short'])
    header = module['header']

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(header))
    t = ws.cell(1, 1, '%s-%s%s工单处理情况表' % (start, end, module['name']))
    t.font = Font(bold=True, size=13)
    t.alignment = Alignment(horizontal='center', vertical='center')

    for c, text in enumerate(header, start=1):
        cell = ws.cell(2, c, text)
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border

    rows_all = [national] + provinces
    for i, row in enumerate(rows_all):
        r = i + 3
        is_national = (i == 0)
        vals = ['/' if is_national else str(i), row.province, row.timely]
        fills = [None, None, None if is_national else color_for(row, 'timely', module, sets)]
        if module['has_accuracy']:
            vals.append(row.accuracy)
            fills.append(None if is_national else color_for(row, 'accuracy', module, sets))
        vals.append(int(row.overtime) if row.overtime else 0)
        fills.append(None if is_national else color_for(row, 'overtime', module, sets))

        for c, (v, fill) in enumerate(zip(vals, fills), start=1):
            cell = ws.cell(r, c, v)
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            if c in pct_cols and isinstance(v, (int, float)):
                cell.number_format = PCT_FORMAT
            if fill:
                cell.fill = PatternFill(fill_type='solid', fgColor=fill)

    widths = [6, 10, 20, 20, 12] if module['has_accuracy'] else [6, 10, 20, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[2].height = 32

    ws.merge_cells(module['text_range'])
    cell = ws[module['text_anchor']]
    cell.value = report_text
    cell.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
    cell.font = Font(size=10)

    wb.save(out_path)


def build_report(raw_path, module, out_dir, extract_time='', log=slog.info):
    """原始导出 xlsx -> 周通报结果表 + 独立通报文字 txt。返回 dict。"""
    mod = MODULES[module.upper()]
    provinces, national, (start, end, period) = extract_rows(raw_path, mod)
    provinces = sort_rows(provinces, mod)
    sets = build_color_sets(provinces, mod)
    report_text = build_report_text(national, provinces, mod, period, extract_time)

    os.makedirs(out_dir, exist_ok=True)
    fname = mod['output_filename'].format(start=start, end=end)
    out_path = os.path.join(out_dir, fname)
    _build_xlsx(provinces, national, mod, sets, out_path, start, end, report_text)

    txt_path = os.path.splitext(out_path)[0] + '-通报文字.txt'
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write(report_text)

    log('[报表%s] %s 省=%d 及时率=%s 准确率=%s 超时=%s -> %s'
        % (mod['key'], period, len(provinces), _pct(national.timely),
           _pct(national.accuracy) if national.accuracy is not None else '-',
           int(national.overtime), out_path))
    return {
        'module': mod['key'], 'period': period, 'start': start, 'end': end,
        'province_count': len(provinces),
        'national': {'timely': national.timely, 'accuracy': national.accuracy,
                     'overtime': national.overtime},
        'xlsx_path': out_path, 'text_path': txt_path, 'report_text': report_text,
    }


def run(web_client, module, start, end, work_dir, log=slog.info,
        wait_after_commit=8.0, max_retry=3):
    """下载 + 生成报表（单模块一站式）。"""
    key = module.upper()
    raw_dir, out_dir = prepare_dirs(work_dir, start, end)
    raw_path = download_raw(web_client, key, start, end, raw_dir, log=log,
                            wait_after_commit=wait_after_commit, max_retry=max_retry)
    info = build_report(raw_path, key, out_dir, log=log)
    info['raw_path'] = raw_path
    return info


def run_all(web_client, start, end, work_dir, log=slog.info, **kwargs):
    """A、B 两模块全跑。返回 {'A': info, 'B': info}，单个模块失败不影响另一个。"""
    result = {}
    for key in ('A', 'B'):
        try:
            result[key] = run(web_client, key, start, end, work_dir, log=log, **kwargs)
        except Exception as e:
            log('[%s] 失败：%s' % (key, e))
            result[key] = {'module': key, 'error': str(e)}
    return result


def run_pipeline(work_dir, base_url=DEFAULT_BASE, user_id=DEFAULT_USER_ID,
                 date_range=None, mail_enabled=False, mail_info=None,
                 log=slog.info, wait_after_commit=8.0, max_retry=3,
                 web_client=None):
    """完整流程编排（异常处理集中在此，供流程层单次调用）。

    步骤：开报表页 → 按业务区间建夹 → A 下载+生成 → B 下载+生成 → 邮件(可选)。
    落盘：{work_dir}/{start}_{end}/（原始与通报同目录平铺）。
    返回 {'ok', 'start', 'end', 'results', 'errors', 'work_dir', 'period_dir'}。
    """
    result = {'ok': False, 'start': None, 'end': None, 'results': {}, 'errors': {},
              'work_dir': work_dir, 'period_dir': ''}

    # 调整目标页面
    try:
        open_report_page(
            web_client=web_client,
            base=base_url,
            user_id=user_id,
            max_retry=max_retry,
            log=log,
        )
    except Exception as e:
        log('[流程] 打开报表页失败：%s' % e)
        result['errors']['open_page'] = str(e)
        return result

    # 查询区间后再建业务日期目录
    if date_range:
        start, end = date_range[0], date_range[1]
    else:
        start, end = calc_window()
    result['start'], result['end'] = start, end
    period_dir, _same = prepare_dirs(work_dir, start, end)
    result['period_dir'] = period_dir
    log('[流程] 查询区间 %s ~ %s 落盘=%s' % (start, end, period_dir))

    # 两个模块
    for key in ('A', 'B'):
        try:
            raw = download_raw(web_client=web_client, module=key, start=start, end=end,
                               out_dir=period_dir, log=log,
                               wait_after_commit=wait_after_commit, max_retry=max_retry)
            result['results'][key] = build_report(raw_path=raw, module=key,
                                                  out_dir=period_dir, log=log)
        except Exception as e:
            log('[流程] 模块 %s 失败：%s' % (key, e))
            result['errors'][key] = str(e)

    if not result['results']:
        log('[流程] 两个模块均失败，终止')
        return result

    if mail_enabled and mail_info:
        log('[流程] run_pipeline 内置邮件已弃用，请使用 intranet_pipeline 发摆渡')

    result['ok'] = not result['errors']
    log('[流程] 结束：成功=%s 失败=%s'
        % (list(result['results'].keys()), list(result['errors'].keys())))
    return result


def verify_xlsx(path):
    """校验产出/原始表：读统计日期、总行数、省份数、全国汇总。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    title = ''
    for r in range(1, 4):
        v = ws.cell(r, 1).value
        if v and '统计日期' in str(v):
            title = str(v)
            break
    prov = 0
    for r in range(4, ws.max_row + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        a_s = str(a).strip() if a is not None else ''
        b_s = str(b).strip() if b is not None else ''
        if (a_s and not b_s and a_s not in ('汇总', '--', '说明')
                and not a_s.startswith('说明') and not a_s.startswith('统计日期')
                and '统计表' not in a_s):
            prov += 1
    return {'title': title, 'rows': ws.max_row, 'cols': ws.max_column, 'provinces': prov,
            'national': {'expected': ws.cell(4, 3).value, 'timely': ws.cell(4, 13).value,
                         'accuracy': ws.cell(4, 15).value, 'overtime': ws.cell(4, 16).value}}
