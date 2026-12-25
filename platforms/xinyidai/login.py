# -*- coding: utf-8 -*-
"""通用登录助手：通过 webClient / packages.webdriver 在登录页内做 DOM 赋值、验证码取图与提交/结果判断。

替代原来的 UI 自动化方案（UIA FindControl 查找 Chrome 窗口 + max_window 最大化 + 元素等待），
浏览器窗口不再需要最大化。仅在本自定义模块内访问 webClient / packages.webdriver（流程侧不得直接导入/调用）。

验证码：CAS 页 ``#sec_code img``（``captcha.jpg``）。**不要**再 ``fetch(src)``——会二次请求导致
服务端换图。优先把**当前已显示**的 img 按 ``naturalWidth/Height`` 画到 canvas 再
``toDataURL``（原图像素、不触发刷新、不受显示缩放）；失败再回退元素截图。
"""

import base64
import json
import os
import tempfile
import time

from sudi_rpa import logger as slog

from sudi_rpa.platforms.xinyidai.login_errors import classify_login_texts
from sudi_rpa.platforms.xinyidai.ocr import universal_validate
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE, DEFAULT_ORG_CODE, HOME_PAGE, LOGIN_KIND


def _web():
    from packages.webdriver import webClient
    return webClient
# 验证码临时图片目录
_CAPTCHA_TEMP_DIR = os.path.join(tempfile.gettempdir(), 'rpa_login_captcha')
_CAPTCHA_ATTEMPTS_PER_PAGE = 5
_ORG_WAIT_ATTEMPTS = 30
_ORG_CLICK_ATTEMPTS = 3

# 同步：用已加载 img 的自然尺寸拷到 canvas（不 HTTP 请求 captcha.jpg）
# 返回 "image/png;base64,...." 或 "ERR:..."
_CAPTCHA_CANVAS_SCRIPT = r"""
try {
  var img = document.querySelector('#sec_code img');
  if (!img) return 'ERR:MISSING';
  if (!img.complete) return 'ERR:NOT_COMPLETE';
  var w = img.naturalWidth || 0;
  var h = img.naturalHeight || 0;
  if (!w || !h) return 'ERR:ZERO_SIZE';
  var canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  var ctx = canvas.getContext('2d');
  if (!ctx) return 'ERR:NO_CTX';
  ctx.drawImage(img, 0, 0, w, h);
  return canvas.toDataURL('image/png');
} catch (e) {
  return 'ERR:' + String(e && e.message || e);
}
"""

# 注销端点：IP 不写死，统一由 SERVER_BASE 拼接；serviceurl 指向 portal 登录地址
_LOGOUT_URL = SERVER_BASE + '/cas/logout?serviceurl=' + SERVER_BASE + '/portal/a/cas'


# 填充用户名/密码：适配受控输入（React/Angular）——原生 setter + input/change/blur 事件
_FILL_SCRIPT = r"""
function setVal(sel, val){
  var el = document.querySelector(sel);
  if(!el){ return 'MISSING:' + (sel||''); }
  var proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  var desc = Object.getOwnPropertyDescriptor(proto, 'value');
  desc.set.call(el, val);
  el.dispatchEvent(new Event('input', {bubbles:true}));
  el.dispatchEvent(new Event('change', {bubbles:true}));
  el.dispatchEvent(new Event('blur', {bubbles:true}));
  return 'OK';
}
return JSON.stringify({u:setVal('#username', arguments[0]), p:setVal('#password', arguments[1])});
"""

_SECURITY_SCRIPT = r"""
var el = document.querySelector('#security');
if(!el){ return 'MISSING'; }
var desc = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
desc.set.call(el, arguments[0]);
el.dispatchEvent(new Event('input', {bubbles:true}));
el.dispatchEvent(new Event('change', {bubbles:true}));
el.dispatchEvent(new Event('blur', {bubbles:true}));
return 'OK';
"""

_CLICK_LOGIN_SCRIPT = r"""
var btn = document.querySelector('#login');
if(!btn){ return 'MISSING'; }
btn.click();
return 'OK';
"""

_FORCE_OFFLINE_PRESENT_SCRIPT = r"""
var btns = Array.prototype.slice.call(document.querySelectorAll('button'));
for(var i=0;i<btns.length;i++){
  if(btns[i].textContent && btns[i].textContent.trim()==='强制下线'){ return 'YES'; }
}
return 'NO';
"""

_FORCE_OFFLINE_CLICK_SCRIPT = r"""
var btns = Array.prototype.slice.call(document.querySelectorAll('button'));
for(var i=0;i<btns.length;i++){
  if(btns[i].textContent && btns[i].textContent.trim()==='强制下线'){ btns[i].click(); return 'OK'; }
}
return 'NO';
"""

_MSG_JS_TEXT_SCRIPT = r"""
var node = document.querySelector('#msg_js');
if (!node) return '';
return (node.textContent || '').replace(/\s+/g, ' ').trim();
"""

_MSG_JS_SCRIPT = r"""
var node = document.querySelector('#msg_js');
if (!node) return 'NO';
var text = (node.textContent || '').replace(/\s+/g, ' ').trim();
if (!text) return 'NO';
// 验证码错误由登录重试逻辑处理，不作为不可恢复的登录失败。
if (text.indexOf('验证码') !== -1) return 'NO';
return 'YES';
"""

# 读取当前页面可见的登录提示（含 #msg_js 与常见弹窗/错误容器），返回 JSON：
# {"msg_js": "...", "texts": ["..."]}。不可见节点不参与判断，避免旧文案造成误判。
_LOGIN_ERROR_TEXT_SCRIPT = r"""
(function(){
  function visible(node){
    try {
      var style = window.getComputedStyle(node);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      var rect = node.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return false;
    } catch (e) {
      return false;
    }
    return true;
  }
  function textOf(node){
    return (node.textContent || '').replace(/\s+/g, ' ').trim();
  }
  var selectors = '#msg_js, .alert, .help-inline, .control-group.error, .error, .jbox-content';
  var nodes = document.querySelectorAll(selectors);
  var texts = [];
  for (var i = 0; i < nodes.length; i++) {
    var node = nodes[i];
    if (!visible(node)) continue;
    var text = textOf(node);
    if (!text) continue;
    var duplicate = false;
    for (var j = 0; j < texts.length; j++) {
      if (texts[j] === text || texts[j].indexOf(text) !== -1) {
        duplicate = true;
        break;
      }
    }
    if (duplicate) continue;
    texts.push(text);
    if (texts.length >= 8) break;
  }
  var msgNode = document.querySelector('#msg_js');
  var msgText = (msgNode && visible(msgNode)) ? textOf(msgNode) : '';
  return JSON.stringify({msg_js: msgText, texts: texts});
})()
"""

# 提交后是否已经离开 CAS 登录页（登录表单不可见且 URL 不再指向 /cas/login）。
# 用于无机构代码时只判定“认证是否成功”，避免把登录成功绑定到具体机构。
_POST_LOGIN_PAGE_SCRIPT = r"""
(function(){
  function visible(node){
    try {
      var style = window.getComputedStyle(node);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      var rect = node.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return false;
    } catch (e) {
      return false;
    }
    return true;
  }
  var loginBtn = document.querySelector('#login');
  if (loginBtn && visible(loginBtn)) return 'NO';
  var user = document.querySelector('#username');
  if (user && visible(user)) return 'NO';
  var href = String(location.href || '').toLowerCase();
  if (href.indexOf('/cas/login') !== -1) return 'NO';
  return 'YES';
})()
"""

# 仍停留在 CAS 登录表单时不应发起 logout（失败未进站、旧壳仍会调 logout）
_SHOULD_LOGOUT_SCRIPT = r"""
(function(){
  var loginBtn = document.querySelector('#login');
  var user = document.querySelector('#username');
  if (loginBtn && user) {
    var style = window.getComputedStyle(loginBtn);
    var rect = loginBtn.getBoundingClientRect();
    if (style.display !== 'none' && style.visibility !== 'hidden' &&
        rect.width > 0 && rect.height > 0) {
      return 'SKIP_LOGIN_FORM';
    }
  }
  var href = String(location.href || '').toLowerCase();
  if (href.indexOf('/cas/login') !== -1) return 'SKIP_CAS_LOGIN';
  return 'OK';
})()
"""

_last_hard_fail_hint = ""

_CAPTCHA_ERR_SCRIPT = r"""
var nodes = document.querySelectorAll('#msg_js, .alert, .help-inline, .control-group.error, .error, .jbox-content');
for(var i=0;i<nodes.length;i++){
  var text = (nodes[i].textContent || '').replace(/\s+/g, ' ').trim();
  if(text.indexOf('验证码') !== -1 &&
     (text.indexOf('错误') !== -1 ||
      text.indexOf('不正确') !== -1 ||
      text.indexOf('有误') !== -1 ||
      text.indexOf('失败') !== -1 ||
      text.indexOf('无效') !== -1 ||
      text.indexOf('不匹配') !== -1)){
    return 'YES';
  }
}
return 'NO';
"""

_PASSWORD_CHANGE_PRESENT_SCRIPT = r"""
var form = document.querySelector('#inputForm[action*="editpassword"], form[action*="editpassword"]');
if (!form) return 'NO';
var oldPassword = form.querySelector('#oldPassword');
var newPassword = form.querySelector('#newPassword');
var passwordConfirm = form.querySelector('#passwordConfirm');
if (!oldPassword || !newPassword || !passwordConfirm) return 'NO';
var style = window.getComputedStyle(form);
var rect = form.getBoundingClientRect();
return style.display !== 'none' && style.visibility !== 'hidden' &&
       rect.width > 0 && rect.height > 0 ? 'YES' : 'NO';
"""

_ORG_CHOICE_PRESENT_SCRIPT = r"""
var code = String(arguments[0] || '');
var selectors = 'a,button,[role="button"],[role="menuitem"],[data-org-code],[data-orgcode],[onclick],li';
var nodes = document.querySelectorAll(selectors);
function visible(node) {
  var style = window.getComputedStyle(node);
  var rect = node.getBoundingClientRect();
  return style.display !== 'none' && style.visibility !== 'hidden' &&
         rect.width > 0 && rect.height > 0;
}
function containsCode(node) {
  var values = [
    node.textContent,
    node.getAttribute('data-org-code'),
    node.getAttribute('data-orgcode'),
    node.getAttribute('value'),
    node.getAttribute('href'),
    node.getAttribute('onclick')
  ];
  return values.join(' ').replace(/\s+/g, ' ').indexOf(code) !== -1;
}
for (var i = 0; i < nodes.length; i++) {
  if (visible(nodes[i]) && containsCode(nodes[i])) return 'YES';
}
return 'NO';
"""

_ORG_CLICK_SCRIPT = r"""
var code = String(arguments[0] || '');
var selectors = 'a,button,[role="button"],[role="menuitem"],[data-org-code],[data-orgcode],[onclick],li';
var nodes = document.querySelectorAll(selectors);
function visible(node) {
  var style = window.getComputedStyle(node);
  var rect = node.getBoundingClientRect();
  return style.display !== 'none' && style.visibility !== 'hidden' &&
         rect.width > 0 && rect.height > 0;
}
function containsCode(node) {
  var values = [
    node.textContent,
    node.getAttribute('data-org-code'),
    node.getAttribute('data-orgcode'),
    node.getAttribute('value'),
    node.getAttribute('href'),
    node.getAttribute('onclick')
  ];
  return values.join(' ').replace(/\s+/g, ' ').indexOf(code) !== -1;
}
function clickableNode(node) {
  var child = node.querySelector('a,button,[role="button"],[role="menuitem"]');
  if (child && visible(child) && containsCode(child)) return child;
  return node;
}
for (var i = 0; i < nodes.length; i++) {
  var node = nodes[i];
  if (!visible(node) || !containsCode(node)) continue;
  node = clickableNode(node);
  try {
    node.scrollIntoView({block: 'center', inline: 'center'});
  } catch (e) {}
  try {
    node.focus();
  } catch (e) {}
  if (typeof node.click === 'function') {
    node.click();
    return 'OK';
  }
  node.dispatchEvent(new MouseEvent('click', {
    bubbles: true, cancelable: true, view: window
  }));
  return 'OK';
}
return 'NO';
"""

_ORG_SELECTED_SCRIPT = r"""
var code = String(arguments[0] || '');
var node = document.querySelector('#orgCode');
if (!node) return 'NO';
var values = [
  node.textContent,
  node.value,
  node.getAttribute('value'),
  node.getAttribute('data-org-code'),
  node.getAttribute('data-orgcode')
];
return values.join(' ').replace(/\s+/g, ' ').indexOf(code) !== -1 ? 'YES' : 'NO';
"""

def login_fill_credentials(username, password):
    """在登录页填充用户名(#username)与密码(#password)，返回 {u,p} JSON 状态。"""
    return _web().execute_script(_FILL_SCRIPT, username or '', password or '')


def _write_captcha_bytes(raw: bytes, *, ext: str) -> str:
    os.makedirs(_CAPTCHA_TEMP_DIR, exist_ok=True)
    path = os.path.join(
        _CAPTCHA_TEMP_DIR,
        "login_captcha_%d%s" % (int(time.time() * 1000), ext),
    )
    with open(path, "wb") as handle:
        handle.write(raw)
    return path


def _captcha_via_canvas_copy():
    """把当前已显示的 ``#sec_code img`` 按自然尺寸画到 canvas 导出 PNG；失败返回 None。

    不请求 ``captcha.jpg``，避免二次拉取导致服务端换图。
    """
    try:
        result = _web().execute_script(_CAPTCHA_CANVAS_SCRIPT)
    except Exception as exc:
        slog.warning("验证码 canvas 拷贝脚本失败: %s", exc)
        return None
    text = str(result or "")
    if not text or text.startswith("ERR:"):
        slog.warning("验证码 canvas 拷贝失败: %s", text or "(empty)")
        return None
    marker = "base64,"
    idx = text.find(marker)
    if idx < 0:
        slog.warning("验证码 canvas 返回非 dataURL")
        return None
    try:
        raw = base64.b64decode(text[idx + len(marker) :])
    except Exception as exc:
        slog.warning("验证码 canvas base64 解码失败: %s", exc)
        return None
    if not raw:
        slog.warning("验证码 canvas 得到空内容")
        return None
    path = _write_captcha_bytes(raw, ext=".png")
    slog.info("验证码已 canvas 拷贝落盘: %s bytes=%d", path, len(raw))
    return path


def login_captcha_to_temp():
    """取验证码图到临时文件，供 ``universal_validate`` 使用。

    优先 canvas 拷贝当前 img 自然像素（不刷新、少受缩放影响）；失败再回退元素截图。
    """
    path = _captcha_via_canvas_copy()
    if path:
        return path
    slog.warning("验证码改用元素截图兜底")
    return _web().save_element_as_image_file(
        selector='//*[@id="sec_code"]/img',
        file_name='login_captcha',
        folder=_CAPTCHA_TEMP_DIR,
    )


def login_fill_security(value):
    """在登录页填充验证码(#security)。"""
    return _web().execute_script(_SECURITY_SCRIPT, value or '')


def login_click():
    """点击登录按钮(#login)。"""
    return _web().execute_script(_CLICK_LOGIN_SCRIPT)


def login_force_offline_present():
    """判断页面是否出现『强制下线』按钮。"""
    return _web().execute_script(_FORCE_OFFLINE_PRESENT_SCRIPT) == 'YES'


def login_click_force_offline():
    """点击『强制下线』按钮（若存在）。"""
    return _web().execute_script(_FORCE_OFFLINE_CLICK_SCRIPT)


def _msg_js_text() -> str:
    try:
        return str(_web().execute_script(_MSG_JS_TEXT_SCRIPT) or "").strip()
    except Exception:
        return ""


def _visible_login_error_payload():
    """读取可见登录提示，返回 ``(msg_js_text, texts)``。"""
    try:
        raw = _web().execute_script(_LOGIN_ERROR_TEXT_SCRIPT)
    except Exception as exc:
        slog.warning("读取可见登录错误提示失败: %s", exc)
        return "", []
    if not raw:
        return "", []
    try:
        data = json.loads(raw)
    except Exception:
        return str(raw).strip(), []
    if not isinstance(data, dict):
        return "", []
    msg_js = str(data.get("msg_js") or "").strip()
    texts = [
        str(item).strip()
        for item in (data.get("texts") or [])
        if str(item or "").strip()
    ]
    return msg_js, texts


def _detect_login_error():
    """检测当前页面错误提示，返回 ``(status, text)``；无错误返回 ``("", "")``。"""
    msg_js, texts = _visible_login_error_payload()
    status, matched = classify_login_texts(texts)
    if status:
        return status, matched
    if msg_js:
        # #msg_js 有可见文本但未命中已知规则：保留原文，交给上层按未知错误展示。
        return "unknown_error", msg_js
    return "", ""


def _post_login_page_present() -> bool:
    """判断提交登录后是否已离开 CAS 登录表单。"""
    try:
        return _web().execute_script(_POST_LOGIN_PAGE_SCRIPT) == "YES"
    except Exception as exc:
        slog.warning("判断是否离开 CAS 登录页失败: %s", exc)
        return False


_LOGIN_STATUS_FALLBACK = {
    "password_change_required": "登录后需修改密码，请人工处理后重试",
    "fail": "登录未成功：验证码重试用尽或未检测到目标机构",
    "hard_fail": "登录失败（页面未返回具体提示）",
}


def login_status_detail(status: str) -> str:
    """将 login() 返回的状态转为可展示的失败说明（含 #msg_js 原文）。"""
    code = (status or "").strip()
    if code == "hard_fail" and _last_hard_fail_hint:
        return _last_hard_fail_hint
    return _LOGIN_STATUS_FALLBACK.get(code) or code or "unknown"


def raise_login_failed(status: str) -> None:
    """将 login() 非 success 状态转为 ``LoginError``（由 execute_step / run_guard 收口）。"""
    from sudi_rpa.errors import LoginError

    st = (status or "").strip() or "hard_fail"
    if st == "password_change_required":
        code = "password_change_required"
    else:
        code = "login_failed"
    raise LoginError(login_status_detail(st), status=st, code=code)


def login_failure_outcome(
    status: str,
    *,
    start_date: str = "",
    end_date: str = "",
    work_dir: str = "",
) -> dict:
    """登录未成功时的 outcome 片段（兼容旧路径；推荐场景直接 raise_login_failed）。"""
    st = (status or "").strip()
    if st == "password_change_required":
        code = "password_change_required"
    else:
        code = "login_failed"
    out = {
        "ok": False,
        "code": code,
        "message": login_status_detail(st),
        "error_type": "LoginFailed",
        "login_status": st,
    }
    if start_date:
        out["start_date"] = start_date
    if end_date:
        out["end_date"] = end_date
    if work_dir:
        out["work_dir"] = work_dir
    return out


def login_msg_error_present():
    """判断登录失败提示元素 #msg_js 是否出现。"""
    return _web().execute_script(_MSG_JS_SCRIPT) == 'YES'


def login_captcha_error_present():
    """判断是否出现明确的验证码错误提示（用于验证码重试）。"""
    return _web().execute_script(_CAPTCHA_ERR_SCRIPT) == 'YES'


def login_password_change_present():
    """判断登录后是否进入强制修改密码页。"""
    return _web().execute_script(_PASSWORD_CHANGE_PRESENT_SCRIPT) == 'YES'


def _resolve_org_code(org_code):
    """解析目标机构代码：空值回退默认机构，保留前导零。"""
    value = str(org_code or '').strip()
    return value or DEFAULT_ORG_CODE


def login_org_present(org_code=None):
    """判断机构选择页是否出现目标机构选项。"""
    target_org_code = _resolve_org_code(org_code)
    return _web().execute_script(
        _ORG_CHOICE_PRESENT_SCRIPT,
        target_org_code,
    ) == 'YES'


def login_click_org(org_code=None):
    """点击目标机构选项，优先点击可见的实际交互节点。"""
    target_org_code = _resolve_org_code(org_code)
    return _web().execute_script(_ORG_CLICK_SCRIPT, target_org_code)


def login_org_selected(org_code=None):
    """判断进入首页后目标机构代码是否已生效。"""
    target_org_code = _resolve_org_code(org_code)
    return _web().execute_script(_ORG_SELECTED_SCRIPT, target_org_code) == 'YES'


def _normalize_captcha(value):
    """规范化验证码：OCR 将字母 o/O 误识别为验证码数字 0 时进行替换。"""
    return (value or '').strip().replace('o', '0').replace('O', '0')


def _captcha_is_valid(value):
    """验证码必须是 4 位 ASCII 数字。"""
    return len(value) == 4 and all(char in '0123456789' for char in value)


def login(username, password, org_code=None):
    """在已打开的登录页内完成全部登录操作与结果判断，供流程开浏览器后单点调用。

    一次性封装：填充凭据、当前登录页验证码最多5次重试、强制下线处理、
    #msg_js 硬失败检测、修改密码页识别、目标机构检测与点击。

    返回状态字符串（自定义模块不得使用 core.flow，失败标记/抛出由流程统一处理）：
    - 'success'  已检测到机构并点击，登录成功；
    - 'hard_fail' 出现 #msg_js 登录失败提示，应整体终止（流程据此 mark_failure + raise）；
    - 'password_change_required' 登录后出现修改密码页，需人工完成密码修改；
    - 'fail'     本次未能确认登录成功，可重开浏览器整页重试。
    """
    global _last_hard_fail_hint
    _last_hard_fail_hint = ""
    slog.info('登录开始：username=%s', username)
    # 流程注册参数通过 glv 传入；login() 的显式参数仅供直接调用兼容使用。
    # 未注册或传空时统一回退默认机构代码，保留传入值的前导零。
    target_org_code = _resolve_org_code(org_code)
    slog.info('登录目标机构：org_code=%s', target_org_code)
    login_fill_credentials(username=username, password=password)
    slog.info('登录凭据已填充，开始验证码识别')
    time.sleep(1)
    for attempt_count in range(1, _CAPTCHA_ATTEMPTS_PER_PAGE + 1):
        slog.info('登录尝试：attempt=%d/%d',
                    attempt_count, _CAPTCHA_ATTEMPTS_PER_PAGE)
        captcha_path = login_captcha_to_temp()
        res = _normalize_captcha(universal_validate(img_path=captcha_path))
        slog.info('验证码识别完成：attempt=%d/%d valid=%s',
                    attempt_count, _CAPTCHA_ATTEMPTS_PER_PAGE, _captcha_is_valid(res))
        # 验证码识别结果前置校验：规范化后必须恰好为 4 位数字。
        # 判定不通过则重新截图 + 重新识别（复用 login_captcha_to_temp / universal_validate，
        # 不新增第三方依赖、不做“刷新验证码图片”式页面交互），最多重识别 3 次（单次提交最多 4 次识别调用）。
        if not _captcha_is_valid(res):
            retry_count = 0
            while retry_count < 3 and not _captcha_is_valid(res):
                captcha_path = login_captcha_to_temp()
                res = _normalize_captcha(universal_validate(img_path=captcha_path))
                retry_count += 1
            slog.info('验证码重识别完成：attempt=%d/%d retries=%d valid=%s',
                        attempt_count, _CAPTCHA_ATTEMPTS_PER_PAGE,
                        retry_count, _captcha_is_valid(res))
        # 重识别后仍非 4 位数字：放弃本次提交（不填码、不点击登录），continue 进入外层下一轮。
        if not _captcha_is_valid(res):
            slog.warning('验证码仍无效：放弃本次登录提交')
            continue
        login_fill_security(value=res)
        slog.info('验证码已填充，提交登录')
        time.sleep(1)
        login_click()
        time.sleep(1)
        if login_force_offline_present():
            slog.warning('检测到强制下线提示，执行强制下线')
            login_click_force_offline()
            time.sleep(1)
        if login_captcha_error_present():
            slog.warning('登录未通过：验证码错误，进入下一次尝试')
            continue
        if login_msg_error_present():
            _last_hard_fail_hint = _msg_js_text() or "检测到 msg_js 错误提示（无文本）"
            slog.error("登录失败：%s", _last_hard_fail_hint)
            return 'hard_fail'
        else:
            slog.info('登录提交完成：未检测到验证码错误')
            break
    else:
        slog.error('当前登录页连续%d次验证码处理失败，交由外层重开浏览器',
                     _CAPTCHA_ATTEMPTS_PER_PAGE)
        return 'fail'

    # 登录提交后页面可能还在跳转，先给机构选择页/首页留出加载时间。
    org_state = 'none'
    for _ in range(_ORG_WAIT_ATTEMPTS):
        # 修改密码页可能在机构选择页之前出现。该页面需要明确的新密码，
        # 当前流程不自动改密，必须先返回专用状态，避免误点机构或反复重登。
        if login_password_change_present():
            slog.warning('登录后检测到修改密码页：等待人工完成密码修改')
            return 'password_change_required'
        if login_org_selected(target_org_code):
            org_state = 'selected'
            break
        if login_org_present(target_org_code):
            org_state = 'choice'
            break
        time.sleep(0.5)

    if org_state == 'selected':
        slog.info('登录成功：机构%s已经生效', target_org_code)
        return 'success'
    if org_state == 'choice':
        for click_attempt in range(1, _ORG_CLICK_ATTEMPTS + 1):
            click_result = login_click_org(target_org_code)
            if click_result == 'OK':
                for _ in range(_ORG_WAIT_ATTEMPTS):
                    if login_org_selected(target_org_code):
                        slog.info('登录成功：已选择并确认机构%s', target_org_code)
                        return 'success'
                    time.sleep(0.5)
            slog.warning('机构%s点击未确认生效：attempt=%d/%d result=%s',
                           target_org_code, click_attempt, _ORG_CLICK_ATTEMPTS,
                           click_result)
            time.sleep(0.5)
        slog.error('机构%s点击后未确认生效', target_org_code)
        return 'fail'
    slog.error('登录失败：未检测到目标机构')
    return 'fail'


def probe_login(username, password, org_code=None):
    """结构化登录探测，供账密检测等需要区分失败原因的场景使用。

    ``org_code`` 为空时只确认能否通过认证（不要求匹配某个机构）；提供时在认证
    成功后继续校验目标机构是否可选并生效。不改变 ``login()`` 的既有返回契约。

    返回 dict，关键字段：
      status: success / invalid_credentials / account_locked / account_disabled /
              password_change_required / password_expired / org_not_available /
              captcha_failed / unknown_error / fail
      ok: 仅 status == "success" 时为 True
      message / raw_message: 展示原因与平台原文（若平台有提示）
      authenticated: 是否已通过认证（改密页、登录后页面均算通过）
      org_checked / org_ok / org_code: 机构校验情况
      stage: credentials / captcha / post_login / org
      captcha_attempts: 实际提交登录的次数

    只对验证码错误重试；出现密码错误、账号锁定等提示立即返回，不重复提交凭据。
    """
    target_org_code = str(org_code or "").strip()
    check_org = bool(target_org_code)
    result = {
        "status": "fail",
        "ok": False,
        "message": "",
        "raw_message": "",
        "stage": "credentials",
        "authenticated": False,
        "org_checked": check_org,
        "org_code": target_org_code,
        "org_ok": None,
        "captcha_attempts": 0,
    }
    submitted = 0

    def _finish(
        status,
        message="",
        *,
        raw_message="",
        stage="credentials",
        authenticated=False,
        org_ok=None,
        ok=False,
    ):
        result.update(
            {
                "status": status,
                "ok": bool(ok),
                "message": str(message or ""),
                "raw_message": str(raw_message or ""),
                "stage": stage,
                "authenticated": bool(authenticated),
                "org_ok": org_ok,
                "captcha_attempts": submitted,
            }
        )
        return result

    slog.info(
        "登录探测开始：username=%s org_code=%s",
        username,
        target_org_code or "(不校验机构)",
    )
    login_fill_credentials(username=username, password=password)
    slog.info("登录凭据已填充，开始验证码识别")
    time.sleep(1)
    for attempt_count in range(1, _CAPTCHA_ATTEMPTS_PER_PAGE + 1):
        slog.info(
            "登录探测尝试：attempt=%d/%d",
            attempt_count,
            _CAPTCHA_ATTEMPTS_PER_PAGE,
        )
        captcha_path = login_captcha_to_temp()
        res = _normalize_captcha(universal_validate(img_path=captcha_path))
        if not _captcha_is_valid(res):
            retry_count = 0
            while retry_count < 3 and not _captcha_is_valid(res):
                captcha_path = login_captcha_to_temp()
                res = _normalize_captcha(universal_validate(img_path=captcha_path))
                retry_count += 1
        if not _captcha_is_valid(res):
            slog.warning("登录探测：验证码仍无效，放弃本次提交")
            continue
        login_fill_security(value=res)
        time.sleep(1)
        login_click()
        submitted += 1
        time.sleep(1)
        if login_force_offline_present():
            slog.warning("登录探测：检测到强制下线提示，执行强制下线")
            login_click_force_offline()
            time.sleep(1)
        if login_password_change_present():
            slog.warning("登录探测：登录后需修改密码")
            return _finish(
                "password_change_required",
                "登录后需修改密码",
                stage="post_login",
                authenticated=True,
            )
        err_status, err_text = _detect_login_error()
        if err_status == "captcha_error":
            slog.warning("登录探测：验证码错误，进入下一次尝试")
            continue
        if err_status:
            if err_status == "password_change_required":
                return _finish(
                    err_status,
                    err_text or "登录后需修改密码",
                    raw_message=err_text,
                    stage="post_login",
                    authenticated=True,
                )
            slog.error("登录探测被拒绝：status=%s message=%s", err_status, err_text)
            return _finish(
                err_status,
                err_text or err_status,
                raw_message=err_text,
            )
        slog.info("登录探测：未检测到错误提示")
        break
    else:
        return _finish(
            "captcha_failed",
            "验证码处理失败，未能完成登录判定",
            stage="captcha",
        )

    # 登录提交后等待页面跳转，同时持续检查修改密码页、错误提示与机构页。
    org_state = "none"
    post_login_seen = False
    for _ in range(_ORG_WAIT_ATTEMPTS):
        if login_password_change_present():
            slog.warning("登录探测：登录后检测到修改密码页")
            return _finish(
                "password_change_required",
                "登录后需修改密码",
                stage="post_login",
                authenticated=True,
            )
        err_status, err_text = _detect_login_error()
        if err_status and err_status != "captcha_error":
            if err_status == "password_change_required":
                return _finish(
                    err_status,
                    err_text or "登录后需修改密码",
                    raw_message=err_text,
                    stage="post_login",
                    authenticated=True,
                )
            return _finish(
                err_status,
                err_text or err_status,
                raw_message=err_text,
            )
        if check_org:
            if login_org_selected(target_org_code):
                slog.info("登录探测成功：机构%s已经生效", target_org_code)
                return _finish(
                    "success",
                    "登录成功",
                    stage="org",
                    authenticated=True,
                    org_ok=True,
                    ok=True,
                )
            if login_org_present(target_org_code):
                org_state = "choice"
                break
        if _post_login_page_present():
            post_login_seen = True
            if not check_org:
                slog.info("登录探测成功：已进入登录后页面（未校验机构）")
                return _finish(
                    "success",
                    "登录成功（未校验机构）",
                    stage="post_login",
                    authenticated=True,
                    ok=True,
                )
        time.sleep(0.5)

    if org_state == "choice":
        for click_attempt in range(1, _ORG_CLICK_ATTEMPTS + 1):
            click_result = login_click_org(target_org_code)
            if click_result == "OK":
                for _ in range(_ORG_WAIT_ATTEMPTS):
                    if login_password_change_present():
                        return _finish(
                            "password_change_required",
                            "登录后需修改密码",
                            stage="post_login",
                            authenticated=True,
                            org_ok=False,
                        )
                    if login_org_selected(target_org_code):
                        slog.info(
                            "登录探测成功：已选择并确认机构%s",
                            target_org_code,
                        )
                        return _finish(
                            "success",
                            "登录成功",
                            stage="org",
                            authenticated=True,
                            org_ok=True,
                            ok=True,
                        )
                    time.sleep(0.5)
            slog.warning(
                "机构%s点击未确认生效：attempt=%d/%d result=%s",
                target_org_code,
                click_attempt,
                _ORG_CLICK_ATTEMPTS,
                click_result,
            )
            time.sleep(0.5)
        return _finish(
            "org_not_available",
            "已登录，但机构%s选择未生效" % target_org_code,
            stage="org",
            authenticated=True,
            org_ok=False,
        )

    if check_org and post_login_seen:
        return _finish(
            "org_not_available",
            "已登录，但未找到目标机构%s" % target_org_code,
            stage="org",
            authenticated=True,
            org_ok=False,
        )
    if not check_org and post_login_seen:
        return _finish(
            "success",
            "登录成功（未校验机构）",
            stage="post_login",
            authenticated=True,
            ok=True,
        )
    return _finish(
        "fail",
        "登录结果未确认：提交后未检测到登录成功页面",
        stage="post_login",
    )


def logout():
    """退出登录：按当前页面主域名/IP 自动识别平台，兼容未更新的旧壳。

    若当前页面属于 CRM / 服质平台，则直接转派对应平台注销，不再误走新一代 CAS 注销；
    若当前仍在 CAS 登录页（未进站），则跳过注销。返回 True 表示已发起注销。
    """
    try:
        from sudi_rpa.runner import detect_current_login_kind

        detected = detect_current_login_kind()
    except Exception:  # noqa: BLE001
        detected = ""
    if detected == "crm":
        from sudi_rpa.platforms.crm.login import logout as crm_logout

        slog.info("当前页面为 CRM，自动转派 CRM 注销")
        return bool(crm_logout())
    if detected == "quality_platform":
        from sudi_rpa.platforms.quality_platform.login import logout as qp_logout

        slog.info("当前页面为服质平台，自动转派服质注销")
        return bool(qp_logout())

    try:
        hint = str(_web().execute_script(_SHOULD_LOGOUT_SCRIPT) or "")
    except Exception as exc:
        slog.warning("注销前页面探测失败，继续尝试注销: %s", exc)
        hint = "OK"
    if hint.startswith("SKIP"):
        slog.info("当前未登录新一代（%s），跳过注销", hint)
        return False
    slog.info('注销开始')
    _web().open(_LOGOUT_URL)
    time.sleep(1)
    slog.info('注销完成')
    return True


def open_home(url: str = "") -> None:
    """打开新一代登录页（壳 OpenBrowser 后可再调，或业务侧打开）。"""
    target = (url or HOME_PAGE).strip() or HOME_PAGE
    client = _web()
    if hasattr(client, "open_url"):
        client.open_url(target)
    elif hasattr(client, "goto"):
        client.goto(target)
    else:
        raise RuntimeError("webClient 无 open_url/goto")
