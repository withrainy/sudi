# -*- coding: utf-8 -*-
"""通用 HTTP 下载助手：在已登录页面内用 webClient.execute_script 发起同源 fetch 直连下载。

方案：页面内 fetch 直连（webClient.execute_script 同源请求，自动带 Cookie、免证书）。
由于 execute_script 是同步桥接（不能把用户脚本中的 Promise 返回给 Python 侧），
下载采用“异步启动 + 轮询取回”：
- 启动脚本重置页面固定槽位 window.__rpa_dl=null，再发起 fetch，完成后把响应体
  base64 写回槽位（异常写 'FETCH_ERROR:<错误文本>'）；
- Python 侧按固定间隔轮询槽位，直到取到结果、失败或超时。
供 107 等下载流程复用。
"""

import base64
import binascii
import os
import time
from urllib.parse import urlencode

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai.const import SERVER_BASE

# 服务基址：唯一写 IP 的地方，其它 URL 都通过它拼接（不把 IP 写死在每条 URL 中）

# 槽位轮询间隔（秒）
_FETCH_POLL_INTERVAL = 0.5
# 槽位轮询总超时（秒）
_FETCH_TIMEOUT = 120
# 页面结果槽位：尚未完成为 null，完成后为 base64 字符串或 'FETCH_ERROR:...'
_FETCH_SLOT = 'window.__rpa_dl'

# 下载接口可能返回真实 CDFV2 .xls、OOXML ZIP 或含表格的 HTML 伪 .xls；
# 接受的格式与下游 XlsReader 的读取能力保持一致，同时保留 ZIP/PDF 下载支持。
_OLE2_SIGNATURE = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
_ZIP_SIGNATURES = (b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08')
_PDF_SIGNATURE = b'%PDF-'


class DownloadResponseError(ValueError):
    """接口返回的内容不是目标下载文件（例如会话失效后返回登录页）。"""


def _looks_like_html(data):
    """判断响应是否为 HTML 页面，兼容页面前导空白/UTF-8 BOM。"""
    probe = data[:4096].decode('utf-8-sig', errors='ignore')
    probe = probe.lstrip().lower()
    return probe.startswith(('<!doctype html', '<html'))


def _looks_like_html_table(data):
    """识别 Excel 导出接口返回的 HTML 表格（HTML 伪 .xls）。"""
    return _looks_like_html(data) and b'<table' in data.lower()


def _describe_download_data(data):
    """返回不泄露完整响应内容的下载响应摘要，便于定位格式错误。"""
    stripped = data.lstrip()
    lowered = stripped[:4096].lower()
    if data.startswith(_OLE2_SIGNATURE):
        response_type = 'CDFV2/OLE2 Excel'
    elif data.startswith(_ZIP_SIGNATURES):
        response_type = 'ZIP/OOXML Excel'
    elif _looks_like_html_table(data):
        response_type = 'HTML table（伪 XLS）'
    elif _looks_like_html(data):
        response_type = 'HTML 页面'
    elif lowered.startswith((b'{', b'[')):
        response_type = 'JSON/文本'
    elif lowered.startswith(b'<?xml') or lowered.startswith(b'<'):
        response_type = 'XML/HTML 片段'
    else:
        response_type = '未知二进制/文本'

    preview = data[:160].decode('utf-8-sig', errors='replace')
    preview = ' '.join(preview.split())
    preview = ''.join(
        char if char.isprintable() else '.'
        for char in preview
    )[:120]
    return (
        'type=%s bytes=%d magic=%s preview=%r'
        % (response_type, len(data), data[:16].hex(' '), preview)
    )


def _file_contains_html_table(file_path):
    """流式检查 HTML 文件是否包含表格，避免读取大文件到内存。"""
    marker = b'<table'
    with open(file_path, 'rb') as stream:
        prefix = stream.read(4096)
        if not _looks_like_html(prefix):
            return False
        stream.seek(0)
        overlap = b''
        while True:
            chunk = stream.read(65536)
            if not chunk:
                return False
            probe = (overlap + chunk).lower()
            if marker in probe:
                return True
            overlap = probe[-(len(marker) - 1):]


def _validate_download_data(file_path, data):
    """校验下载响应，并接受下游 XlsReader 可读取的 .xls 内容格式。"""
    if not data:
        raise DownloadResponseError('下载返回为空，不落盘')

    extension = os.path.splitext(file_path)[1].lower()
    if extension == '.xls':
        # XlsReader 支持真 .xls、OOXML ZIP（常见伪 .xls）和 table2excel HTML。
        if (data.startswith(_OLE2_SIGNATURE)
                or data.startswith(b'PK\x03\x04')
                or _looks_like_html_table(data)):
            return
        if _looks_like_html(data):
            raise DownloadResponseError(
                '下载响应是 HTML 页面但未检测到可读取的数据表，疑似登录页或错误页，不落盘：%s'
                '；%s' % (file_path, _describe_download_data(data)))
        raise DownloadResponseError(
            '下载响应不是可识别的 Excel 文件（支持 CDFV2、OOXML ZIP、表格 HTML），'
            '不落盘：%s；%s' % (file_path, _describe_download_data(data)))

    if _looks_like_html(data):
        raise DownloadResponseError(
            '下载响应是 HTML 页面，疑似登录状态已失效并返回登录页，不落盘：%s'
            '；%s' % (file_path, _describe_download_data(data)))

    if extension in ('.xlsx', '.xlsm', '.zip') and not data.startswith(_ZIP_SIGNATURES):
        raise DownloadResponseError(
            '下载响应不是有效的 ZIP/OOXML 文件，不落盘：%s；%s'
            % (file_path, _describe_download_data(data)))
    if extension == '.pdf' and not data.startswith(_PDF_SIGNATURE):
        raise DownloadResponseError(
            '下载响应不是有效的 PDF 文件，不落盘：%s；%s'
            % (file_path, _describe_download_data(data)))


def is_valid_download_file(file_path):
    """检查已落盘文件是否仍是有效下载文件。

    下载目录可能遗留旧版本写入的登录 HTML；各场景用此函数判断“已存在”，
    这样无效文件会被当成缺失文件重新下载，而不会被 downloaded.flag 或增量逻辑跳过。
    """
    if not os.path.isfile(file_path):
        return False
    try:
        with open(file_path, 'rb') as stream:
            data = stream.read(4096)
        if (os.path.splitext(file_path)[1].lower() == '.xls'
                and _looks_like_html(data)):
            return _file_contains_html_table(file_path)
        _validate_download_data(file_path, data)
    except (OSError, DownloadResponseError):
        return False
    return True

# JS：将 ArrayBuffer 按字节分段 btoa 转 base64（避免一次 btoa 的二进制串过长/文本编码问题）
_BYTES_TO_BASE64_JS = r"""
function bytesToBase64(bytes) {
    var CHUNK = 0x8000; // 32KB
    var binary = '';
    for (var i = 0; i < bytes.length; i += CHUNK) {
        binary += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
    }
    return btoa(binary);
}
"""


def _build_headers_js(headers):
    """把 Python dict 渲染成 JS 对象字面量（如 {Content-Type:...}）。"""
    if not headers:
        return '{}'
    items = ','.join('"%s":"%s"' % (k, v) for k, v in headers.items())
    return '{' + items + '}'


def _fetch_script(url, method, body, headers_js):
    """构造“启动 + 写回槽位”脚本：先重置 window.__rpa_dl=null，再发起同源 fetch。

    fetch 成功后将响应体 base64 写入 window.__rpa_dl，异常则写入
    'FETCH_ERROR:<错误文本>'（槽位以字符串区分“未完成 null”与“完成但结果为空”）。
    脚本本身同步返回即可（桥接侧拿到 None 属预期，不依赖其返回值），
    结果由 page_request 轮询槽位取回。
    """
    options = '{"method":"%s","headers":%s' % (method, headers_js)
    if body is not None:
        options += ',"body":"%s"' % body
    options += '}'
    script = (
        _FETCH_SLOT + '=null;'
        + _BYTES_TO_BASE64_JS
        + '\n'
        + '(async function(){try{'
        + 'var resp=await fetch("%s",%s);' % (url, options)
        + 'if(!resp.ok){throw new Error("HTTP "+resp.status);}'
        + 'var buf=await resp.arrayBuffer();'
        + _FETCH_SLOT + '=bytesToBase64(new Uint8Array(buf));'
        + '}catch(e){'
        + _FETCH_SLOT + '="FETCH_ERROR:"+String(e&&e.message||e);'
        + '}})();'
    )
    return script


def page_request(
    method='GET',
    path='',
    params=None,
    form=None,
    headers=None,
    *,
    fetch_timeout=None,
):
    """在已登录页面发起同源 fetch，轮询槽位取回响应体 base64。

    启动脚本在页面内发起 fetch 并把结果写入 window.__rpa_dl，
    本函数以 _FETCH_POLL_INTERVAL 间隔轮询取回，直到完成、失败或超时。

    Args:
        method: 'GET' 或 'POST'，默认 'GET'。
        path: 绝对相对路径（以 '/' 开头），如 '/kpi-web/a/.../exportCity'；
              或完整同源 URL（服务基址 + 相对路径）。
        params: 可选 dict，查询参数；GET 拼到 query，POST 也拼到 query。
        form: 可选 dict，仅 POST，作为 application/x-www-form-urlencoded body。
        headers: 可选 dict，附加请求头；用于需要复现页面 AJAX 头的接口。

    Returns:
        str: 响应体 base64。
    """
    # 延迟导入：文件格式校验和历史文件完整性判断不应依赖浏览器运行时，
    # 这样仅使用 is_valid_download_file 的报表场景也能正常加载公共模块。
    from packages.webdriver import webClient

    method = method.upper()
    url = path
    if params:
        sep = '&' if '?' in url else '?'
        # doseq=True 兼容多选表单：{'baseProductNo': ['11312', '11510']}
        # 会编码为 baseProductNo=11312&baseProductNo=11510；普通字符串参数行为不变。
        url = url + sep + urlencode(params, doseq=True)

    body = None
    request_headers = dict(headers or {})
    if method == 'POST' and form is not None:
        # 支持 HTML multi-select 的重复字段，同时保持原有 dict[str, str] 调用兼容。
        body = urlencode(form, doseq=True)
        request_headers.setdefault(
            'Content-Type', 'application/x-www-form-urlencoded')

    slog.info(
        f'页面请求开始：method={method} url={url} '
        f'form_fields={sorted(form.keys()) if form else []}')
    start_script = _fetch_script(
        url, method, body, _build_headers_js(request_headers))
    # 启动脚本本身同步返回，fetch 结果异步写入槽位
    webClient.execute_script(start_script)

    # 轮询取回：null 表示尚未完成；完成后为 base64 字符串或 'FETCH_ERROR:...'
    timeout_sec = int(fetch_timeout) if fetch_timeout is not None else _FETCH_TIMEOUT
    deadline = time.time() + timeout_sec
    while True:
        result = webClient.execute_script('return %s;' % _FETCH_SLOT)
        if result is not None and result != 'null':
            break
        if time.time() >= deadline:
            slog.error(
                f'页面请求超时：method={method} path={path} '
                f'timeout={timeout_sec}s')
            raise ValueError(
                '页面 fetch 下载超时：method=%s path=%s 超过 %ss 未返回'
                % (method, path, timeout_sec))
        time.sleep(_FETCH_POLL_INTERVAL)

    if isinstance(result, str) and result.startswith('FETCH_ERROR:'):
        slog.error(
            f'页面请求失败：method={method} path={path} '
            f'error={result[len("FETCH_ERROR:"):]}')
        raise ValueError(
            '页面 fetch 下载失败：method=%s path=%s 错误=%s'
            % (method, path, result[len('FETCH_ERROR:'):]))
    slog.info(
        f'页面请求完成：method={method} path={path} '
        f'response_base64_chars={len(result) if isinstance(result, str) else "unknown"}')
    return result


def save_file(file_path, base64_str):
    """校验响应后解码写盘，返回文件路径。

    登录状态失效时，平台常以 HTTP 200 返回登录 HTML；仅依赖 HTTP 状态码
    会把该页面误保存成 .xls。这里在写盘前统一识别并抛出下载失败异常，
    由各场景已有的重试逻辑接管。
    """
    slog.info(f'下载文件保存开始：{file_path}')
    if not isinstance(base64_str, str) or not base64_str:
        error = DownloadResponseError(
            '下载返回为空（页面 fetch 未完成或返回空），不落盘')
        slog.error(f'下载文件保存失败：{error}')
        raise error
    try:
        data = base64.b64decode(base64_str, validate=True)
    except (binascii.Error, ValueError) as exc:
        error = DownloadResponseError(
            '下载返回不是有效的 Base64 内容，不落盘：%s' % exc)
        slog.error(f'下载文件保存失败：{error}')
        raise error from exc
    slog.info(
        f'下载响应解码完成：path={file_path} '
        f'{_describe_download_data(data)}')
    try:
        _validate_download_data(file_path, data)
    except DownloadResponseError as exc:
        slog.error(f'下载文件校验失败：{exc}')
        raise
    parent = os.path.dirname(file_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(file_path, 'wb') as f:
        f.write(data)
    slog.info(f'下载文件保存成功：{file_path} bytes={len(data)}')
    return file_path
