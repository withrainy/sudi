# -*- coding: utf-8 -*-
"""寄递资费管理平台登录验证码：优先读 #imgVerify 的 data URI，失败再截图，再走 OCR。"""
from __future__ import annotations

import base64
import os
import tempfile
from typing import Any

import requests

from sudi_rpa import logger as slog
from sudi_rpa.platforms.ems_postage.const import OCR_HOST, OCR_PATH, OCR_TIMEOUT

CAPTCHA_SELECTOR = "#imgVerify"

JS_CAPTCHA_BASE64 = r"""
return (function () {
  var img = document.getElementById('imgVerify')
        || document.querySelector('img[src*="code"]')
        || document.querySelector('img[src*="captcha"]')
        || document.querySelector('img[alt*="验证码"]');
  if (!img) return {ok: false, reason: 'no_img'};

  var src = img.src || '';
  if (src.indexOf('data:') !== 0) {
    return {ok: false, reason: 'not_data_uri', src: src.slice(0, 160)};
  }
  var comma = src.indexOf(',');
  if (comma < 0) return {ok: false, reason: 'bad_data_uri'};

  var head = src.slice(5, comma);
  var semi = head.indexOf(';');
  var mime = semi > 0 ? head.slice(0, semi) : head;
  var imageType = mime.indexOf('/') > 0 ? mime.split('/')[1] : 'png';
  return {ok: true, via: 'src', b64: src.slice(comma + 1), image_type: imageType};
})();
"""


def _web():
    from packages.webdriver import webClient

    return webClient


def _captcha_dir() -> str:
    path = os.path.join(tempfile.gettempdir(), "rpa_captcha")
    os.makedirs(path, exist_ok=True)
    return path


def check_available(timeout: float = 5) -> dict[str, Any]:
    """登录前探一次 OCR 服务。"""
    try:
        response = requests.get(OCR_HOST, timeout=timeout)
        return {
            "success": True,
            "message": "OCR 服务可达（HTTP %s）" % response.status_code,
            "data": True,
        }
    except Exception as exc:  # noqa: BLE001
        return {
            "success": False,
            "message": "OCR 服务不可达 %s：%s" % (OCR_HOST, exc),
            "data": False,
        }


def _by_screenshot() -> dict[str, Any]:
    folder = _captcha_dir()
    try:
        path = _web().save_element_as_image_file(
            CAPTCHA_SELECTOR, "captcha.png", folder=folder
        )
    except Exception as exc:  # noqa: BLE001
        return {"success": False, "message": "验证码截图失败：%s" % exc, "data": None}

    if not path or not os.path.isfile(path) or os.path.getsize(path) == 0:
        return {
            "success": False,
            "message": "验证码截图没有有效文件：%s" % path,
            "data": None,
        }

    with open(path, "rb") as stream:
        return {
            "success": True,
            "message": "验证码取自截图（%s 字节）" % os.path.getsize(path),
            "data": {
                "b64": base64.b64encode(stream.read()).decode("utf-8"),
                "image_type": "png",
                "via": "screenshot",
            },
        }


def captcha_image() -> dict[str, Any]:
    try:
        result = _web().execute_script(JS_CAPTCHA_BASE64) or {}
    except Exception as exc:  # noqa: BLE001
        return {"success": False, "message": "读取验证码失败：%s" % exc, "data": None}

    if result.get("ok") and result.get("b64"):
        return {
            "success": True,
            "message": "验证码取自 img.src（%s）" % result.get("image_type"),
            "data": {
                "b64": result["b64"],
                "image_type": result.get("image_type") or "png",
                "via": "src",
            },
        }

    reason = result.get("reason")
    src = str(result.get("src") or "")
    slog.warning("img.src 不是 data URI（%s），退回截图：%s", reason, src)
    fallback = _by_screenshot()
    if not fallback["success"]:
        return {
            "success": False,
            "message": "取不到验证码：%s；截图也失败：%s"
            % (reason, fallback["message"]),
            "data": None,
        }
    return fallback


def universal_validate(
    image_base64: str,
    image_type: str = "png",
    number: int = 0,
    timeout: float = OCR_TIMEOUT,
) -> str:
    if not image_base64:
        return ""
    try:
        payload = {
            "image": image_base64,
            "image_type": image_type,
            "pri_id": "",
            "number": number,
        }
        response = requests.post(
            OCR_HOST + OCR_PATH, json=payload, timeout=timeout
        )
        response.raise_for_status()
        result = response.json()
        text = result.get("data", "")
        if isinstance(text, str):
            return text.strip()
        return str(text or "").strip()
    except Exception as exc:  # noqa: BLE001
        slog.warning("验证码识别失败：%s", exc)
        return ""


def read_captcha_text() -> tuple[str, str]:
    image = captcha_image()
    if not image["success"]:
        return "", str(image["message"])

    payload = image["data"] or {}
    text = universal_validate(
        image_base64=str(payload.get("b64") or ""),
        image_type=str(payload.get("image_type") or "png"),
    )
    if not text:
        return "", "OCR 没识别出内容（来源：%s）" % payload.get("via")
    return text, "识别出「%s」（来源：%s）" % (text, payload.get("via"))
