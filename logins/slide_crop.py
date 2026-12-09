# -*- coding: utf-8 -*-
from __future__ import annotations

import os

from PIL import Image


def crop_transparent_piece(input_path: str, output_path: str, alpha: int = 10) -> None:
    if not input_path:
        raise ValueError("滑块图路径为空（截图接口可能未返回路径）")
    if not os.path.isfile(input_path):
        raise FileNotFoundError("滑块图不存在: %s" % input_path)
    img = Image.open(input_path).convert("RGBA")
    alpha_ch = img.getchannel("A")
    mask = alpha_ch.point(lambda p: 255 if p > alpha else 0)
    bbox = mask.getbbox()
    if bbox is None:
        raise ValueError("图片中无透明区域: %s" % input_path)
    img.crop(bbox).save(output_path)