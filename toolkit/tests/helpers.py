# -*- coding: utf-8 -*-
"""测试辅助：在被测仓库内创建临时目录。

不用 ``tempfile.TemporaryDirectory()`` 是因为当前沙箱只允许写工作区，
系统临时目录会报 ``PermissionError``。
"""
from __future__ import annotations

import contextlib
import os
import shutil
import uuid

_HERE = os.path.dirname(os.path.abspath(__file__))
TMP_ROOT = os.path.join(_HERE, ".tmp")


@contextlib.contextmanager
def temp_dir(prefix: str = "case"):
    os.makedirs(TMP_ROOT, exist_ok=True)
    path = os.path.join(TMP_ROOT, f"{prefix}_{uuid.uuid4().hex[:8]}")
    os.makedirs(path, exist_ok=True)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)
