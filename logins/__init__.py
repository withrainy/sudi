# -*- coding: utf-8 -*-
"""各业务系统登录。

服质：``quality_platform``。新一代寄递：``sudi_rpa.platforms.xinyidai``（不放本目录，避免与服质混用）。
"""

__all__ = ["quality_platform"]


def __getattr__(name: str):
    if name == "quality_platform":
        from . import quality_platform as mod

        return mod
    raise AttributeError(name)
