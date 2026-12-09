# -*- coding: utf-8 -*-
"""各业务系统登录（一系统一子模块）。"""

__all__ = ["quality_platform"]


def __getattr__(name: str):
    if name == "quality_platform":
        from . import quality_platform as mod

        return mod
    raise AttributeError(name)
