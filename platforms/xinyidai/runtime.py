# -*- coding: utf-8 -*-
"""场景运行上下文：调度层注入 / 场景层读取的显式解耦接口。

背景：scenarios 子包曾直接 import 系统生成的运行时符号模块中的共享状态字典
读取流程参数「数据根目录」（base.scene_dir()、scenario107.default_template_dir()）。
本次解耦后 scenarios 不再依赖该系统运行时符号模块：运行上下文值由调度层
（execute_demand.py，保留该运行时依赖）在分派 handler 前显式写入本模块，
场景层经 get_root_dir() 读取，读写分离、边界清晰。

约定：
- 注入点：execute_demand() 与 plan_need_login() 每次调用开始时调用
  runtime.set_root_dir(流程参数「数据根目录」值)，覆盖上一轮运行残留值
  （与运行时共享状态字典"每次入口调用重新初始化、流程参数依次覆盖"语义一致）；
- 消费点：scenarios/base.py HandlerBase.scene_dir()、
  scenarios/scenario107.py default_template_dir()（盘点确认 scenarios 内原有
  共享状态字典读取仅「数据根目录」一个键）；
- 脱离 execute_demand 直接实例化/调用 handler 时须先 set_root_dir 注入，
  否则 get_root_dir() 返回 ''（与旧未传参行为等价：scene_dir 拼接出相对路径，
  default_template_dir 抛「数据根目录 为空」错误）。

本模块为纯运行上下文（模块级单例状态），不依赖系统运行时符号模块/流程控制对象。
"""

# 数据根目录（流程参数「数据根目录」本次运行值；'' = 未注入/为空）
_ROOT_DIR = ''


def set_root_dir(root_dir):
    """调度层注入：写入本次运行的数据根目录（覆盖上一轮运行残留值）。

    Args:
        root_dir: 流程参数「数据根目录」值（str；None/缺失按 '' 处理）。

    Returns:
        str: 实际写入的值。
    """
    global _ROOT_DIR
    _ROOT_DIR = root_dir or ''
    return _ROOT_DIR


def get_root_dir():
    """场景层读取：返回当前注入的数据根目录；未注入/为空返回 ''。"""
    return _ROOT_DIR


# 指标底表完整路径（流程参数「底表路径」本次运行值；'' = 未注入/为空）
_BASE_TABLE_PATH = ''


def set_base_table_path(base_table_path):
    """调度层注入：写入本次运行的指标底表完整路径（覆盖上一轮运行残留值）。

    Args:
        base_table_path: 流程参数「底表路径」值（str；None/缺失按 '' 处理）。

    Returns:
        str: 实际写入的值。
    """
    global _BASE_TABLE_PATH
    _BASE_TABLE_PATH = base_table_path or ''
    return _BASE_TABLE_PATH


def get_base_table_path():
    """场景层读取：返回当前注入的指标底表完整路径；未注入/为空返回 ''。"""
    return _BASE_TABLE_PATH