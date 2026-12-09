# -*- coding: utf-8 -*-
"""本地状态占位：按方案 §6.3 字段维护本地 status_<数据日期>.json，预留中控台 upsert 接口。

中控台当前不可达（登录接口异常），本阶段只写本地 status json，不实现真实中控台调用；
upsert_scene_status(...) 为桩实现，待环境恢复后接通真实 upsert（P4 本地占位）。
不写死任何未验证的中控台地址/API。

本地状态文件布局（方案 §6.2）：
    数据根目录 / <task_id 场景标识> / <数据日期> / status_<数据日期>.json
字段与方案 §6.3 中控台表 scene_task_status 对齐（唯一键 (task_id, data_date)）：
    task_id / data_date / run_date /
    ready_status / ready_time /
    download_status / download_time /
    process_status / process_time /
    mail_status / send_time /
    file_path / remark / update_time
"""

import datetime
import json
import os

from sudi_rpa import logger as slog
from sudi_rpa.platforms.xinyidai import runtime as _runtime

# §6.3 各组状态字段与其时间字段的对应关系（写状态时自动补时间）
_STATUS_TIME_KEYS = {
    'ready_status': 'ready_time',
    'download_status': 'download_time',
    'process_status': 'process_time',
    'mail_status': 'send_time',
}


def _now_str():
    """当前时间字符串 yyyy-MM-dd HH:MM:SS。"""
    return datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _today_str():
    """今天 yyyy-MM-dd（运行日期）。"""
    return datetime.datetime.now().strftime('%Y-%m-%d')


def _status_path(root_dir, task_id, data_date):
    """本地状态 json 路径：数据根目录/<task_id>/<数据日期>/status_<数据日期>.json。"""
    return os.path.join(root_dir, task_id, data_date, 'status_%s.json' % data_date)


def write_local_status(task_id, data_date, updates=None, root_dir=None):
    """把 §6.3 字段更新合并写入本地 status_<数据日期>.json（不存在则新建），返回完整状态 dict。

    Args:
        task_id: 场景标识（注册表 key）。
        data_date: 数据日期 yyyy-MM-dd。
        updates: 可选 dict；键支持 task_id/data_date/run_date/ready_status/ready_time/
            download_status/download_time/process_status/process_time/mail_status/send_time/
            file_path/remark/update_time；只写了状态键未写对应时间键时自动补当前时间。
        root_dir: 可选 数据根目录；缺省读 glv['数据根目录']。

    写语义：以 (task_id, data_date) 为行身份先读后合写，重复触发只更新本次变化的组，
    与方案 §6.3 中控台 scene_task_status 的唯一键与"先查后 upsert"语义对齐。
    """
    root_dir = root_dir if root_dir else _runtime.get_root_dir()
    updates = dict(updates or {})
    path = _status_path(root_dir, task_id, data_date)
    status = {}
    if os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                status = json.load(f)
        except (OSError, ValueError):
            status = {}
    if not isinstance(status, dict):
        status = {}
    status.setdefault('task_id', task_id)
    status.setdefault('data_date', data_date)
    status.setdefault('run_date', _today_str())
    status.update(updates)
    for status_key, time_key in _STATUS_TIME_KEYS.items():
        if status_key in status and not status.get(time_key):
            status[time_key] = _now_str()
    status['update_time'] = _now_str()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(status, f, ensure_ascii=False, indent=2)
    return status


def read_local_status(task_id, data_date, root_dir=None):
    """读取本地 status_<数据日期>.json；不存在或损坏返回空 dict。"""
    root_dir = root_dir if root_dir else _runtime.get_root_dir()
    path = _status_path(root_dir, task_id, data_date)
    if not os.path.exists(path):
        return {}
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def upsert_scene_status(status_row):
    """中控台 scene_task_status 按唯一键 (task_id, data_date) 先查后 upsert（桩实现）。

    中控台当前不可达（登录接口异常），待环境恢复后接通真实 upsert；
    本桩只记录日志并返回占位结果，不写死任何未验证的中控台地址/API。
    接入真实实现时按 §6.3 字段与唯一键先查后 upsert；字段长度等建表细节按中控台约束收敛。

    Args:
        status_row: dict，§6.3 字段（task_id/data_date/run_date/ready_status/ready_time/
            download_status/download_time/process_status/process_time/mail_status/send_time/
            file_path/remark/update_time）。

    Returns:
        dict: 桩占位结果，恒为 {'success': False, 'code': '中控台不可达',
              'msg': '桩实现：待环境恢复后接通真实 upsert'}。
    """
    slog.info('upsert_scene_status 桩调用（中控台不可达，未落真实表）：%s', status_row)
    return {
        'success': False,
        'code': '中控台不可达',
        'msg': '桩实现：待环境恢复后接通真实 upsert',
    }