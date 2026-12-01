# -*- coding: utf-8 -*-
"""插件内置的三份表模板（只读）。

桌面版是把模板释放到 %APPDATA%\\Word工时对比\\templates\\ 再读；
插件里不能往插件目录/用户目录写运行数据（平台更新是整目录替换），
所以模板直接随包放在 wccore/data/ 下，用只读方式取路径。
"""
from __future__ import annotations

import os

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")

KINDS = {
    "alloc": "alloc.xlsx",    # GX研发人工费月分摊表
    "att": "att.xlsx",        # 600高新研发人员月考勤表（带工时占比列）
    "proj": "proj.xlsx",      # 601高新研发项目管理列表
}


def bundled_path(kind: str) -> str:
    name = KINDS.get(kind, "")
    return os.path.join(DATA_DIR, name) if name else ""


def path_of(kind: str) -> str:
    return bundled_path(kind)


def get(kind: str):
    """返回可用的模板路径；文件缺失返回 None（调用方负责报错）。"""
    p = bundled_path(kind)
    return p if p and os.path.exists(p) and os.path.getsize(p) > 0 else None


def status(kind: str) -> str:
    p = get(kind)
    return "内置模板（程序自带）" if p else "模板缺失"


def ensure_all() -> dict:
    return {k: get(k) for k in KINDS}
