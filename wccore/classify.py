# -*- coding: utf-8 -*-
"""按表头认 Excel 类型 —— 与桌面版 gui._xlsx_kind 同一套规则。

顺序很重要：先认更特殊的（费用分配查询表 → 项目管理表 → 考勤表），
否则“研发工时月汇总”这类标题会被误判成分摊表。
认不出来的走「通用表」，由 reconcile.parse_generic 自动找表头。
"""
from __future__ import annotations

import os

import openpyxl

KIND_LABEL = {
    "alloc": "原版·分摊表",
    "att": "原版·考勤表",
    "proj": "项目管理表",
    "query": "费用分配查询表",
    "generic": "通用表",
    "doc": "Word",
}

# 认作「标准类型」之后才走专用解析；generic 是兜底
STANDARD = ("alloc", "att", "proj", "query")


def xlsx_kind(path: str) -> str:
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        texts = []
        for row in ws.iter_rows(min_row=1, max_row=6, max_col=40, values_only=True):
            texts += [str(v) for v in row if isinstance(v, str)]
        try:
            wb.close()
        except Exception:
            pass
        t = "".join(texts)
        if "会计日期" in t and "应发工资" in t:
            return "query"
        if "项目编号" in t and "研发人员" in t:
            return "proj"
        if "实际时长" in t and "参与项目" in t:
            return "att"
        if "参与研发工时合计" in t or "人工费用分摊" in t or "研发工时" in t:
            return "alloc"
        return "generic"
    except Exception:
        pass
    # 文件打不开时按文件名兜底（与桌面版一致）
    name = os.path.basename(path)
    if "分摊" in name:
        return "alloc"
    if "考勤" in name or "占比" in name:
        return "att"
    if "项目管理" in name or "项目列表" in name:
        return "proj"
    if "分配查询" in name:
        return "query"
    return "generic"


def label(path_or_kind: str) -> str:
    kind = path_or_kind if path_or_kind in KIND_LABEL else xlsx_kind(path_or_kind)
    return KIND_LABEL.get(kind, "Excel")
