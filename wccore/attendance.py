# -*- coding: utf-8 -*-
"""
按《600高新研发人员月考勤表》的版式，生成考勤汇总表。

填充规则（用户口径）：
- A 日期、C 姓名、I 实际时长、J 参与项目 这四列填数据
- 行按「月份 → 参与项目 → 姓名拼音」排序：即先按项目名分组，组内按姓名拼音排
- B 工号、D 部门、E 所属规则、F 标研天数、G 研发天数、H 标准时长 只留表头，不填内容

版式（标题行/表头/数据行样式、列宽、行高、冻结、合并）逐属性从模板复制。
"""
from __future__ import annotations

from copy import copy
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

from . import core
from .allocation import _pinyin_key, apply_style, collect


class _Tpl:
    def __init__(self, path: str):
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        self.ws = ws
        self.sheet_name = ws.title

        # 表头行 = 第一行里出现「姓名」或「参与项目」的行
        head_row = 2
        for r in range(1, min(6, ws.max_row) + 1):
            vals = [core.norm(ws.cell(row=r, column=c).value or "") for c in range(1, ws.max_column + 1)]
            if any("姓名" in v for v in vals):
                head_row = r
                break
        self.head_row = head_row
        self.headers = [ws.cell(row=head_row, column=c).value for c in range(1, ws.max_column + 1)]
        self.ncol = len(self.headers)

        self.cell_title = ws.cell(row=1, column=1)
        self.cells_head = [ws.cell(row=head_row, column=c) for c in range(1, self.ncol + 1)]
        data_row = head_row + 1
        self.cells_data = [ws.cell(row=data_row, column=c) for c in range(1, self.ncol + 1)]

        self.widths = [ws.column_dimensions[get_column_letter(c)].width or 10
                       for c in range(1, self.ncol + 1)]
        self.h_title = ws.row_dimensions[1].height or 28.45
        self.h_head = ws.row_dimensions[head_row].height or 22.75
        self.h_data = ws.row_dimensions[data_row].height or 19.9
        self.freeze = ws.freeze_panes
        try:
            self.show_grid = ws.sheet_view.showGridLines
        except Exception:
            self.show_grid = None

        # 列定位：按表头文字找，找不到用默认位置
        self.i_date = self._idx("日期", 0)
        self.i_name = self._idx("姓名", 2)
        self.i_hours = self._idx("实际时长", 8)
        self.i_proj = self._idx("参与项目", 9)

    def _idx(self, kw: str, default: int) -> int:
        for i, h in enumerate(self.headers):
            if h and kw in str(h):
                return i
        return default


def build(docs, template: str, out_path: str, progress=None) -> dict:
    tpl = _Tpl(template)
    agg = collect(docs[0])          # (月份, 姓名) -> {项目: 工时}

    rows: List[Tuple[str, str, str, float]] = []
    for (month, name), hours in agg.items():
        for proj, h in hours.items():
            if h:
                rows.append((month, proj, name, round(h, 3)))
    if not rows:
        raise ValueError("Word 里没有汇总到任何有效的工时记录")

    # 月份 -> 项目 -> 姓名拼音
    rows.sort(key=lambda x: (x[0], x[1], _pinyin_key(x[2])))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = tpl.sheet_name
    if tpl.show_grid is not None:
        ws.sheet_view.showGridLines = tpl.show_grid

    for c in range(1, tpl.ncol + 1):
        ws.column_dimensions[get_column_letter(c)].width = tpl.widths[c - 1]

    # 参与项目列：模板里是 "RD11" 这种短码，实际项目号是 hjxfky-202601（12 字符），
    # 按模板宽度会折行又被行高裁掉。只有这一列按内容放宽，其余列严格照抄模板。
    proj_w = max((len(str(x[1])) for x in rows), default=0) * 1.05 + 2.5
    j = tpl.i_proj + 1
    if proj_w > tpl.widths[tpl.i_proj]:
        ws.column_dimensions[get_column_letter(j)].width = round(proj_w, 2)

    # 标题行
    title = ws.cell(row=1, column=1,
                    value=tpl.cell_title.value or "高新研发项目人员月考勤汇总表")
    apply_style(title, tpl.cell_title)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=tpl.ncol)
    # 合并之后再补非首格样式：openpyxl 合并时会清掉 B1..J1 的样式，不补会回落成默认字体
    for c in range(2, tpl.ncol + 1):
        apply_style(ws.cell(row=1, column=c), tpl.ws.cell(row=1, column=c))
    ws.row_dimensions[1].height = tpl.h_title

    # 表头行
    for c in range(1, tpl.ncol + 1):
        cell = ws.cell(row=tpl.head_row, column=c, value=tpl.headers[c - 1])
        apply_style(cell, tpl.cells_head[c - 1])
    ws.row_dimensions[tpl.head_row].height = tpl.h_head

    # 明细行
    r = tpl.head_row + 1
    for month, proj, name, h in rows:
        if progress and (r - tpl.head_row) % 200 == 0:
            progress(f"生成考勤表：{r - tpl.head_row}/{len(rows)} 行")
        for c in range(1, tpl.ncol + 1):
            apply_style(ws.cell(row=r, column=c), tpl.cells_data[c - 1])
        ws.cell(row=r, column=tpl.i_date + 1, value=month)    # A 日期
        ws.cell(row=r, column=tpl.i_name + 1, value=name)     # C 姓名
        ws.cell(row=r, column=tpl.i_hours + 1, value=h)       # I 实际时长
        ws.cell(row=r, column=tpl.i_proj + 1, value=proj)     # J 参与项目
        ws.row_dimensions[r].height = tpl.h_data
        r += 1

    ws.freeze_panes = tpl.freeze
    ws.sheet_view.zoomScale = 90
    wb.save(out_path)

    months = sorted({x[0] for x in rows})
    projs = sorted({x[1] for x in rows})
    return {
        "out": out_path,
        "months": months,
        "projects": projs,
        "people": len({x[2] for x in rows}),
        "rows": len(rows),
    }
