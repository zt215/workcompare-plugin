# -*- coding: utf-8 -*-
"""
按《GX研发人工费月分摊表》的版式，生成分摊表。

结构与原表一致：**所有月份放在同一个工作表里**，一月一块自上而下排列，
每块 = 表头两行 + 逐人明细 + 「合计(占比为平均)」行 + 「注」行 + 一个空行。

填充规则：
- B 列姓名按拼音排序
- F 列标准工时、G 列参与研发工时合计
- H 起一个项目一列，填该人当月在项目上的工时
- 研发占比/工资研发金额/保险研发金额/公积金研发金额 只出项目表头，不填内容
- A 工号、C 应发工资、D 保险费、E 公积金 只出表头，不填内容

版式（字体/底色/边框/对齐/数字格式/列宽/行高/合并）逐属性从模板复制。
"""
from __future__ import annotations

from copy import copy
from typing import Dict, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

from . import core

STD_HOURS_DEFAULT = 157.5
LEFT_TITLES_FALLBACK = ["工号", "姓名", "应发工资", "保险费", "公积金", "标准工时", "参与研发工时合计"]
NOTE_TEXT = "注：本月总工时按企业实际情况填写"
TOTAL_TEXT = "合计(占比为平均)"


def _pinyin_key(name: str):
    """按拼音排序；平台没装 pypinyin 时用 GB2312 字节序近似（一级汉字即拼音序）。"""
    try:
        from pypinyin import lazy_pinyin
        return (lazy_pinyin(name), name)
    except Exception:
        try:
            return (list(name.encode("gb2312")), name)
        except Exception:
            return (list(name), name)


def collect(doc) -> Dict[Tuple[str, str], Dict[str, float]]:
    """(月份, 姓名) -> {项目: 工时}，同一张表内完全重复的行只算一次。"""
    agg: Dict[Tuple[str, str], Dict[str, float]] = {}
    for key, blk in doc.blocks.items():
        hdrs = blk.headers
        i_date = core._col_index(hdrs, "日期", 0)
        i_name = core._col_index(hdrs, "姓名", 2)
        i_hours = core._col_index(hdrs, "时长", 6)
        i_proj = core._col_index(hdrs, "项目", 7)
        seen = set()
        for row in blk.rows:
            sig = tuple(core.norm(v) for v in row.values)
            if sig in seen:
                continue
            seen.add(sig)
            d = core.norm_date(core._val(row, i_date))
            if not d:
                continue
            month = d[:7].replace("-", "")
            name = core.norm(core._val(row, i_name))
            if not name:
                continue
            proj = core.norm(core._val(row, i_proj)) or core.norm(key[1])
            h = core.to_num(core._val(row, i_hours))
            if not h:
                continue
            slot = agg.setdefault((month, name), {})
            slot[proj] = round(slot.get(proj, 0.0) + h, 4)
    return agg


def apply_style(target, src) -> None:
    """逐属性复制样式（跨工作簿唯一可靠的做法）。"""
    if src is None:
        return
    target.font = copy(src.font)
    target.fill = copy(src.fill)
    target.border = copy(src.border)
    target.alignment = copy(src.alignment)
    target.number_format = src.number_format
    try:
        target.protection = copy(src.protection)
    except Exception:
        pass


class _Tpl:
    """读出模板的样式、列宽、行高、分组结构。"""

    def __init__(self, path: str):
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        self.ws = ws
        self.sheet_name = ws.title

        blocks = []
        for rng in ws.merged_cells.ranges:
            if rng.min_row == 2 and rng.max_row == 2 and rng.max_col > rng.min_col:
                blocks.append((rng.min_col, rng.max_col))
        blocks.sort()
        if not blocks:
            blocks = [(8, 12), (13, 17), (18, 22), (23, 27), (28, 32)]
        self.blocks = blocks
        self.left_n = blocks[0][0] - 1
        self.group_titles = [ws.cell(row=2, column=b[0]).value for b in blocks]
        self.left_titles = [
            ws.cell(row=2, column=c).value or (LEFT_TITLES_FALLBACK[c - 1] if c <= 7 else "")
            for c in range(1, self.left_n + 1)
        ]

        # 找第一个「合计」行与「注」行
        total_row = note_row = 0
        for r in range(3, min(ws.max_row, 400) + 1):
            v = ws.cell(row=r, column=1).value
            if isinstance(v, str) and v.startswith("合计"):
                total_row = r
                note_row = r + 1
                break
        self.total_row = total_row or 122
        self.note_row = note_row or (self.total_row + 1)

        title_col = blocks[2][0] if len(blocks) >= 3 else blocks[-1][0]
        self.cell_month = ws.cell(row=1, column=1)
        self.cell_title = ws.cell(row=1, column=title_col)
        self.cells_left_head = [ws.cell(row=2, column=c) for c in range(1, self.left_n + 1)]
        self.cell_group_head = ws.cell(row=2, column=blocks[0][0])
        self.cell_sub_head = ws.cell(row=3, column=blocks[0][0])
        self.cells_data_left = [ws.cell(row=4, column=c) for c in range(1, self.left_n + 1)]
        self.cells_data_group = [ws.cell(row=4, column=b[0]) for b in blocks]
        self.cells_total = {c: ws.cell(row=self.total_row, column=c)
                            for c in range(1, ws.max_column + 1)}
        self.cell_note = ws.cell(row=self.note_row, column=1)

        self.widths_left = [ws.column_dimensions[get_column_letter(c)].width or 9.8
                            for c in range(1, self.left_n + 1)]
        self.width_group = ws.column_dimensions[get_column_letter(blocks[0][0])].width or 8.7
        self.h1 = ws.row_dimensions[1].height or 28
        self.h2 = ws.row_dimensions[2].height or 25
        self.h3 = ws.row_dimensions[3].height or 24
        self.h_data = ws.row_dimensions[4].height or 22.75
        self.h_total = ws.row_dimensions[self.total_row].height or 22.75
        self.h_note = ws.row_dimensions[self.note_row].height or 22.75
        try:
            self.h_blank = ws.row_dimensions[self.note_row + 1].height or 28.45
        except Exception:
            self.h_blank = 28.45

        try:
            self.show_grid = ws.sheet_view.showGridLines
        except Exception:
            self.show_grid = None
        try:
            self.tab_color = ws.sheet_properties.tabColor
        except Exception:
            self.tab_color = None

        f = ws.cell(row=4, column=6).value
        self.std_hours = float(f) if isinstance(f, (int, float)) else STD_HOURS_DEFAULT


def build(docs, template: str, out_path: str, progress=None) -> dict:
    """一个月一块，全部放在同一个工作表里（与原表一致），不冻结窗格。"""
    tpl = _Tpl(template)

    agg = collect(docs[0])          # 多份文件已验证一致，用第一份即可
    if not agg:
        raise ValueError("Word 里没有汇总到任何有效的工时记录")

    months = sorted({m for (m, _) in agg})
    projects = sorted({p for d in agg.values() for p in d})
    p_n = max(1, len(projects))

    left_n = tpl.left_n
    total_cols = left_n + p_n * len(tpl.blocks)
    first_group_col = left_n + 1

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = tpl.sheet_name
    if tpl.show_grid is not None:
        ws.sheet_view.showGridLines = tpl.show_grid
    if tpl.tab_color is not None:
        ws.sheet_properties.tabColor = tpl.tab_color

    for c in range(1, left_n + 1):
        ws.column_dimensions[get_column_letter(c)].width = tpl.widths_left[c - 1]
    for c in range(first_group_col, total_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = tpl.width_group

    def tpl_col_for(c: int) -> int:
        """输出列 -> 模板列（项目数变了也能取到对应样式）。"""
        if c <= left_n:
            return c
        gi = min((c - first_group_col) // p_n, len(tpl.blocks) - 1)
        pi = (c - first_group_col) % p_n
        start, end = tpl.blocks[gi]
        return start + min(pi, end - start)

    row = 1
    for mi, month in enumerate(months, 1):
        if progress:
            progress(f"生成分摊表：{month}（{mi}/{len(months)}）")

        # 表头第 1 行：月份 + 标题
        month_end = left_n + 2 * p_n
        cell = ws.cell(row=row, column=1, value=month)
        apply_style(cell, tpl.cell_month)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=month_end)
        tcell = ws.cell(row=row, column=month_end + 1, value="人工费用分摊")
        apply_style(tcell, tpl.cell_title)
        if month_end + 1 < total_cols:
            ws.merge_cells(start_row=row, start_column=month_end + 1,
                           end_row=row, end_column=total_cols)
        ws.row_dimensions[row].height = tpl.h1

        # 第 2 行：左侧固定表头（纵向合并 2~3 行）
        head_row = row + 1
        for c in range(1, left_n + 1):
            cell = ws.cell(row=head_row, column=c, value=tpl.left_titles[c - 1])
            apply_style(cell, tpl.cells_left_head[c - 1])
            apply_style(ws.cell(row=head_row + 1, column=c), tpl.cells_left_head[c - 1])
            ws.merge_cells(start_row=head_row, start_column=c,
                           end_row=head_row + 1, end_column=c)

        # 第 2 行：分组标题
        for gi in range(len(tpl.blocks)):
            start = first_group_col + gi * p_n
            end = start + p_n - 1
            for cc in range(start, end + 1):
                apply_style(ws.cell(row=head_row, column=cc), tpl.cell_group_head)
            cell = ws.cell(row=head_row, column=start, value=tpl.group_titles[gi])
            apply_style(cell, tpl.cell_group_head)
            if end > start:
                ws.merge_cells(start_row=head_row, start_column=start,
                               end_row=head_row, end_column=end)

        # 第 3 行：项目表头
        sub_row = head_row + 1
        for gi in range(len(tpl.blocks)):
            for pi, proj in enumerate(projects):
                cell = ws.cell(row=sub_row, column=first_group_col + gi * p_n + pi, value=proj)
                apply_style(cell, tpl.cell_sub_head)
        ws.row_dimensions[head_row].height = tpl.h2
        ws.row_dimensions[sub_row].height = tpl.h3

        # 明细行
        names = sorted({n for (m, n) in agg if m == month}, key=_pinyin_key)
        data_row = sub_row + 1
        for k, name in enumerate(names):
            hours = agg[(month, name)]
            total = round(sum(hours.values()), 4)
            r = data_row + k
            for c in range(1, left_n + 1):
                apply_style(ws.cell(row=r, column=c), tpl.cells_data_left[c - 1])
            for gi in range(len(tpl.blocks)):
                for pi in range(p_n):
                    apply_style(ws.cell(row=r, column=first_group_col + gi * p_n + pi),
                                tpl.cells_data_group[gi])

            ws.cell(row=r, column=2, value=name)                # B 姓名
            ws.cell(row=r, column=6, value=tpl.std_hours)       # F 标准工时
            ws.cell(row=r, column=7, value=round(total, 3))     # G 合计
            for pi, proj in enumerate(projects):
                h = hours.get(proj)
                if h:
                    ws.cell(row=r, column=first_group_col + pi, value=round(h, 3))
            ws.row_dimensions[r].height = tpl.h_data

        # 合计行
        tr = data_row + len(names)
        for c in range(1, total_cols + 1):
            apply_style(ws.cell(row=tr, column=c), tpl.cells_total.get(tpl_col_for(c)))
        ws.cell(row=tr, column=1, value=TOTAL_TEXT)
        ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=2)
        ws.cell(row=tr, column=6, value=round(tpl.std_hours * len(names), 3))
        ws.cell(row=tr, column=7,
                value=round(sum(sum(agg[(month, n)].values()) for n in names), 3))
        for pi, proj in enumerate(projects):
            s = round(sum(agg[(month, n)].get(proj, 0.0) for n in names), 3)
            if s:
                ws.cell(row=tr, column=first_group_col + pi, value=s)
        ws.row_dimensions[tr].height = tpl.h_total

        # 注
        nr = tr + 1
        note = ws.cell(row=nr, column=1, value=NOTE_TEXT)
        apply_style(note, tpl.cell_note)
        ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=total_cols)
        ws.row_dimensions[nr].height = tpl.h_note

        # 块间空行
        ws.row_dimensions[nr + 1].height = tpl.h_blank
        row = nr + 2

    ws.freeze_panes = None        # 前 A~G 列不冻结
    ws.sheet_view.zoomScale = 90

    wb.save(out_path)
    return {
        "out": out_path,
        "months": months,
        "people_per_month": {m: len({n for (mm, n) in agg if mm == m}) for m in months},
        "projects": projects,
        "rows": sum(len({n for (mm, n) in agg if mm == m}) for m in months),
        "sheets": [ws.title],
    }
