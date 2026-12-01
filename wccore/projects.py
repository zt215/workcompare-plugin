# -*- coding: utf-8 -*-
"""
从《601高新研发项目管理列表》导出「研发人员汇总」：
只取 B 列（项目编号）和 J 列（研发人员），并统计每个项目有多少个人名。

版式与项目管理表一致：标题行、表头行、数据行的字体/底色/边框/对齐全部照抄，
列宽也按原表对应列来，只是在最后多一列「人数」。
"""
from __future__ import annotations

import os
import re
from copy import copy
from typing import List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import core

# 姓名分隔符：英文逗号、中文逗号、顿号、分号、斜杠、换行
SPLIT_RE = re.compile(r"[,，、;；/\r\n]+")

HEAD_PROJ = "项目编号"
HEAD_PEOPLE = "研发人员"


def _norm(v) -> str:
    return core.norm(v) if isinstance(v, str) else ("" if v is None else str(v))


def is_project_list(path: str) -> bool:
    """是不是项目管理列表：表头里同时有「项目编号」和「研发人员」。"""
    try:
        ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
        texts = []
        for row in ws.iter_rows(min_row=1, max_row=8, max_col=20, values_only=True):
            texts += [str(v) for v in row if isinstance(v, str)]
        t = "".join(texts)
        return HEAD_PROJ in t and HEAD_PEOPLE in t
    except Exception:
        return False


def _find(ws) -> Tuple[int, int, int]:
    """返回 (表头行, 项目编号列, 研发人员列)。"""
    for r in range(1, min(10, ws.max_row) + 1):
        cols = {}
        for c in range(1, min(ws.max_column, 30) + 1):
            v = _norm(ws.cell(row=r, column=c).value).strip()
            if v == HEAD_PROJ:
                cols["proj"] = c
            elif v == HEAD_PEOPLE:
                cols["people"] = c
        if "proj" in cols and "people" in cols:
            return r, cols["proj"], cols["people"]
    raise ValueError("没找到「项目编号 / 研发人员」表头，这不像是项目管理列表")


def _names(text: str) -> List[str]:
    out = []
    for part in SPLIT_RE.split(text or ""):
        s = part.strip()
        if s:
            out.append(s)
    return out


def apply_style(target, src) -> None:
    if src is None:
        return
    target.font = copy(src.font)
    target.fill = copy(src.fill)
    target.border = copy(src.border)
    target.alignment = copy(src.alignment)
    target.number_format = src.number_format


def build(src_path: str, out_path: str, progress=None) -> dict:
    wb_in = openpyxl.load_workbook(src_path, data_only=True)
    ws_in = wb_in.active
    head_row, c_proj, c_people = _find(ws_in)

    # 逐行取 B / J
    rows: List[Tuple[str, str, List[str]]] = []
    for r in range(head_row + 1, ws_in.max_row + 1):
        proj = _norm(ws_in.cell(row=r, column=c_proj).value).strip()
        people_txt = _norm(ws_in.cell(row=r, column=c_people).value).strip()
        if not proj and not people_txt:
            continue
        people = _names(people_txt)
        rows.append((proj, people_txt, people))

    if not rows:
        raise ValueError("项目管理列表里没有数据行")

    # 模板样式（标题/表头/数据各取一格）
    cell_title = ws_in.cell(row=1, column=1)
    cell_head_proj = ws_in.cell(row=head_row, column=c_proj)
    cell_head_people = ws_in.cell(row=head_row, column=c_people)
    cell_data_proj = ws_in.cell(row=head_row + 1, column=c_proj)
    cell_data_people = ws_in.cell(row=head_row + 1, column=c_people)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = ws_in.title

    title = _norm(cell_title.value).strip() or "高新研发项目管理列表"
    ws.cell(row=1, column=1, value=title)
    apply_style(ws.cell(row=1, column=1), cell_title)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    for c in (2, 3):
        apply_style(ws.cell(row=1, column=c), ws_in.cell(row=1, column=c))
    ws.row_dimensions[1].height = ws_in.row_dimensions[1].height or 31

    heads = [("项目编号", cell_head_proj), ("研发人员", cell_head_people), ("人数", cell_head_people)]
    for j, (text, style_cell) in enumerate(heads, 1):
        cell = ws.cell(row=2, column=j, value=text)
        apply_style(cell, style_cell)
    ws.row_dimensions[2].height = ws_in.row_dimensions[head_row].height or 28

    # 列宽：项目编号、研发人员沿用原表；人数给个够用的宽度
    ws.column_dimensions["A"].width = ws_in.column_dimensions[get_column_letter(c_proj)].width or 9.3
    ws.column_dimensions["B"].width = ws_in.column_dimensions[get_column_letter(c_people)].width or 28.6
    ws.column_dimensions["C"].width = 8.5

    r = 3
    total_head_count = 0
    all_names = set()
    for proj, people_txt, people in rows:
        cp = ws.cell(row=r, column=1, value=proj)
        apply_style(cp, cell_data_proj)
        cn = ws.cell(row=r, column=2, value=people_txt)
        apply_style(cn, cell_data_people)
        cn.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cc = ws.cell(row=r, column=3, value=len(people))
        apply_style(cc, cell_data_people)
        ws.row_dimensions[r].height = ws_in.row_dimensions[head_row + 1].height or 45
        total_head_count += len(people)
        all_names.update(people)
        r += 1

    # 合计行
    thick = Side(style="thin", color="BFBFBF")
    box = Border(left=thick, right=thick, top=thick, bottom=thick)
    for j, v in enumerate(("合计", f"共 {len(rows)} 个项目，去重 {len(all_names)} 人", total_head_count), 1):
        cell = ws.cell(row=r, column=j, value=v)
        cell.font = Font(name="simhei", size=9, bold=True)
        cell.fill = PatternFill("solid", fgColor="FFE2DE")
        cell.border = box
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 22.75

    ws.freeze_panes = "A3"
    ws.sheet_view.zoomScale = 100
    wb.save(out_path)

    if progress:
        progress(f"已导出 {len(rows)} 个项目的人员汇总")

    return {
        "out": out_path,
        "projects": len(rows),
        "people_total": total_head_count,
        "people_unique": len(all_names),
        "detail": [(p, len(n)) for p, _t, n in rows],
    }


def collect_from_word(doc) -> Dict[str, set]:
    """从 Word 工时表里统计 {项目: {姓名}}（不依赖考勤表）。"""
    out: Dict[str, set] = {}
    for key, blk in doc.blocks.items():
        hdrs = blk.headers
        i_name = core._col_index(hdrs, "姓名", 2)
        i_proj = core._col_index(hdrs, "项目", 7)
        seen = set()
        names = []
        for row in blk.rows:
            sig = tuple(core.norm(v) for v in row.values)
            if sig in seen:
                continue
            seen.add(sig)
            nm = core.norm(core._val(row, i_name)).strip()
            if nm:
                names.append(nm)
        proj = ""
        for row in blk.rows:
            p = core.norm(core._val(row, i_proj)).strip()
            if p:
                proj = p
                break
        if not proj:
            proj = core.norm(key[1])
        if not proj or not names:
            continue
        out.setdefault(proj, set()).update(names)
    return out


def parse_proj_table(path: str) -> Dict[str, set]:
    """读项目管理表 -> {项目编号: {姓名}}。"""
    ws = openpyxl.load_workbook(path, data_only=True).active
    head_row, c_proj, c_people = _find(ws)
    out: Dict[str, set] = {}
    for r in range(head_row + 1, ws.max_row + 1):
        pj = _norm(ws.cell(row=r, column=c_proj).value).strip()
        if not pj:
            continue
        out.setdefault(pj, set()).update(_names(_norm(ws.cell(row=r, column=c_people).value).strip()))
    return out


def _tpl_path(template: str = "") -> str:
    if template and os.path.exists(template):
        return template
    try:
        from . import templates_lite as _t
        return _t.get("proj") or ""
    except Exception:
        return ""


def build_from_word(doc, out_path: str, origin_proj: str = "", progress=None,
                    template: str = "") -> dict:
    """用 Word 里实际出现过的人名，按「项目管理列表」原版格式生成表。

    版式与原版一模一样：标题、14 个表头、列宽、字体/底色/边框/行高全部照抄；
    **只填 B 列（项目编号）和 J 列（研发人员）**，其余列留空。
    给了 origin_proj 时，核对结果单独放在「人员核对 / 明细」页，不往主表加列。
    """
    tpl_path = _tpl_path(template)
    if not tpl_path:
        raise ValueError("没有可用的项目管理表模板")

    ws_t = openpyxl.load_workbook(tpl_path).active
    head_row, c_proj, c_people = _find(ws_t)
    ncol = ws_t.max_column
    head_row = max(1, min(head_row, 5))

    word = collect_from_word(doc)
    if not word:
        raise ValueError("Word 里没有解析到任何项目/人名")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = ws_t.title

    # 列宽
    for c in range(1, ncol + 1):
        width = ws_t.column_dimensions[openpyxl.utils.get_column_letter(c)].width
        if width:
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = width

    # 标题行（跨全表合并）
    title = _norm(ws_t.cell(row=1, column=1).value).strip() or "高新研发项目管理列表"
    cell = ws.cell(row=1, column=1, value=title)
    apply_style(cell, ws_t.cell(row=1, column=1))
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    for c in range(2, ncol + 1):
        apply_style(ws.cell(row=1, column=c), ws_t.cell(row=1, column=c))
    ws.row_dimensions[1].height = ws_t.row_dimensions[1].height or 31

    # 表头行原样照抄
    for c in range(1, ncol + 1):
        src = ws_t.cell(row=head_row, column=c)
        cell = ws.cell(row=head_row, column=c, value=src.value)
        apply_style(cell, src)
    ws.row_dimensions[head_row].height = ws_t.row_dimensions[head_row].height or 28

    # 数据行：只填 B（项目编号）和 J（研发人员），其余留空但保留格式
    src_row = head_row + 1
    r = head_row + 1
    total = 0
    for proj in sorted(word):
        names = sorted(word[proj], key=lambda n: (len(n), n))
        total += len(names)
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            apply_style(cell, ws_t.cell(row=src_row, column=c))
        ws.cell(row=r, column=c_proj, value=proj)
        cell = ws.cell(row=r, column=c_people, value=",".join(names))
        cell.alignment = copy(cell.alignment)
        cell.alignment = Alignment(horizontal=cell.alignment.horizontal or "left",
                                   vertical=cell.alignment.vertical or "center",
                                   wrap_text=True)
        ws.row_dimensions[r].height = ws_t.row_dimensions[src_row].height or 45
        r += 1

    ws.freeze_panes = ws_t.freeze_panes or f"A{head_row + 1}"

    result = {"out": out_path, "projects": len(word), "people_total": total,
              "people_unique": len(set().union(*word.values())), "people_bad": None,
              "detail": [(p, len(v)) for p, v in sorted(word.items())]}

    # 与旧项目表核对（放独立页，不动主表列）
    if origin_proj and os.path.exists(origin_proj):
        old = parse_proj_table(origin_proj)
        rows, detail = [], []
        for proj in sorted(set(word) | set(old)):
            new = word.get(proj, set())
            dec = old.get(proj, set())
            only_new = sorted(new - dec)
            only_old = sorted(dec - new)
            for n in only_new:
                detail.append([proj, n, "仅新表有", "Word 工时里有这个人，旧项目表没登记"])
            for n in only_old:
                detail.append([proj, n, "仅旧表有", "旧项目表登记了，Word 里没有他的工时"])
            state = "一致 ✔" if not only_new and not only_old else \
                f"新表多 {len(only_new)} 人 / 旧表多 {len(only_old)} 人"
            rows.append([proj, len(new), len(dec), state])

        ws2 = wb.create_sheet("人员核对")
        heads = ["项目编号", "新表人数(Word)", "旧表人数", "核对结论"]
        for j, h in enumerate(heads, 1):
            cell = ws2.cell(row=1, column=j, value=h)
            apply_style(cell, ws_t.cell(row=head_row, column=j))
        for j, w in enumerate((14, 14, 12, 28), 1):
            ws2.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
        for i, row in enumerate(rows):
            for j, v in enumerate(row, 1):
                cell = ws2.cell(row=2 + i, column=j, value=v)
                apply_style(cell, ws_t.cell(row=src_row, column=j))
                cell.alignment = Alignment(horizontal="center" if j < 4 else "left",
                                           vertical="center")
                if j == 4 and not str(v).startswith("一致"):
                    cell.fill = PatternFill("solid", fgColor="FFC7CE")
                elif j == 4:
                    cell.fill = PatternFill("solid", fgColor="E2EFDA")
        ws2.freeze_panes = "A2"

        ws3 = wb.create_sheet("人员核对明细")
        for j, h in enumerate(["项目编号", "姓名", "类型", "说明"], 1):
            cell = ws3.cell(row=1, column=j, value=h)
            apply_style(cell, ws_t.cell(row=head_row, column=j))
        for j, w in enumerate((14, 12, 14, 42), 1):
            ws3.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
        for i, row in enumerate(detail):
            for j, v in enumerate(row, 1):
                cell = ws3.cell(row=2 + i, column=j, value=v)
                apply_style(cell, ws_t.cell(row=src_row, column=j))
                cell.alignment = Alignment(horizontal="center" if j < 4 else "left",
                                           vertical="center")
        ws3.freeze_panes = "A2"
        ws3.auto_filter.ref = f"A1:D{max(1, 1 + len(detail))}"
        if not detail:
            ws3.cell(row=2, column=1, value="两边人名完全一致 ✔").font = Font(name="simhei", size=9)

        result["people_bad"] = len(detail)
        result["verify_rows"] = rows

    wb.save(out_path)
    return result


def parse_att_names(att_path: str) -> Dict[str, set]:
    """考勤表 -> {项目: {姓名}}（不区分月份，项目表也不分月）。"""
    from reconcile import parse_att
    out: Dict[str, set] = {}
    for (_month, proj, name) in parse_att(att_path).keys():
        if proj:
            out.setdefault(proj, set()).add(name)
    return out


def verify(proj_path: str, att_path: str, out_path: str, progress=None) -> dict:
    """导出项目人员汇总，并与考勤表核对人名是否有出入。"""
    info = build(proj_path, out_path, progress=progress)

    # 项目表的 {项目: 姓名集合}
    wb_in = openpyxl.load_workbook(proj_path, data_only=True)
    ws_in = wb_in.active
    head_row, c_proj, c_people = _find(ws_in)
    declared: Dict[str, set] = {}
    for r in range(head_row + 1, ws_in.max_row + 1):
        proj = _norm(ws_in.cell(row=r, column=c_proj).value).strip()
        if not proj:
            continue
        declared.setdefault(proj, set()).update(
            _names(_norm(ws_in.cell(row=r, column=c_people).value).strip()))

    actual = parse_att_names(att_path)

    # 谁在别的项目（项目表登记在 A，考勤表归在 B）
    where: Dict[str, set] = {}
    for proj, names in actual.items():
        for n in names:
            where.setdefault(n, set()).add(proj)

    detail = []          # [项目, 姓名, 类型, 说明]
    proj_rows = []       # [项目, 人数, 考勤人数, 结论]
    for proj in sorted(declared):
        dec = declared[proj]
        act = actual.get(proj, set())
        only_dec = sorted(dec - act)
        only_act = sorted(act - dec)
        for n in only_dec:
            elsewhere = where.get(n, set()) - {proj}
            if elsewhere:
                detail.append([proj, n, "人在别的项目",
                               "项目表登记在本项目，考勤表里他在 " + "、".join(sorted(elsewhere))])
            else:
                detail.append([proj, n, "仅项目表有", "考勤表里查不到这个人"])
        for n in only_act:
            detail.append([proj, n, "仅考勤表有", "项目表没登记，但考勤表里有他的工时"])
        state = "一致 ✔" if not only_dec and not only_act else f"项目表多 {len(only_dec)} 人 / 考勤表多 {len(only_act)} 人"
        proj_rows.append([proj, len(dec), len(act), state])

    # 项目表里完全没有的项目（考勤表独有）
    for proj in sorted(set(actual) - set(declared)):
        for n in sorted(actual[proj]):
            detail.append([proj, n, "项目表无此项目", "考勤表有这个项目，但项目管理列表里没有"])
        proj_rows.append([proj, 0, len(actual[proj]), "项目表里没有这个项目"])

    _write_verify_sheets(out_path, proj_rows, detail, info)

    info.update({
        "att_path": att_path,
        "people_bad": len(detail),
        "verify_rows": proj_rows,
        "verify_detail": detail[:20],
    })
    return info


def _write_verify_sheets(out_path: str, proj_rows, detail, info) -> None:
    """往已生成的工作簿里追加两页：汇总核对 + 明细。"""
    wb = openpyxl.load_workbook(out_path)
    ws = wb.active
    ws.title = "项目人员汇总"

    head_font = Font(name="simhei", size=11, bold=True)
    fill_head = PatternFill("solid", fgColor="F2F9FF")
    body = Font(name="simhei", size=9)
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    fill_bad = PatternFill("solid", fgColor="FFC7CE")
    fill_ok = PatternFill("solid", fgColor="E2EFDA")

    # 汇总页补充两列：考勤人数 / 结论
    ws.cell(row=2, column=4, value="考勤表人数")
    ws.cell(row=2, column=5, value="核对结论")
    for c in (4, 5):
        cell = ws.cell(row=2, column=c)
        cell.font, cell.fill, cell.alignment, cell.border = head_font, fill_head, center, box
    ws.column_dimensions["D"].width = 11
    ws.column_dimensions["E"].width = 30
    ws.cell(row=1, column=5, value="")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)

    for i, (proj, dec_n, act_n, state) in enumerate(proj_rows):
        r = 3 + i
        for c, v in ((4, act_n), (5, state)):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.alignment, cell.border = body, center, box
            if c == 5:
                cell.fill = fill_ok if state.startswith("一致") else fill_bad
                cell.alignment = Alignment(horizontal="left", vertical="center")
    # 合计行挪到最后
    total_row = 3 + len(proj_rows)
    for c, v in ((1, "合计"), (2, info["people_total"]), (3, ""), (4, ""),
                 (5, f"人名出入 {len(detail)} 处" if detail else "两边人名完全一致 ✔")):
        cell = ws.cell(row=total_row, column=c, value=v)
        cell.font = Font(name="simhei", size=9, bold=True)
        cell.fill = PatternFill("solid", fgColor="FFE2DE")
        cell.border = box
        cell.alignment = center

    # 明细页
    ws2 = wb.create_sheet("人员核对明细")
    heads = ["项目编号", "姓名", "类型", "说明"]
    for j, h in enumerate(heads, 1):
        cell = ws2.cell(row=1, column=j, value=h)
        cell.font, cell.fill, cell.alignment, cell.border = head_font, fill_head, center, box
    for j, w in enumerate((12, 12, 16, 46), 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for i, row in enumerate(detail):
        for j, v in enumerate(row, 1):
            cell = ws2.cell(row=2 + i, column=j, value=v)
            cell.font, cell.border = body, box
            cell.alignment = center if j <= 3 else Alignment(horizontal="left", vertical="center")
        ws2.cell(row=2 + i, column=3).fill = fill_bad
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:D{max(1, 1 + len(detail))}"
    if not detail:
        ws2.cell(row=2, column=1, value="两边人名完全一致，没有多人/少人/错项目 ✔").font = body

    wb.save(out_path)
