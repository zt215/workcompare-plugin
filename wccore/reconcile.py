# -*- coding: utf-8 -*-
"""
把「生成的分摊表 / 考勤表」与「原版表」逐条核对，验证数据一致性。

原版是按工号排序的，所以不能用行号对，必须按 (月份, 姓名, 项目) 匹配。
只比数值类字段（工时），格式不参与比对。

输出一份《核对报告》xlsx：
- 总结：条数/一致/不同/仅原版有/仅生成有
- 分摊表核对：月份 · 姓名 · 项目 · 原版 · 生成 · 差额 · 结果
- 考勤表核对：月份 · 项目 · 姓名 · 原版 · 生成 · 差额 · 结果
- 差异明细：只列不一致的行
"""
from __future__ import annotations

import os
from typing import Dict, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import core

TOL = 0.005   # 差 ≤0.005 视为一致：3.10 与 3.1、28.113 与 28.11 都算一样

FONT_H = Font(name="simhei", size=10, bold=True, color="1F3864")
FONT_B = Font(name="simhei", size=10)
FONT_RED = Font(name="simhei", size=10, bold=True, color="9C0006")
FILL_H = PatternFill("solid", fgColor="DDEBF7")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")
FILL_MISS = PatternFill("solid", fgColor="F2F2F2")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")


def _num(v) -> Optional[float]:
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip())
        except ValueError:
            return None
    return None


def _key_month(v) -> str:
    s = str(v).strip() if v is not None else ""
    return s[:6] if s[:6].isdigit() else s


# ---------------------------------------------------------------- 解析

def parse_alloc(path: str) -> Tuple[Dict[Tuple[str, str], float], Dict[Tuple[str, str, str], float]]:
    """返回 ({(月份,姓名): 合计}, {(月份,姓名,项目): 工时})。横向项目列布局，原版和生成件同构。"""
    ws = openpyxl.load_workbook(path, data_only=True).active
    totals: Dict[Tuple[str, str], float] = {}
    projs: Dict[Tuple[str, str, str], float] = {}
    month = ""
    proj_cols: Dict[str, int] = {}
    for r in range(1, ws.max_row + 1):
        a = ws.cell(row=r, column=1).value
        if isinstance(a, str) or isinstance(a, int):
            s = str(a).strip()
            if len(s) == 6 and s.isdigit():          # 月份块起点
                month = s
                proj_cols = {}
                for c in range(8, ws.max_column + 1):
                    v = ws.cell(row=r + 2, column=c).value
                    if isinstance(v, str) and v.strip():
                        proj_cols.setdefault(v.strip(), c)
                continue
        if month and isinstance(a, str) and a.startswith("合计"):
            month = ""
            continue
        if not month:
            continue
        name = ws.cell(row=r, column=2).value
        if not isinstance(name, str) or not name.strip():
            continue
        name = name.strip()
        t = _num(ws.cell(row=r, column=7).value)
        if t is not None:
            totals[(month, name)] = totals.get((month, name), 0.0) + t
        for pj, c in proj_cols.items():
            v = _num(ws.cell(row=r, column=c).value)
            if v:
                projs[(month, name, pj)] = round(projs.get((month, name, pj), 0.0) + v, 4)
    return totals, projs


def parse_att(path: str) -> Dict[Tuple[str, str, str], float]:
    """返回 {(月份, 项目, 姓名): 实际时长}。"""
    ws = openpyxl.load_workbook(path, data_only=True).active
    hr = 2
    for r in range(1, min(8, ws.max_row) + 1):
        vals = [str(ws.cell(row=r, column=c).value or "") for c in range(1, ws.max_column + 1)]
        if any("姓名" in v for v in vals):
            hr = r
            break
    hdr = {str(ws.cell(row=hr, column=c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    c_month = next((v for k, v in hdr.items() if "日期" in k or "月份" in k), 1)
    c_name = next((v for k, v in hdr.items() if "姓名" in k), 3)
    c_hour = next((v for k, v in hdr.items() if "实际" in k or "工时" == k), 9)
    c_proj = next((v for k, v in hdr.items() if "项目" in k), 10)

    out: Dict[Tuple[str, str, str], float] = {}
    for r in range(hr + 1, ws.max_row + 1):
        m = _key_month(ws.cell(row=r, column=c_month).value)
        name = ws.cell(row=r, column=c_name).value
        if not m or not isinstance(name, str) or not name.strip():
            continue
        proj = ws.cell(row=r, column=c_proj).value
        proj = str(proj).strip() if proj is not None else ""
        v = _num(ws.cell(row=r, column=c_hour).value)
        if v is None:
            continue
        out[(m, proj, name.strip())] = round(out.get((m, proj, name.strip()), 0.0) + v, 4)
    return out


# ---------------------------------------------------------------- 比对

# ---------------------------------------------------------------- 多份报告合并成一个

def merge_reports(items, out_path, note="核对报告") -> dict:
    """items = [(页名, 报告文件路径, 统计dict)]，合成一个工作簿：汇总 + 每项一页。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "汇总"
    heads = ["#", "核对内容", "条数", "一致", "不同", "仅原版有", "仅新表有", "结论"]
    widths = [5, 32, 9, 9, 9, 11, 11, 34]
    for j, h in enumerate(heads, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = FONT_H, FILL_H, CENTER, BORDER
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    r = 2
    for i, (name, path, st) in enumerate(items, 1):
        bad = st.get("bad", 0)
        vals = [i, name, st.get("total", 0), st.get("same", 0), st.get("diff", 0),
                st.get("only_origin", 0), st.get("only_made", 0),
                "完全一致 ✔" if not bad else f"{bad} 处对不上"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.border = FONT_B, BORDER
            c.alignment = CENTER if j != 8 else Alignment(horizontal="left", vertical="center")
        if bad:
            ws.cell(row=r, column=8).fill = FILL_BAD
            ws.cell(row=r, column=8).font = FONT_RED
        else:
            ws.cell(row=r, column=8).fill = FILL_OK
        ws.row_dimensions[r].height = 20
        r += 1
    ws.freeze_panes = "A2"

    used = set()
    for name, path, _st in items:
        try:
            src = openpyxl.load_workbook(path, data_only=True)
        except Exception:
            continue
        for sh in src.worksheets:
            if sh.title in ("总结", "汇总"):
                continue
            if (sh.max_row or 1) <= 2:      # 只有表头/占位提示的空页，跳过
                continue
            short = name.replace(" 原版vs", "·vs")
            title = f"{short}·{sh.title}"[:31]
            base, k = title, 2
            while title in used:
                title = f"{base}_{k}"[:31]
                k += 1
            used.add(title)
            dst = wb.create_sheet(title)
            for row in sh.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    c = dst.cell(row=cell.row, column=cell.column, value=cell.value)
                    c.border = BORDER
                    c.font = FONT_H if cell.row == 1 else FONT_B
                    if cell.row == 1:
                        c.fill = FILL_H
                        c.alignment = CENTER
                    else:
                        c.alignment = Alignment(horizontal="left", vertical="center") \
                            if isinstance(cell.value, str) else CENTER
            for j in range(1, (sh.max_column or 1) + 1):
                dst.column_dimensions[get_column_letter(j)].width = 16
            dst.freeze_panes = "A2"

    total = sum(it[2].get("total", 0) for it in items)
    bad = sum(it[2].get("bad", 0) for it in items)
    wb.save(out_path)
    return {"out": out_path, "total": total, "bad": bad,
            "items": [(n, st) for n, _p, st in items]}


# ---------------------------------------------------------------- 通用对比（不认识的新表）

def _header_row(ws) -> int:
    """表头行：前 12 行里“非空字符串格最多”的那一行。"""
    best, best_n = 1, 0
    for r in range(1, min(12, ws.max_row) + 1):
        n = sum(1 for c in range(1, ws.max_column + 1)
                if isinstance(ws.cell(row=r, column=c).value, str)
                and str(ws.cell(row=r, column=c).value).strip())
        if n > best_n:
            best, best_n = r, n
    return best


def _col_profile(ws, hr: int, c: int):
    nums = strs = 0
    texts = []
    limit = min(ws.max_row, hr + 600)
    for r in range(hr + 1, limit + 1):
        v = ws.cell(row=r, column=c).value
        if v is None:
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            nums += 1
        elif isinstance(v, str):
            t = v.strip()
            if not t:
                continue
            strs += 1
            texts.append(t)
    return nums, strs, texts


def parse_generic(path: str) -> Dict[str, dict]:
    """不依赖任何模板：自动找表头、自动区分「键列（文本）」和「数值列」。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    out: Dict[str, dict] = {}
    for ws in wb.worksheets:
        if ws.max_row < 2 or ws.max_column < 2:
            continue
        hr = _header_row(ws)
        hdr = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=hr, column=c).value
            if isinstance(v, str) and v.strip():
                hdr[c] = v.strip()
        if len(hdr) < 2:
            continue

        key_cols, num_cols = [], []
        for c in hdr:
            nums, strs, texts = _col_profile(ws, hr, c)
            if nums and nums >= strs:
                num_cols.append(c)
            elif texts:
                avg_len = sum(len(t) for t in texts) / len(texts)
                distinct = len(set(texts))
                # 键列：短文本、取值分散；长文本（项目名称/设备清单）不当键
                if avg_len <= 12 and distinct >= max(2, len(texts) * 0.4):
                    key_cols.append(c)
        if not key_cols or not num_cols:
            continue

        rows: Dict[Tuple[str, ...], Dict[str, float]] = {}
        for r in range(hr + 1, ws.max_row + 1):
            vals = [ws.cell(row=r, column=c).value for c in hdr]
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in vals):
                continue
            key = tuple(str(ws.cell(row=r, column=c).value or "").strip() for c in key_cols)
            if any(("合计" in k) or ("总计" in k) for k in key):
                continue
            if not any(key):
                continue
            bucket = rows.setdefault(key, {})
            for c in num_cols:
                num = _num(ws.cell(row=r, column=c).value)
                if num is not None:
                    bucket[hdr[c]] = round(bucket.get(hdr[c], 0.0) + num, 4)

        if rows:
            out[ws.title] = {
                "key_names": [hdr[c] for c in key_cols],
                "fields": [hdr[c] for c in num_cols],
                "rows": rows,
            }
    return out


def build_generic(made: str, origin: str, out_path: str, progress=None) -> dict:
    """任意两张 Excel 的通用对比：同表名、同键、逐数值字段比。"""
    if progress:
        progress("按通用规则解析两张表（自动找表头/键列）…")
    new = parse_generic(made)
    old = parse_generic(origin)
    if not new and not old:
        raise ValueError("两张表都没识别出可比较的表格结构（需要有表头 + 文本列 + 数值列）")

    rows = []
    for sheet in sorted(set(new) | set(old)):
        a_all = (old.get(sheet) or {}).get("rows", {})
        b_all = (new.get(sheet) or {}).get("rows", {})
        names = (old.get(sheet) or new.get(sheet) or {}).get("key_names", [])
        for key in sorted(set(a_all) | set(b_all)):
            a, b = a_all.get(key, {}), b_all.get(key, {})
            label = " / ".join(key[:4])
            for f in sorted(set(a) | set(b)):
                o, g = a.get(f), b.get(f)
                if o is None:
                    rows.append([sheet, label, f, None, g, "", "仅新表有"])
                elif g is None:
                    rows.append([sheet, label, f, o, None, "", "仅原版有"])
                else:
                    d = round(g - o, 4)
                    rows.append([sheet, label, f, o, g, d, "一致" if abs(d) <= TOL else "不同"])

    stat = _stat(rows)
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "总结"
    ws0.column_dimensions["A"].width = 22
    ws0.column_dimensions["B"].width = 62
    heads = [("核对结论", "完全一致 ✔" if not stat["bad"] else f"有 {stat['bad']} 处对不上"),
             ("新表", os.path.basename(made)), ("原版", os.path.basename(origin)),
             ("方式", "通用对比：自动找表头，文本列当键，逐数值列比"),
             ("比对精度", "差额 ≤ 0.005 视为一致"),
             ("核对条数", stat["total"]), ("一致", stat["same"]),
             ("数值不同", stat["diff"]), ("仅原版有", stat["only_origin"]),
             ("仅新表有", stat["only_made"])]
    for i, (k, v) in enumerate(heads, 1):
        a = ws0.cell(row=i, column=1, value=k)
        b = ws0.cell(row=i, column=2, value=v)
        a.font = b.font = FONT_B if i > 1 else FONT_H
        a.border = b.border = BORDER
        a.alignment = Alignment(horizontal="left", vertical="center")
        b.alignment = Alignment(horizontal="left", vertical="center")

    ws1 = wb.create_sheet("逐项对比")
    _sheet(ws1, ["工作表", "键", "字段", "原版", "新表", "差额", "结果"],
           rows, [14, 30, 16, 12, 12, 10, 12], "没有可比的数据")
    ws2 = wb.create_sheet("差异明细")
    _sheet(ws2, ["工作表", "键", "字段", "原版", "新表", "差额", "结果"],
           [r for r in rows if r[-1] != "一致"], [14, 30, 16, 12, 12, 10, 12],
           "全部一致，没有差异 ✔")
    wb.save(out_path)
    return {"out": out_path, "generic": stat, "total": stat["total"], "bad": stat["bad"]}


# ---------------------------------------------------------------- 费用分配查询表

QUERY_SKIP = {"会计日期", "工号", "姓名", "对应项目", "项目编号"}


def is_query(path: str) -> bool:
    """《项目研发人员费用分配查询表》：表头里有「会计日期」「应发工资」。"""
    try:
        ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
        texts = []
        for row in ws.iter_rows(min_row=1, max_row=8, max_col=25, values_only=True):
            texts += [str(v) for v in row if isinstance(v, str)]
        t = "".join(texts)
        return "会计日期" in t and "应发工资" in t
    except Exception:
        return False


def _month_of(v) -> str:
    if hasattr(v, "strftime"):
        return v.strftime("%Y%m")
    s = str(v or "").strip()
    digits = "".join(ch for ch in s if ch.isdigit())
    return digits[:6]


def parse_query(path: str) -> Dict[Tuple[str, str, str], Dict[str, float]]:
    """返回 {(项目编号, 月份, 姓名): {字段: 数值}}。"""
    ws = openpyxl.load_workbook(path, data_only=True).active
    proj = str(ws.cell(row=1, column=1).value or "").strip()

    hr = 2
    for r in range(1, min(10, ws.max_row) + 1):
        vals = [str(ws.cell(row=r, column=c).value or "") for c in range(1, ws.max_column + 1)]
        if any("姓名" in v for v in vals) and any("应发工资" in v for v in vals):
            hr = r
            break

    hdr = {}
    for c in range(1, ws.max_column + 1):
        h = str(ws.cell(row=hr, column=c).value or "").strip()
        if h:
            hdr[c] = h
    c_date = next((c for c, h in hdr.items() if "会计日期" in h), 1)
    c_name = next((c for c, h in hdr.items() if "姓名" in h), 3)
    c_proj = next((c for c, h in hdr.items() if "对应项目" in h), None)

    out: Dict[Tuple[str, str, str], Dict[str, float]] = {}
    for r in range(hr + 1, ws.max_row + 1):
        name = str(ws.cell(row=r, column=c_name).value or "").strip()
        date_v = ws.cell(row=r, column=c_date).value
        if not name or str(date_v or "").strip().startswith("合计"):
            continue
        pj = proj
        if not pj and c_proj:
            pj = str(ws.cell(row=r, column=c_proj).value or "").strip()
        key = (pj, _month_of(date_v), name)
        vals = out.setdefault(key, {})
        for c, h in hdr.items():
            if h in QUERY_SKIP:
                continue
            num = _num(ws.cell(row=r, column=c).value)
            if num is not None:
                vals[h] = round(vals.get(h, 0.0) + num, 4)
    return out


def build_query(made: str, origin: str, out_path: str, progress=None) -> dict:
    """费用分配查询表 对 费用分配查询表：按 项目+月份+姓名 匹配，逐字段比金额。"""
    new = parse_query(made)
    old = parse_query(origin)
    rows = []
    for key in sorted(set(new) | set(old)):
        a, b = old.get(key, {}), new.get(key, {})
        for f in sorted(set(a) | set(b)):
            o, g = a.get(f), b.get(f)
            if o is None:
                rows.append([*key, f, None, g, "", "仅新表有"])
            elif g is None:
                rows.append([*key, f, o, None, "", "仅原版有"])
            else:
                d = round(g - o, 4)
                rows.append([*key, f, o, g, d, "一致" if abs(d) <= TOL else "不同"])
    stat = _stat(rows)
    res = {"out": out_path, "alloc": None, "att": None, "proj": None,
           "query": stat, "total": stat["total"], "bad": stat["bad"]}
    res["sheet"] = "分配查询表核对"

    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "总结"
    ws0.column_dimensions["A"].width = 22
    ws0.column_dimensions["B"].width = 62
    head = "完全一致 ✔" if not stat["bad"] else f"有 {stat['bad']} 处对不上"
    for i, (k, v) in enumerate((
            ("核对结论", head),
            ("新表", os.path.basename(made)),
            ("原版", os.path.basename(origin)),
            ("匹配方式", "按「项目编号 + 月份 + 姓名」匹配，逐字段比金额"),
            ("比对精度", "差额 ≤ 0.005 视为一致"),
            ("核对条数", stat["total"]), ("一致", stat["same"]),
            ("数值不同", stat["diff"]), ("仅原版有", stat["only_origin"]),
            ("仅新表有", stat["only_made"])), 1):
        a = ws0.cell(row=i, column=1, value=k)
        b = ws0.cell(row=i, column=2, value=v)
        a.font = b.font = FONT_B if i > 1 else FONT_H
        a.border = b.border = BORDER
        a.alignment = Alignment(horizontal="left", vertical="center")
        b.alignment = Alignment(horizontal="left", vertical="center")

    ws1 = wb.create_sheet("分配查询表核对")
    _sheet(ws1, ["项目编号", "月份", "姓名", "字段", "原版", "新表", "差额", "结果"],
           rows, [16, 9, 13, 14, 12, 12, 10, 12], "没有可比的数据")

    ws2 = wb.create_sheet("差异明细")
    bad = [r for r in rows if r[-1] != "一致"]
    _sheet(ws2, ["项目编号", "月份", "姓名", "字段", "原版", "新表", "差额", "结果"],
           bad, [16, 9, 13, 14, 12, 12, 10, 12], "全部一致，没有差异 ✔")

    wb.save(out_path)
    return res


def _cmp(origin: Dict, made: Dict, label: str) -> list:
    """逐键比对，返回明细行 [键..., 原版, 生成, 差额, 结果]。"""
    rows = []
    for k in sorted(set(origin) | set(made)):
        o = origin.get(k)
        g = made.get(k)
        if o is None:
            res, diff = "仅生成有", ""
        elif g is None:
            res, diff = "仅原版有", ""
        else:
            d = round(g - o, 4)
            if abs(d) <= TOL:
                res, diff = "一致", 0
            else:
                res, diff = "不同", d
        rows.append([*k, o, g, diff, res])
    return rows


# ---------------------------------------------------------------- 写报告

def _sheet(ws, title_cols, rows, widths, headline):
    for j, h in enumerate(title_cols, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = FONT_H, FILL_H, CENTER, BORDER
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    r = 2
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.alignment, c.border = FONT_B, CENTER, BORDER
        res = str(row[-1])
        if res == "不同":
            for j in range(1, len(row) + 1):
                ws.cell(row=r, column=j).fill = FILL_BAD
            ws.cell(row=r, column=len(row)).font = FONT_RED
        elif res in ("仅原版有", "仅生成有"):
            for j in range(1, len(row) + 1):
                ws.cell(row=r, column=j).fill = FILL_MISS
        r += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(title_cols))}{max(1, r - 1)}"
    if not rows:
        ws.cell(row=2, column=1, value=headline).font = FONT_B


def build(alloc_made: str, att_made: str, alloc_origin: str, att_origin: str,
          out_path: str, progress=None, proj_made: str = "", proj_origin: str = "") -> dict:
    """生成核对报告。两边文件都给了才比；缺一份就跳过那份。"""
    res: dict = {"out": out_path, "alloc": None, "att": None}

    alloc_rows = att_rows = []
    if alloc_origin and os.path.exists(alloc_origin) and os.path.exists(alloc_made):
        if progress:
            progress("核对：分摊表 vs 原版 …")
        o_total, o_proj = parse_alloc(alloc_origin)
        g_total, g_proj = parse_alloc(alloc_made)
        # 合计行：把 (月份,姓名) 展开成 月份/姓名/项目=合计
        rows_total = []
        for k in sorted(set(o_total) | set(g_total)):
            o, g = o_total.get(k), g_total.get(k)
            if o is None:
                rows_total.append([k[0], k[1], "合计", None, g, "", "仅生成有"])
            elif g is None:
                rows_total.append([k[0], k[1], "合计", o, None, "", "仅原版有"])
            else:
                d = round(g - o, 4)
                rows_total.append([k[0], k[1], "合计", o, g, d,
                                   "一致" if abs(d) <= TOL else "不同"])
        # 分项目行
        rows_proj = []
        for k in sorted(set(o_proj) | set(g_proj)):
            o, g = o_proj.get(k), g_proj.get(k)
            if o is None:
                rows_proj.append([k[0], k[1], k[2], None, g, "", "仅生成有"])
            elif g is None:
                rows_proj.append([k[0], k[1], k[2], o, None, "", "仅原版有"])
            else:
                d = round(g - o, 4)
                rows_proj.append([k[0], k[1], k[2], o, g, d,
                                  "一致" if abs(d) <= TOL else "不同"])
        alloc_rows = rows_total + rows_proj
        res["alloc"] = _stat(alloc_rows)

    if att_origin and os.path.exists(att_origin) and os.path.exists(att_made):
        if progress:
            progress("核对：考勤表 vs 原版 …")
        o = parse_att(att_origin)
        g = parse_att(att_made)
        att_rows = _cmp(o, g, "考勤")
        att_rows.sort(key=lambda x: (x[0], x[1], x[2]))
        res["att"] = _stat(att_rows)

    # 项目管理表 ↔ 项目管理表（按项目编号比人名集合）
    proj_rows = []
    if proj_made and proj_origin and os.path.exists(proj_made) and os.path.exists(proj_origin):
        if progress:
            progress("核对：项目管理表 vs 原版 …")
        from . import projects as _pj
        new = _pj.parse_proj_table(proj_made)
        old = _pj.parse_proj_table(proj_origin)
        for pj in sorted(set(new) | set(old)):
            a = old.get(pj, set())
            b = new.get(pj, set())
            only_old = sorted(a - b)
            only_new = sorted(b - a)
            state = "一致" if not only_old and not only_new else \
                ("仅原版有：" + "、".join(only_old) + " " if only_old else "") + \
                ("仅新表有：" + "、".join(only_new) if only_new else "")
            proj_rows.append([pj, len(a), len(b), "、".join(only_old) or "—",
                              "、".join(only_new) or "—", state.strip()])
        res["proj"] = {
            "total": len(proj_rows),
            "same": sum(1 for r in proj_rows if r[5] == "一致"),
            "diff": sum(1 for r in proj_rows if r[5] != "一致"),
            "only_origin": 0, "only_made": 0,
            "bad": sum(1 for r in proj_rows if r[5] != "一致"),
        }

    # 写文件
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "总结"
    ws0.column_dimensions["A"].width = 22
    ws0.column_dimensions["B"].width = 64

    def kv(r, k, v, bold=False):
        a = ws0.cell(row=r, column=1, value=k)
        b = ws0.cell(row=r, column=2, value=v)
        a.font = FONT_H if bold else FONT_B
        b.font = FONT_H if bold else FONT_B
        a.border = b.border = BORDER
        a.alignment = Alignment(horizontal="left", vertical="center")
        b.alignment = Alignment(horizontal="left", vertical="center")

    kv(1, "核对结论", _verdict(res), True)
    kv(2, "生成·分摊表", os.path.basename(alloc_made))
    kv(3, "原版·分摊表", os.path.basename(alloc_origin) if alloc_origin else "（未指定）")
    kv(4, "生成·考勤表", os.path.basename(att_made))
    kv(5, "原版·考勤表", os.path.basename(att_origin) if att_origin else "（未指定）")
    if proj_made or proj_origin:
        kv(6, "新表·项目管理表", os.path.basename(proj_made) if proj_made else "（未指定）")
        kv(7, "原版·项目管理表", os.path.basename(proj_origin) if proj_origin else "（未指定）")
    kv(6, "匹配方式", "按「月份 + 姓名 + 项目」匹配，不按行号（原版按工号排序）", False)
    kv(7, "比对精度", "差值 ≤ 0.005 视为一致（3.10 与 3.1、28.113 与 28.11 都算一样）")
    r = 9
    for name, key in (("分摊表", "alloc"), ("考勤表", "att")):
        st = res.get(key)
        if not st:
            continue
        kv(r, f"{name}·核对条数", st["total"]); r += 1
        kv(r, f"{name}·一致", st["same"]); r += 1
        kv(r, f"{name}·数值不同", st["diff"]); r += 1
        kv(r, f"{name}·仅原版有", st["only_origin"]); r += 1
        kv(r, f"{name}·仅生成有", st["only_made"]); r += 1
        r += 1

    ws1 = wb.create_sheet("分摊表核对")
    _sheet(ws1, ["月份", "姓名", "项目", "原版", "生成", "差额", "结果"], alloc_rows,
           [10, 14, 16, 12, 12, 10, 12], "未核对（未指定原版分摊表）")

    ws2 = wb.create_sheet("考勤表核对")
    _sheet(ws2, ["月份", "项目", "姓名", "原版", "生成", "差额", "结果"], att_rows,
           [10, 16, 14, 12, 12, 10, 12], "未核对（未指定原版考勤表）")

    if proj_rows:
        ws_p = wb.create_sheet("项目表核对")
        _sheet(ws_p, ["项目编号", "原版人数", "新表人数", "仅原版有", "仅新表有", "结果"],
               proj_rows, [14, 10, 10, 30, 30, 30], "未核对")

    ws3 = wb.create_sheet("差异明细")
    # 差异明细统一成 7 列：项目表的行只有 6 列，先补齐再拼，避免下标越界
    bad = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6]]
           for r in alloc_rows + att_rows if r[-1] != "一致"]
    bad += [[r[0], "项目管理表", "", r[1], r[2], "", r[5]]
            for r in proj_rows if r[-1] != "一致"]
    _sheet(ws3, ["月份 / 项目", "对象", "项目", "原版", "生成", "差额", "结果"],
           bad, [14, 14, 16, 14, 14, 10, 12], "全部一致，没有差异 ✔")

    wb.save(out_path)
    return res


def _stat(rows) -> dict:
    same = sum(1 for r in rows if r[-1] == "一致")
    diff = sum(1 for r in rows if r[-1] == "不同")
    oo = sum(1 for r in rows if r[-1] == "仅原版有")
    om = sum(1 for r in rows if r[-1] == "仅生成有")
    return {"total": len(rows), "same": same, "diff": diff,
            "only_origin": oo, "only_made": om,
            "bad": diff + oo + om}


def _verdict(res) -> str:
    parts = []
    if res.get("alloc"):
        s = res["alloc"]
        parts.append("分摊表" + ("完全一致 ✔" if not s["bad"] else f"有 {s['bad']} 处对不上"))
    if res.get("att"):
        s = res["att"]
        parts.append("考勤表" + ("完全一致 ✔" if not s["bad"] else f"有 {s['bad']} 处对不上"))
    if res.get("proj"):
        s = res["proj"]
        parts.append("项目管理表" + ("完全一致 ✔" if not s["bad"] else f"有 {s['bad']} 个项目对不上"))
    if not parts:
        return "未核对（没有指定原版表）"
    return "；".join(parts)
