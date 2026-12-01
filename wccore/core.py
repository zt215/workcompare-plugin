# -*- coding: utf-8 -*-
"""
Word 工时表对比核心模块
--------------------------------------------------
职责：
1. 解析 n 个 .docx 里的所有“工时记录”小表（每个表前有 日期+项目号 的标题段落）
2. 按标题（日期 + 项目号）把不同 Word 里对应的表配对
3. 表内按“姓名 + 开始时间”做行对齐（不同 Word 的行顺序可能完全不同）
4. 逐单元格比对（时间/日期/数字做归一化，避免 8:30 与 08:30 这类假差异）
5. 输出对照 Excel：每个 Word 占一块，行对齐，差异单元格标红 + 差异清单
"""
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional, Sequence, Tuple

from .docx_lite import Document, DocxTable, Paragraph

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 常量

VERSION = "3.1.1"

DEFAULT_HEADERS = ["日期", "星期", "姓名", "次数", "研发开始时间",
                   "研发结束时间", "研发时长", "参与项目", "签字"]

COL_DATE, COL_WEEK, COL_NAME, COL_TIMES = 0, 1, 2, 3
COL_START, COL_END, COL_HOURS, COL_PROJ, COL_SIGN = 4, 5, 6, 7, 8

# 差异单元格配色（浅红底 + 深红字 / 缺失行灰底）
FILL_DIFF = PatternFill("solid", fgColor="FFC7CE")
FILL_MISSING = PatternFill("solid", fgColor="D9D9D9")
FILL_TITLE = PatternFill("solid", fgColor="DDEBF7")
FILL_SUB = PatternFill("solid", fgColor="F2F2F2")
FILL_HEAD = PatternFill("solid", fgColor="E9EFF7")
FILL_OVERVIEW = PatternFill("solid", fgColor="FFF2CC")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")

FONT_DIFF = Font(name="微软雅黑", size=9, color="9C0006", bold=True)
FONT_BODY = Font(name="微软雅黑", size=9, color="000000")
FONT_BODY_GRAY = Font(name="微软雅黑", size=9, color="808080", italic=True)
FONT_HEAD = Font(name="微软雅黑", size=9, bold=True, color="1F3864")
FONT_TITLE = Font(name="微软雅黑", size=11, bold=True, color="1F3864")
FONT_SMALL = Font(name="微软雅黑", size=8, color="595959")

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

# ---------------------------------------------------------------- 文本归一化

_SPACE_RE = re.compile(r"\s+")
# 注意：只把 : 和 ：当时间分隔符。若把 . 也算进去，“研发时长 3.00” 会被误判成 03:00
_TIME_RE = re.compile(r"^(\d{1,2})\s*[:：]\s*(\d{1,2})(?:\s*[:：]\s*(\d{1,2}))?$")
_DATE_RE = re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$")
_NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")


def norm(s: Optional[str]) -> str:
    """去空白 + 全角转半角，用于比对。"""
    if s is None:
        return ""
    s = str(s).replace("\u3000", " ").replace("\xa0", " ")
    s = s.replace("\n", "").replace("\r", "").replace("\t", "")
    s = unicodedata.normalize("NFKC", s)
    return _SPACE_RE.sub("", s)


def norm_time(s: str) -> Optional[str]:
    m = _TIME_RE.match(norm(s))
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    if h > 24 or mi > 59:
        return None
    return f"{h:02d}:{mi:02d}"


def norm_date(s: str) -> Optional[str]:
    m = _DATE_RE.match(norm(s))
    if not m:
        return None
    return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"


def to_num(s: str) -> Optional[float]:
    t = norm(s)
    if not t or not _NUM_RE.match(t):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def same_value(a: str, b: str) -> bool:
    """两个单元格是否等价（忽略时间格式、数字尾零、空格差异）。"""
    ta, tb = norm(a), norm(b)
    if ta == tb:
        return True
    da, db = norm_date(ta), norm_date(tb)
    if da and db:
        return da == db
    xa, xb = norm_time(ta), norm_time(tb)
    if xa and xb:
        return xa == xb
    na, nb = to_num(ta), to_num(tb)
    if na is not None and nb is not None:
        return abs(na - nb) < 1e-6
    return False


def display(v: str) -> str:
    """写进 Excel 的展示值：时间补零、日期补零，其余原样。"""
    t = norm(v)
    if not t:
        return ""
    d = norm_date(t)
    if d:
        return d
    x = norm_time(t)
    if x:
        return x
    return t


# ---------------------------------------------------------------- 数据结构

@dataclass
class RowData:
    values: List[str]
    order: int          # 在该表内的行号（0 起）
    extra: bool = False  # 是否为无法配对的孤立行


@dataclass
class TableBlock:
    key: Tuple[str, str]          # (日期, 项目号)
    title: str
    headers: List[str] = field(default_factory=list)
    rows: List[RowData] = field(default_factory=list)


@dataclass
class DocData:
    path: str
    name: str
    blocks: Dict[Tuple[str, str], TableBlock] = field(default_factory=dict)
    table_count: int = 0
    row_count: int = 0
    notes: List[str] = field(default_factory=list)


@dataclass
class Record:
    """跨文件对齐后的一行记录。rows: 文件序号 -> RowData"""
    rows: Dict[int, RowData] = field(default_factory=dict)
    sort_key: Tuple[int, int] = (9999, 9999)
    diffs: List[Tuple[int, str, List[Tuple[int, str]]]] = field(default_factory=list)
    missing: List[int] = field(default_factory=list)

    @property
    def name(self) -> str:
        for i in sorted(self.rows):
            r = self.rows[i]
            idx = COL_NAME if len(r.values) > COL_NAME else 0
            return display(r.values[idx])
        return ""


@dataclass
class GroupResult:
    key: Tuple[str, str]
    records: List[Record] = field(default_factory=list)
    diff_count: int = 0
    docs_with_table: List[int] = field(default_factory=list)
    headers: List[str] = field(default_factory=list)
    raw: Dict[int, List[RowData]] = field(default_factory=dict)
    solo: bool = False          # 有多个文件参与对比，但这张表只有一份文件有


# ---------------------------------------------------------------- 解析 docx

def _iter_blocks(doc):
    """按文档顺序产出 (最近的标题文字, 表格)。"""
    body = doc.element.body
    last_title = ""
    for child in body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            txt = Paragraph(child, doc).text.strip()
            if txt:
                last_title = txt
        elif tag == "tbl":
            yield last_title, DocxTable(child, doc)


def _parse_title(title: str) -> Tuple[Tuple[str, str], str]:
    """从标题里抓 日期 + 项目号，抓不到就用标题本身当键。"""
    t = title
    d = norm_date(t)
    if not d:
        d = ""
    pm = re.search(r"([A-Za-z]{2,}\s*[-\u2013\u2014]\s*\d+)", t)
    p = norm(pm.group(1)) if pm else ""
    if not d:
        dm = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", t)
        if dm:
            d = f"{dm.group(1)}-{int(dm.group(2)):02d}-{int(dm.group(3)):02d}"
    if d or p:
        return (d, p), t
    return (norm(t), ""), t


def _row_texts(row) -> List[str]:
    """原封不动取单元格文字（只去掉首尾空白和换行），Excel 里要跟 Word 一字不差。"""
    out = []
    for c in row.cells:
        out.append(c.text.replace("\r", "").replace("\n", " ").strip())
    return out


def _dedupe_header(cells: Sequence[str]) -> List[str]:
    out: List[str] = []
    for c in cells:
        if not out or norm(out[-1]) != norm(c):
            out.append(c)
    return out


def _find_header_row(rows: List[List[str]]) -> int:
    for i, r in enumerate(rows[:4]):
        joined = "".join(norm(x) for x in r)
        if "姓名" in joined and ("日期" in joined or "开始" in joined):
            return i
    return -1


def _mode_value(rows: List[List[str]], idx: int, is_proj: bool = False) -> str:
    """表体里出现最多的值（用于标题抓不到日期/项目号时补键）。"""
    cnt: Dict[str, int] = {}
    for r in rows:
        if idx >= len(r):
            continue
        v = norm(r[idx])
        if not v:
            continue
        if not is_proj:
            v = norm_date(v) or v
        cnt[v] = cnt.get(v, 0) + 1
    if not cnt:
        return ""
    return max(cnt.items(), key=lambda kv: kv[1])[0]


def parse_docx(path: str) -> DocData:
    name = os.path.basename(path)
    doc = Document(path)
    data = DocData(path=path, name=name)

    for title, tbl in _iter_blocks(doc):
        try:
            raw_rows = [_row_texts(r) for r in tbl.rows]
        except Exception as exc:  # 损坏表格直接跳过
            data.notes.append(f"表格解析失败：{exc}")
            continue
        if not raw_rows:
            continue
        h = _find_header_row(raw_rows)
        if h < 0:
            # 认不出「工时表」标准表头的，当通用表格处理：取第一行有多列内容的当表头
            h = next((i for i, r in enumerate(raw_rows)
                      if sum(1 for v in r if norm(v)) >= 2), -1)
            if h < 0 or len(raw_rows) - h < 2:
                data.notes.append(f"跳过空表/单列表：{title[:30]}")
                continue
        headers = _dedupe_header(raw_rows[h])
        if not headers:
            continue
        width = len(headers)
        body_vals: List[List[str]] = []
        for r in raw_rows[h + 1:]:
            vals = list(r[:width]) + [""] * max(0, width - len(r))
            if not any(norm(v) for v in vals):
                continue
            if _dedupe_header(vals) == headers or norm("".join(vals)) == norm("".join(headers)):
                continue  # 跨页重复表头
            body_vals.append(vals)
        if not body_vals:
            continue

        key, ttl = _parse_title(title)
        # 标题里抓不到日期/项目号时，从表体里补（取出现最多的值）
        if not key[0]:
            key = (_mode_value(body_vals, _col_index(headers, "日期", COL_DATE)), key[1])
        if not key[1]:
            key = (key[0], _mode_value(body_vals, _col_index(headers, "项目", COL_PROJ), is_proj=True))

        # 通用表格：标题抓不到日期/项目，就用标题文字当键（两个文件同标题即可对上）
        if not key[0] and not key[1]:
            key = (norm(ttl or title)[:60] or f"表{len(data.blocks) + 1}", "")

        block = data.blocks.get(key)
        if block is None:
            block = TableBlock(key=key, title=ttl, headers=headers)
            data.blocks[key] = block
        elif len(headers) > len(block.headers):
            block.headers = headers

        for vals in body_vals:
            if block.rows and block.rows[-1].values == vals:
                continue  # 跨页拆分造成的重复行
            block.rows.append(RowData(values=vals, order=len(block.rows)))
        data.table_count += 1
        data.row_count = sum(len(b.rows) for b in data.blocks.values())

    return data


# ---------------------------------------------------------------- 行对齐

def _name_of(row: RowData, headers: List[str]) -> str:
    i = _col_index(headers, "姓名", COL_NAME)
    return norm(row.values[i]) if i < len(row.values) else ""


def _start_of(row: RowData, headers: List[str]) -> str:
    i = _col_index(headers, "研发开始时间", COL_START)
    if i >= len(row.values):
        return ""
    return norm_time(row.values[i]) or norm(row.values[i])


def _end_of(row: RowData, headers: List[str]) -> str:
    i = _col_index(headers, "研发结束时间", COL_END)
    if i >= len(row.values):
        return ""
    return norm_time(row.values[i]) or norm(row.values[i])


def _col_index(headers: Sequence[str], keyword: str, default: int) -> int:
    for i, h in enumerate(headers):
        if keyword in norm(h):
            return i
    return default if default < len(headers) else 0


def _union_headers(blocks: List[TableBlock]) -> List[str]:
    """多文件表头取并集，保持出现顺序；以第一个表为准补齐。"""
    base = list(blocks[0].headers) if blocks else list(DEFAULT_HEADERS)
    for b in blocks[1:]:
        for i, h in enumerate(b.headers):
            if i >= len(base):
                base.append(h)
            elif norm(h) and not norm(base[i]):
                base[i] = h
    return base


def _remap(row: RowData, old: List[str], new: List[str]) -> RowData:
    """按表头关键字把行值映射到统一列序。"""
    vals = [""] * len(new)
    for i, h in enumerate(new):
        j = next((k for k, oh in enumerate(old) if norm(oh) == norm(h)), None)
        if j is None:
            for k, oh in enumerate(old):
                if norm(oh) and (norm(oh) in norm(h) or norm(h) in norm(oh)):
                    j = k
                    break
        if j is not None and j < len(row.values):
            vals[i] = row.values[j]
    return RowData(values=vals, order=row.order)


def stamp() -> str:
    """精确到秒的时间戳，避免同一分钟多次生成互相覆盖。"""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def unique_path(path: str) -> str:
    """同名文件已存在时自动加 _2、_3 …"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while os.path.exists(f"{base}_{i}{ext}"):
        i += 1
    return f"{base}_{i}{ext}"


def _val(row: RowData, i: int) -> str:
    return row.values[i] if i < len(row.values) else ""


def _time_key(row: RowData, date_i: int, start_i: int) -> Tuple[str, str]:
    d = norm_date(_val(row, date_i)) or norm(_val(row, date_i))
    s = norm_time(_val(row, start_i)) or norm(_val(row, start_i))
    return d, s


def align_group(blocks: Dict[int, TableBlock], strict: bool = False) -> GroupResult:
    """硬对照：不排序、不按姓名配对，第 N 行就对第 N 行，逐字段比。

    口径（用户确认）：同一个程序跑两遍导出的两张表，本应一模一样。
    所以行顺序不同、人名顺序不同，本身就是"不一样"，必须标出来。
    只做一件事：去掉同一文件内完全重复的行（Word 分页把一张表拆成两段时，
    表头和"项目负责人签字"行会重复出现，那是排版产物，不是真实数据行）。
    """
    docs = sorted(blocks)
    headers = _union_headers([blocks[d] for d in docs])

    rows_by_doc: Dict[int, List[RowData]] = {}
    for d in docs:
        seen = set()
        rows: List[RowData] = []
        for r in [_remap(x, blocks[d].headers, headers) for x in blocks[d].rows]:
            sig = tuple(norm(v) for v in r.values)
            if sig in seen:
                continue
            seen.add(sig)
            rows.append(r)
        rows_by_doc[d] = rows      # 保持 Word 里的原始行序，绝不重排

    n_max = max((len(v) for v in rows_by_doc.values()), default=0)
    records: List[Record] = []
    for i in range(n_max):
        rec = Record()
        for d in docs:
            rows = rows_by_doc[d]
            if i < len(rows):
                rec.rows[d] = rows[i]
        rec.sort_key = (0, i)
        records.append(rec)

    for rec in records:
        rec.missing = [d for d in docs if d not in rec.rows]
        rec.diffs = []
        for ci in range(len(headers)):
            values = []
            for d in docs:
                r = rec.rows.get(d)
                values.append(("" if r is None else (r.values[ci] if ci < len(r.values) else ""), d))
            present = [v for v, d in values if d in rec.rows]
            if len(present) < 2:
                continue
            first = present[0]
            # strict=True：连 8:30 与 08:30、3.5 与 3.50 都算不同（跑两遍程序时筛不确定性用）
            bad = [d for v, d in values if d in rec.rows and not (first == v if strict else same_value(first, v))]
            if bad:
                rec.diffs.append((ci, headers[ci], values))

    res = GroupResult(key=blocks[docs[0]].key, docs_with_table=docs, records=records,
                      headers=headers, raw=rows_by_doc)
    res.solo = len(docs) == 1
    res.diff_count = sum(len(r.diffs) for r in records) + sum(len(r.missing) for r in records)
    return res


# ---------------------------------------------------------------- Excel 输出

COL_WIDTHS = [11, 7.5, 13, 5.5, 11, 11, 7.5, 14, 6.5]
# 每块最前面加一列“原行号”：该行在源 Word 那张表里是第几行，
# 用来证明块里的值确实来自各自文件，而不是被第一块覆盖
BLOCK_COLS = list(DEFAULT_HEADERS)
COL_WIDTHS_ALL = COL_WIDTHS[:]


def _short(name: str, n: int = 26) -> str:
    return name if len(name) <= n else name[: n - 9] + "..." + name[-6:]


class ExcelWriter:
    def __init__(self, docs: List[DocData], groups: List[GroupResult],
                 ignore_cols: Sequence[str] = ("签字",), keep_original: bool = True):
        self.docs = docs
        self.groups = groups
        self.keep_original = keep_original
        self.ignore = {norm(c) for c in ignore_cols}
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "对比总表"
        self.diff_rows: List[list] = []
        self._group_rows: List[Tuple[int, int, str]] = []   # (起始行, 结束行, 标题)

    # ---------- 主表
    def _setup_columns(self):
        n = len(self.docs)
        ws = self.ws
        col = 1
        for i in range(n):
            for w in COL_WIDTHS_ALL:
                ws.column_dimensions[get_column_letter(col)].width = w
                col += 1
            if i < n - 1:
                ws.column_dimensions[get_column_letter(col)].width = 2.2
                col += 1
        ws.column_dimensions[get_column_letter(col)].width = 2.2
        col += 1
        ws.column_dimensions[get_column_letter(col)].width = 16
        ws.column_dimensions[get_column_letter(col + 1)].width = 42

    def _write_group(self, g: GroupResult, row: int) -> int:
        ws = self.ws
        n = len(self.docs)
        date, proj = g.key
        title = f"{date} {proj} 工时记录".strip()
        block_w = len(BLOCK_COLS)

        # 第一行：表名（跨所有块），后面带上差异统计
        total_w = n * block_w + (n - 1) + 1 + 2
        if g.solo and len(self.docs) > 1:
            who = "、".join(f"[{d + 1}]" for d in g.docs_with_table)
            stat = (f"{len(g.records)} 行 · ⚠ 只有 {who} 这份文件有这张表，"
                    f"其余 {len(self.docs) - 1} 份没有，无法对比")
        else:
            stat = f"{len(g.records)} 行 · " + ("0 处差异 ✔" if g.diff_count == 0 and not any(r.missing for r in g.records)
                                              else f"{sum(1 for r in g.records if r.diffs or r.missing)} 行有差异，共 {g.diff_count} 处")
        ws.cell(row=row, column=1, value=f"{title}    ｜    {stat}")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_w)
        c = ws.cell(row=row, column=1)
        c.font = FONT_TITLE
        c.fill = FILL_OVERVIEW
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.border = BORDER
        ws.row_dimensions[row].height = 22

        # 第二行：每个文件一块的来源说明
        row2 = row + 1
        col = 1
        for i in range(n):
            has = i in g.docs_with_table
            txt = f"{i + 1}. {_short(self.docs[i].name)}" + ("" if has else "（该文件无此表）")
            ws.cell(row=row2, column=col, value=txt)
            ws.merge_cells(start_row=row2, start_column=col, end_row=row2, end_column=col + block_w - 1)
            cc = ws.cell(row=row2, column=col)
            cc.font = FONT_SMALL if has else FONT_BODY_GRAY
            cc.fill = FILL_TITLE
            cc.alignment = LEFT
            cc.border = BORDER
            col += block_w + (1 if i < n - 1 else 0)
        # 第三行：列名（差异两列与第二行纵向合并）
        row3 = row + 2
        col = 1
        for i in range(n):
            for j, h in enumerate(BLOCK_COLS):
                cc = ws.cell(row=row3, column=col + j, value=h)
                cc.font = FONT_HEAD
                cc.fill = FILL_HEAD
                cc.alignment = CENTER
                cc.border = BORDER
            col += block_w + (1 if i < n - 1 else 0)
        for j, h in ((col + 1, "差异字段"), (col + 2, "各文件取值 / 说明")):
            c = ws.cell(row=row3, column=j, value=h)
            ws.merge_cells(start_row=row2, start_column=j, end_row=row3, end_column=j)
            c.font = FONT_HEAD
            c.fill = FILL_TITLE
            c.alignment = CENTER
            c.border = BORDER
            ws.cell(row=row2, column=j).border = BORDER
        ws.row_dimensions[row3].height = 30

        # 数据行
        r = row3 + 1
        for rec in g.records:
            diff_names = {hname for _, hname, _ in rec.diffs}
            col = 1
            for i in range(n):
                rd = rec.rows.get(i)
                for j, colname in enumerate(BLOCK_COLS):
                    if rd is None:
                        cell = ws.cell(row=r, column=col + j, value="（缺行）")
                        cell.fill = FILL_MISSING
                        cell.font = FONT_BODY_GRAY
                    else:
                        cell = ws.cell(row=r, column=col + j, value=_val(rd, j))
                        if colname in diff_names and colname not in self.ignore:
                            cell.fill = FILL_DIFF
                            cell.font = FONT_DIFF
                        else:
                            cell.font = FONT_BODY
                    cell.border = BORDER
                    cell.alignment = CENTER
                col += block_w + (1 if i < n - 1 else 0)

            # 差异说明
            parts: List[str] = []
            fields: List[str] = []
            if rec.missing:
                parts.append("整行缺失：缺少 " + "、".join(f"[{d + 1}]" for d in rec.missing))
                fields.append("整行缺失")
            for ci, hname, values in rec.diffs:
                if hname in self.ignore:
                    continue
                detail = " / ".join(f"[{d + 1}]{v or '(空)'}" for v, d in values)
                parts.append(f"{hname}：{detail}")
                fields.append(hname)
            if parts:
                parts.append("（行位置：" + " ".join(
                    f"[{d + 1}]第{rec.rows[d].order + 1}行" for d in sorted(rec.rows)) + "）")
            c1 = ws.cell(row=r, column=col + 1, value=("、".join(fields) if fields else ""))
            c2 = ws.cell(row=r, column=col + 2, value=("\n".join(parts) if parts else ""))
            for cc in (c1, c2):
                cc.border = BORDER
                cc.alignment = LEFT
                cc.font = FONT_BODY
            if parts:
                c1.fill = FILL_DIFF
                c1.font = FONT_DIFF
                c2.font = FONT_DIFF
                ws.row_dimensions[r].height = min(14 * max(1, len(parts)), 96)

            # 差异清单（明细表用）
            if parts:
                for ci, hname, values in rec.diffs:
                    if hname in self.ignore:
                        continue
                    self.diff_rows.append([
                        self._group_no, g.key[0], g.key[1], rec.name, hname,
                        " ".join(f"[{d + 1}]第{rec.rows[d].order + 1}行" for d in sorted(rec.rows)),
                        *[(v or "(空)") if d in rec.rows else "（缺行）" for v, d in values],
                    ])
                if rec.missing:
                    self.diff_rows.append([
                        self._group_no, g.key[0], g.key[1], rec.name, "整行缺失",
                        " ".join(f"[{d + 1}]第{rec.rows[d].order + 1}行" for d in sorted(rec.rows)),
                        *[("（缺行）" if i in rec.missing else "有") for i in range(n)],
                    ])
            r += 1

        self._group_rows.append((row, r - 1, title))
        return r + 1  # 组间空一行

    def build(self, out_path: str, progress=None):
        ws = self.ws
        self._setup_columns()
        row = 1
        for gi, g in enumerate(self.groups, 1):
            self._group_no = gi
            row = self._write_group(g, row)
            if progress and gi % 10 == 0:
                progress(f"已写入 {gi}/{len(self.groups)} 张表")
        ws.freeze_panes = "A4"
        ws.sheet_view.zoomScale = 90
        self._write_diff_sheet()
        self._write_doc_sheet()
        self._write_readme()
        self.wb.save(out_path)

    # ---------- 原样对照：数据 100% 照抄 Word（原值 + 原行序），差异直接标在格子上
    def _write_original_sheet(self):
        ws = self.wb.create_sheet("原样对照")
        n = len(self.docs)
        block_w = len(DEFAULT_HEADERS) + 1     # 9 个数据列 + 1 个「本行差异」
        col = 1
        for i in range(n):
            for w in COL_WIDTHS:
                ws.column_dimensions[get_column_letter(col)].width = w
                col += 1
            ws.column_dimensions[get_column_letter(col)].width = 15
            col += 1
            if i < n - 1:
                ws.column_dimensions[get_column_letter(col)].width = 2.2
                col += 1
        total_w = n * block_w + max(0, n - 1)

        note = ws.cell(row=1, column=1,
                       value="本页 = 把每个 Word 原封不动搬过来并排（原始取值、原始行序，不补零、不重排）。"
                             "红色 = 这一格与其他文件不一样，每块最后一列「本行差异」写明差在哪几列。"
                             "注意：各文件行序不同，同一个人在两块里的上下位置不一样；要看“同一行逐字段对照”，翻到「对齐对照」页。")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_w)
        note.font = FONT_SMALL
        note.alignment = LEFT

        row = 3
        for g in self.groups:
            date, proj = g.key
            hdrs = g.headers or DEFAULT_HEADERS
            pos = {norm(h): k for k, h in enumerate(hdrs)}

            # 差异标记：按行对象身份记，直接标回它在 Word 里的那一行
            marks: Dict[int, set] = {}
            alone: Dict[int, bool] = {}
            for rec in g.records:
                names = {h for _, h, _ in rec.diffs if h not in self.ignore}
                for d, rd in rec.rows.items():
                    if names:
                        marks[id(rd)] = names
                    if len(rec.rows) == 1:
                        alone[id(rd)] = True
            bad_rows = sum(1 for r2 in g.records if r2.diffs or r2.missing)
            stat = "全部一致 ✔" if not bad_rows else f"{bad_rows} 行有差异"

            ws.cell(row=row, column=1, value=f"{date} {proj} 工时记录    ｜    {stat}")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_w)
            c = ws.cell(row=row, column=1)
            c.font = FONT_TITLE
            c.fill = FILL_OVERVIEW
            c.alignment = Alignment(horizontal="left", vertical="center")
            c.border = BORDER
            ws.row_dimensions[row].height = 22

            name_row = row + 1
            head_row = row + 2
            for i in range(n):
                base = 1 + i * (block_w + 1)
                has = i in g.docs_with_table
                txt = f"{i + 1}. {_short(self.docs[i].name)}" + (
                    f"（原表 {len(g.raw.get(i, []))} 行）" if has else "（无此表）")
                ws.cell(row=name_row, column=base, value=txt)
                ws.merge_cells(start_row=name_row, start_column=base,
                               end_row=name_row, end_column=base + block_w - 1)
                cc = ws.cell(row=name_row, column=base)
                cc.font = FONT_SMALL if has else FONT_BODY_GRAY
                cc.fill = FILL_TITLE
                cc.alignment = LEFT
                cc.border = BORDER
                for j, h in enumerate(list(DEFAULT_HEADERS) + ["本行差异"]):
                    hc = ws.cell(row=head_row, column=base + j, value=h)
                    hc.font = FONT_HEAD
                    hc.fill = FILL_HEAD
                    hc.alignment = CENTER
                    hc.border = BORDER

            data_row = head_row + 1
            max_len = 0
            for i in range(n):
                rows = g.raw.get(i, [])
                max_len = max(max_len, len(rows))
                base = 1 + i * (block_w + 1)
                for x, rd in enumerate(rows):
                    nm = marks.get(id(rd), set())
                    for j, h in enumerate(DEFAULT_HEADERS):
                        k = pos.get(norm(h))
                        v = "" if k is None else _val(rd, k)
                        cc = ws.cell(row=data_row + x, column=base + j, value=v)
                        cc.border = BORDER
                        cc.alignment = CENTER
                        if h in nm:
                            cc.fill = FILL_DIFF
                            cc.font = FONT_DIFF
                        else:
                            cc.font = FONT_BODY
                    tag = "、".join(sorted(nm)) if nm else (
                        "其他文件无此行" if alone.get(id(rd)) else "")
                    tc = ws.cell(row=data_row + x, column=base + len(DEFAULT_HEADERS), value=tag)
                    tc.border = BORDER
                    tc.alignment = LEFT
                    tc.font = FONT_DIFF if tag else FONT_SMALL
            row = data_row + max(max_len, 1) + 2

        ws.sheet_view.zoomScale = 90

    # ---------- 差异清单
    def _write_diff_sheet(self):
        ws = self.wb.create_sheet("差异清单")
        heads = ["序号", "日期", "项目", "姓名", "差异字段", "各文件行号"] + \
                [f"[{i + 1}] {_short(d.name, 20)}" for i, d in enumerate(self.docs)]
        for j, h in enumerate(heads, 1):
            c = ws.cell(row=1, column=j, value=h)
            c.font = FONT_HEAD
            c.fill = FILL_HEAD
            c.alignment = CENTER
            c.border = BORDER
        widths = [6, 12, 15, 14, 14, 22] + [18] * len(self.docs)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        r = 2
        for i, dr in enumerate(self.diff_rows, 1):
            ws.cell(row=r, column=1, value=i)
            for j, v in enumerate(dr, 2):
                ws.cell(row=r, column=j, value=v)
            for j in range(1, len(heads) + 1):
                c = ws.cell(row=r, column=j)
                c.border = BORDER
                c.font = FONT_BODY
                c.alignment = CENTER if j <= 1 else LEFT
            ws.cell(row=r, column=5).fill = FILL_DIFF
            r += 1
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{max(1, r - 1)}"
        if not self.diff_rows:
            ws.cell(row=2, column=1, value="所有文件的表格数据完全一致，未发现差异。").font = FONT_BODY

    # ---------- 文件清单
    def _write_doc_sheet(self):
        ws = self.wb.create_sheet("文件清单")
        heads = ["序号", "文件名", "路径", "识别到的表数量", "数据行数", "对比说明"]
        for j, h in enumerate(heads, 1):
            c = ws.cell(row=1, column=j, value=h)
            c.font = FONT_HEAD
            c.fill = FILL_HEAD
            c.alignment = CENTER
            c.border = BORDER
        for j, w in enumerate([6, 46, 60, 14, 12, 40], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        for i, d in enumerate(self.docs, 1):
            notes = "；".join(d.notes[:3]) if d.notes else ""
            vals = [i, d.name, d.path, len(d.blocks), sum(len(b.rows) for b in d.blocks.values()), notes]
            for j, v in enumerate(vals, 1):
                c = ws.cell(row=i + 1, column=j, value=v)
                c.font = FONT_BODY
                c.border = BORDER
                c.alignment = LEFT
        foot = len(self.docs) + 3
        fc = ws.cell(row=foot, column=1,
                     value=f"由 Word工时对比 v{VERSION} 生成 · {datetime.now():%Y-%m-%d %H:%M}")
        ws.merge_cells(start_row=foot, start_column=1, end_row=foot, end_column=len(heads))
        fc.font = FONT_SMALL
        fc.alignment = LEFT

    # ---------- 说明
    def _write_readme(self):
        ws = self.wb.create_sheet("对比规则说明")
        ws.column_dimensions["A"].width = 100
        lines = [
            (f"Word 工时表对比说明（v{VERSION}）", FONT_TITLE),
            ("", FONT_BODY),
            ("1. 配对方式：每个 Word 里有多张《某日期 + 某项目 工时记录》的表，工具按“日期 + 项目号”把不同文件里对应的表配成一组。", FONT_BODY),
            ("2. 行对齐：表内按“姓名 + 研发开始时间”对齐，不依赖行顺序（各文件的行顺序可能完全不同）。", FONT_BODY),
            ("3. 单元格比对：先做归一化再比较——去掉所有空格/换行、全角转半角、时间 8:30 与 08:30 视为相同、数字 3.5 与 3.50 视为相同。", FONT_BODY),
            ("4. 标记方式：只要某个字段在不同文件里不一致，该字段在所有文件中的单元格都会标成浅红底 + 深红字，右侧“差异字段 / 各文件取值”写清每个文件的实际值，[1][2] 对应“文件清单”里的序号。", FONT_BODY),
            ("5. 整行缺失：某文件缺少这一行时，该块显示灰色“（缺行）”，并在差异说明中标注“整行缺失”。", FONT_BODY),
            ("6. 差异清单：第二个工作表列出全部差异明细，可按列筛选，方便逐条核对。", FONT_BODY),
            ("7. “签字”列通常为空，默认不参与差异判定（可在工具里改）。", FONT_BODY),
        ]
        for i, (t, f) in enumerate(lines, 1):
            c = ws.cell(row=i, column=1, value=t)
            c.font = f
            c.alignment = Alignment(wrap_text=True, vertical="center")


# ---------------------------------------------------------------- 对外入口

def compare_files(paths: Sequence[str], out_path: str,
                  ignore_cols: Sequence[str] = ("签字",), progress=None,
                  limit_groups: Optional[int] = None,
                  keep_original: bool = True, strict: bool = False,
                  template: Optional[str] = None, alloc_out: Optional[str] = None,
                  make_alloc: bool = True,
                  att_template: Optional[str] = None, att_out: Optional[str] = None,
                  make_att: bool = True,
                  origin_alloc: Optional[str] = None, origin_att: Optional[str] = None,
                  recon_out: Optional[str] = None, make_recon: bool = True) -> dict:
    # 模板默认走内置的（用户目录），保证不选模板也能直接出两张表
    if make_alloc and not template:
        try:
            from . import templates_lite as _t
            template = _t.get("alloc")
        except Exception:
            template = None
    if make_att and not att_template:
        try:
            from . import templates_lite as _t
            att_template = _t.get("att")
        except Exception:
            att_template = None

    docs: List[DocData] = []
    for i, p in enumerate(paths, 1):
        if progress:
            progress(f"正在读取 ({i}/{len(paths)})：{os.path.basename(p)}")
        docs.append(parse_docx(p))

    # 先做一次“表能不能对上”的体检：如果某份文件的表键与其他文件完全不重叠，
    # 说明它装的是另一批数据（日期/项目都不同），而不是解析失败，要明确告诉用户
    key_sets = [set(d.blocks) for d in docs]
    for i, d in enumerate(docs):
        others = set().union(*[k for j, k in enumerate(key_sets) if j != i]) if len(docs) > 1 else set()
        if not d.blocks:
            d.notes.append("没有解析到任何工时表")
            continue
        shared = key_sets[i] & others
        if len(docs) > 1 and not shared:
            sample = "、".join(f"{a} {b}" for a, b in sorted(key_sets[i])[:2])
            if progress:
                progress(f"⚠ {d.name} 与其他文件的表完全对不上（它的是 {sample} …）")
            d.notes.append(f"与其他文件的表无法匹配：本文件的表是「{sample} …」，"
                           f"共 {len(key_sets[i])} 张，日期/项目都与其它文件不同")
        elif len(docs) > 1 and len(shared) < len(key_sets[i]) * 0.6:
            d.notes.append(f"只有 {len(shared)}/{len(key_sets[i])} 张表能与其他文件匹配")

    all_keys: List[Tuple[str, str]] = []
    for d in docs:
        for k in d.blocks:
            if k not in all_keys:
                all_keys.append(k)
    def _key_order(k):
        date, proj = k
        return (date, proj)
    all_keys.sort(key=_key_order)
    if limit_groups:
        all_keys = all_keys[:limit_groups]

    groups: List[GroupResult] = []
    for gi, k in enumerate(all_keys, 1):
        blocks = {i: d.blocks[k] for i, d in enumerate(docs) if k in d.blocks}
        if len(blocks) < 1:
            continue
        g = align_group(blocks, strict=strict)
        groups.append(g)
        if progress and gi % 20 == 0:
            progress(f"正在比对 {gi}/{len(all_keys)} 张表")

    if progress:
        progress("正在生成 Excel …")
    writer = ExcelWriter(docs, groups, ignore_cols=ignore_cols, keep_original=keep_original)
    writer.build(out_path, progress=progress)

    total_diff = sum(g.diff_count for g in groups)
    bad_groups = [g for g in groups if g.diff_count]
    solo_groups = [g for g in groups if g.solo and len(docs) > 1]

    # 验证通过（所有文件完全一致）时，额外生成月度分摊表
    alloc_info = None
    alloc_err = ""
    if make_alloc and template and total_diff == 0 and len(docs) >= 2:
        try:
            from . import allocation
            out_alloc = alloc_out or os.path.join(
                os.path.dirname(os.path.abspath(out_path)),
                unique_path(f"月度分摊表_{stamp()}.xlsx"))
            if progress:
                progress("验证一致 ✔ 正在生成月度分摊表 …")
            alloc_info = allocation.build([docs[0]], template, out_alloc,
                                          progress=progress)
        except Exception as exc:
            alloc_err = f"{type(exc).__name__}: {exc}"
            if progress:
                progress(f"分摊表生成失败：{alloc_err}")

    # 考勤表（同样只在验证一致时生成）
    att_info = None
    att_err = ""
    if make_att and att_template and total_diff == 0 and len(docs) >= 2:
        try:
            from . import attendance
            out_att = att_out or os.path.join(
                os.path.dirname(os.path.abspath(out_path)),
                unique_path(f"月考勤表_{stamp()}.xlsx"))
            if progress:
                progress("正在生成月考勤表 …")
            att_info = attendance.build([docs[0]], att_template, out_att, progress=progress)
        except Exception as exc:
            att_err = f"{type(exc).__name__}: {exc}"
            if progress:
                progress(f"考勤表生成失败：{att_err}")

    # 与原版表核对（按 月份+姓名+项目 匹配，不按行号）
    recon_info = None
    recon_err = ""
    if make_recon and (origin_alloc or origin_att) and (alloc_info or att_info):
        try:
            from . import reconcile
            out_recon = recon_out or os.path.join(
                os.path.dirname(os.path.abspath(out_path)),
                unique_path(f"核对报告_{stamp()}.xlsx"))
            recon_info = reconcile.build(
                alloc_info["out"] if alloc_info else "",
                att_info["out"] if att_info else "",
                origin_alloc or "", origin_att or "",
                out_recon, progress=progress)
        except Exception as exc:
            recon_err = f"{type(exc).__name__}: {exc}"
            if progress:
                progress(f"核对报告生成失败：{recon_err}")

    return {
        "out": out_path,
        "docs": len(docs),
        "groups": len(groups),
        "diff_groups": len(bad_groups),
        "diff_cells": total_diff,
        "diff_rows": len(writer.diff_rows),
        "solo_groups": len(solo_groups),
        "solo_samples": [" ".join(g.key) for g in solo_groups[:3]],
        "alloc": alloc_info,
        "alloc_err": alloc_err,
        "attendance": att_info,
        "attendance_err": att_err,
        "reconcile": recon_info,
        "reconcile_err": recon_err,
        "docs_data": docs,
    }
