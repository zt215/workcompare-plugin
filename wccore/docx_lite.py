# -*- coding: utf-8 -*-
"""极简 docx 读取器（标准库 zipfile + xml.etree），只实现本工具用到的那一点 API。

为什么不直接用 python-docx：
  · 平台插件的第三方依赖只允许白名单内的包（openpyxl / pymysql 等），
    python-docx 不在名单里，装不上就整个插件起不来；
  · 本工具读 docx 只需要「按文档顺序拿到段落文字和表格」，标准库足够。

兼容的 API（与 python-docx 同名同义）：
    doc = Document(path)
    doc.element.body.iterchildren()      -> 依次给出 w:p / w:tbl
    Paragraph(child, doc).text
    DocxTable(child, doc).rows           -> 行 -> .cells -> .text

合并单元格的处理与 python-docx 对齐：
  · gridSpan：同一格内容按跨列数重复（后续 `_dedupe_header` 会合并掉重复表头）
  · vMerge 续行：沿用上一行同列的文字（python-docx 也是返回被合并的那个格）
"""
from __future__ import annotations

import io
import zipfile
from xml.etree import ElementTree as ET

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(el, name: str) -> str:
    return el.get(_W + name) or ""


def _collect_text(el, out: list) -> None:
    """按顺序收集文字：w:t 正文、w:tab 制表、w:br 换行；跳过嵌套表格。"""
    for child in el:
        tag = _local(child.tag)
        if tag == "tbl":
            continue
        if tag == "t":
            out.append(child.text or "")
        elif tag == "tab":
            out.append("\t")
        elif tag in ("br", "cr"):
            out.append("\n")
        else:
            _collect_text(child, out)


def _para_text(p) -> str:
    out: list = []
    _collect_text(p, out)
    return "".join(out)


class _El:
    """body 的直接子元素（只要 tag 和底层节点）。"""

    __slots__ = ("tag", "el")

    def __init__(self, el):
        self.el = el
        self.tag = el.tag


class _Body:
    __slots__ = ("_children",)

    def __init__(self, children):
        self._children = children

    def iterchildren(self):
        return iter(self._children)


class Paragraph:
    def __init__(self, el, doc=None):
        self._el = getattr(el, "el", el)

    @property
    def text(self) -> str:
        return _para_text(self._el)


class _Cell:
    __slots__ = ("_text",)

    def __init__(self, text: str):
        self._text = text

    @property
    def text(self) -> str:
        return self._text


class _Row:
    __slots__ = ("cells",)

    def __init__(self, cells):
        self.cells = cells


class DocxTable:
    """表格：按 w:tblGrid 展开成规则网格。"""

    def __init__(self, el, doc=None):
        self._el = getattr(el, "el", el)
        self._grid = max(1, len(self._el.findall(_W + "tblGrid/" + _W + "gridCol")))
        self._rows = None

    # -- 内部 ---------------------------------------------------------
    @staticmethod
    def _cell_text(tc) -> str:
        """单元格文字：只取本格直属段落（嵌套表格不计），段落之间用换行连。"""
        parts = []
        for child in tc:
            if _local(child.tag) == "p":
                parts.append(_para_text(child))
        return "\n".join(parts)

    @staticmethod
    def _span(tc) -> int:
        for pr in tc.findall(_W + "tcPr"):
            for gs in pr.findall(_W + "gridSpan"):
                try:
                    return max(1, int(_attr(gs, "val") or 1))
                except ValueError:
                    return 1
        return 1

    @staticmethod
    def _vmerge(tc) -> str:
        """'' 无合并 / 'restart' 起始 / 'continue' 续行。"""
        for pr in tc.findall(_W + "tcPr"):
            for vm in pr.findall(_W + "vMerge"):
                val = _attr(vm, "val")
                return "restart" if val == "restart" else "continue"
        return ""

    def _build(self):
        prev = {}       # 列号 -> 上一行该列文字（vMerge 续行用）
        rows = []
        for tr in self._el.findall(_W + "tr"):
            cells = []
            col = 0
            for tc in tr.findall(_W + "tc"):
                span = self._span(tc)
                merge = self._vmerge(tc)
                text = self._cell_text(tc)
                if merge == "continue":
                    text = prev.get(col, "")
                for _ in range(span):
                    cells.append(_Cell(text))
                    prev[col] = text
                    col += 1
            while len(cells) < self._grid:      # 行尾缺格补齐，避免错列
                cells.append(_Cell(""))
                col += 1
            rows.append(_Row(cells))
        return rows

    @property
    def rows(self):
        if self._rows is None:
            self._rows = self._build()
        return self._rows


class _DocElement:
    __slots__ = ("body",)

    def __init__(self, body):
        self.body = body


class Document:
    """只读打开一个 .docx。"""

    def __init__(self, path):
        if hasattr(path, "read"):
            data = path.read()
        else:
            with open(path, "rb") as f:
                data = f.read()
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            try:
                xml = z.read("word/document.xml")
            except KeyError:
                raise ValueError("不是有效的 .docx：缺少 word/document.xml")
        root = ET.fromstring(xml)
        body = root.find(_W + "body")
        children = []
        if body is not None:
            for child in body:
                tag = _local(child.tag)
                if tag in ("p", "tbl"):
                    children.append(_El(child))
        self.element = _DocElement(_Body(children))
