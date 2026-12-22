"""从打开的文档读出每一段的特征，供 AI 做语义识别。"""
from __future__ import annotations

import hashlib

import pythoncom

MIXED = 9999999  # Word 在区域内格式不一致时返回的值
ALIGN = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute", 5: "distribute"}


def fingerprint(text: str) -> str:
    return hashlib.md5(text.strip().encode("utf-8")).hexdigest()[:8]


def _v(x):
    if x in (MIXED, -MIXED, None):
        return None
    if isinstance(x, float) and x.is_integer():
        return int(x)
    return x


def _spans(coll):
    out = []
    try:
        for i in range(1, coll.Count + 1):
            r = coll(i).Range
            out.append((r.Start, r.End))
    except Exception:
        pass
    return out


def _inside(pos, spans):
    for s, e in spans:
        if s <= pos < e:
            return True
    return False


def extract(doc, max_text: int = 120, light: bool = False):
    """返回 [{i, start, end, text, len, fp, style, font_cn, font_en, size, bold, align,
    first_indent_chars, outline, in_table, in_toc, has_image}]。i 从 1 开始。"""
    from .office import markup_view
    with markup_view(doc, fast=False):
        return _extract(doc, max_text, light)


def _deleted_spans(doc):
    """修订删除的区域（合并相邻的），用来认出“整段已删、等待接受”的段。"""
    spans = []
    try:
        if not doc.Revisions.Count:
            return spans
        for k in range(1, doc.Revisions.Count + 1):
            rv = doc.Revisions(k)
            if rv.Type == 2:  # wdRevisionDelete
                r = rv.Range
                spans.append([r.Start, r.End])
    except Exception:
        return spans
    spans.sort()
    out = []
    for s, e in spans:
        if out and s <= out[-1][1]:
            out[-1][1] = max(out[-1][1], e)
        else:
            out.append([s, e])
    return out


class _Fast:
    """逐段读属性的快通道：属性编号（dispid）只查一次，之后直接 Invoke。
    pywin32 的动态对象每次都要重查类型信息，几百段的论文要慢好几倍。每次提取新建一个，Word/WPS 不混用编号。"""

    def __init__(self):
        self.ids = {}

    def __call__(self, ole, kind, name, *args):
        key = (kind, name)
        i = self.ids.get(key)
        if i is None:
            i = self.ids[key] = ole.GetIDsOfNames(0, name)
        return ole.Invoke(i, 0, pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD, True, *args)


def _extract(doc, max_text, light):
    tables = _spans(doc.Tables)
    tocs = _spans(doc.TablesOfContents)
    dels = [] if light else _deleted_spans(doc)
    paras = []
    g = _Fast()
    p = doc.Paragraphs(1)._oleobj_ if doc.Paragraphs.Count else None
    i = 0
    while p is not None:
        i += 1
        r = g(p, "P", "Range")
        raw = g(r, "R", "Text") or ""
        start, end = g(r, "R", "Start"), g(r, "R", "End")
        # \x05 是批注引用标记，\x07 是表格单元格结束符
        text = raw.replace("\r", "").replace("\x07", "").replace("\x05", "").replace("\x0b", " ")
        item = {
            "i": i, "start": start, "end": end,
            "text": text[:max_text] + ("…" if len(text) > max_text else ""),
            "len": len(text.strip()), "fp": fingerprint(text),
            "in_table": _inside(start, tables), "in_toc": _inside(start, tocs),
        }
        if dels and any(s <= start and end <= e for s, e in dels):
            item["deleted"] = True
        if not light:
            f = g(r, "R", "Font")
            item.update({"font_cn": g(f, "F", "NameFarEast") or None, "font_en": g(f, "F", "NameAscii") or None,
                         "size": _v(g(f, "F", "Size")),
                         "bold": {0: False, -1: True, 1: True}.get(_v(g(f, "F", "Bold")), None),
                         "italic": {0: False, -1: True, 1: True}.get(_v(g(f, "F", "Italic")), None)})
            if not item["in_table"]:  # 表格内的字统一按表格处理，不需要段落特征，跳过能省一半时间
                pf = g(p, "P", "Format")
                chars = _safe(lambda: g(pf, "PF", "CharacterUnitFirstLineIndent"))
                item.update({
                    "style": _safe(lambda: g(g(p, "P", "Style"), "S", "NameLocal")),
                    "align": ALIGN.get(_v(g(pf, "PF", "Alignment"))),
                    "first_indent_chars": _v(round(chars, 2)) if chars is not None else None,
                    "first_indent_pt": _v(round(g(pf, "PF", "FirstLineIndent"), 1)),
                    "outline": _v(g(pf, "PF", "OutlineLevel")),
                    # 自动编号不在文字里，单独取
                    "list": _safe(lambda: g(g(r, "R", "ListFormat"), "L", "ListString")) or None,
                })
                item["has_image"] = g(g(r, "R", "InlineShapes"), "I", "Count") > 0
                if item["has_image"] and not text.replace("/", "").strip():
                    item["image_only"] = True  # 嵌入图片在 Range.Text 里显示成“/”
                n_math = _safe(lambda: g(g(r, "R", "OMaths"), "M", "Count")) or 0
                if n_math:
                    item["math"] = n_math
                    rr = doc.Range(start, end)
                    span = sum(_safe(lambda k=k: rr.OMaths(k).Range.End - rr.OMaths(k).Range.Start) or 0
                               for k in range(1, n_math + 1))
                    # 公式以外只剩编号“(1)”之类 -> 独立公式段
                    item["display_math"] = (end - start - 1 - span) <= 10
        paras.append(item)
        p = g(p, "P", "Next")
    if not light:
        from .figures import mark_floats
        mark_floats(doc, paras)
    return paras


def _safe(fn):
    try:
        return fn()
    except Exception:
        return None


def merged_header(cells):
    """有合并格的表：cells=[(行, 列, 文字)]。首列的格子往下合并了几行，表头就是几行；拿不准返回 1。"""
    n = 1
    while n < 3 and any(r == n + 1 for r, _, _ in cells) and not any(r == n + 1 and c == 1 for r, c, _ in cells):
        n += 1
    return n


def _top_cells(tbl, rows=4):
    out, cells = [], tbl.Range.Cells
    for k in range(1, cells.Count + 1):
        c = cells(k)
        if c.RowIndex > rows:
            break
        out.append((c.RowIndex, c.ColumnIndex, c.Range.Text.replace("\r", "").replace("\x07", "").strip()))
    return out


def extract_tables(doc, paras=None):
    """每张（顶层）表格：t、位置、行列数、首格文字、是否有边框、前后紧邻段号。t 从 1 开始。"""
    out = []
    by_start = sorted(paras or [], key=lambda p: p["start"])
    for t in range(1, doc.Tables.Count + 1):
        tbl = doc.Tables(t)
        r = tbl.Range
        try:
            rows = tbl.Rows.Count
        except Exception:
            rows = None
        try:
            cols = tbl.Columns.Count
        except Exception:
            cols = None
        try:
            first = tbl.Range.Cells(1).Range.Text
        except Exception:
            first = r.Text[:20]
        first = first.replace("\r", "").replace("\x07", "").strip()
        try:
            borders = bool(tbl.Borders.Enable)
        except Exception:
            borders = None
        try:
            uniform = bool(tbl.Uniform)
        except Exception:
            uniform = None
        before = after = None
        for p in by_start:
            if p["end"] <= r.Start and not p.get("in_table"):
                before = p["i"]
            if p["start"] >= r.End and not p.get("in_table"):
                after = p["i"]
                break
        try:
            ncells = r.Cells.Count
        except Exception:
            ncells = None
        head = {}
        if uniform is False and rows and rows >= 3:
            try:
                top = _top_cells(tbl)
                head = {"header_rows": merged_header(top),
                        "head": " ⏎ ".join(" / ".join(x[:12] for a, _, x in top if a == i) for i in (1, 2, 3))}
            except Exception:
                pass
        out.append({**head, "t": t, "start": r.Start, "end": r.End, "rows": rows, "cols": cols,
                    "cells": ncells, "merged": uniform is False, "borders": borders,
                    "first_text": first[:30], "fp": fingerprint(first + f"|{rows}|{cols}"),
                    "before_i": before, "after_i": after})
    return out
