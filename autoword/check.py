"""复核：逐段读当前格式，和预设比，列出不合规处。"""
from __future__ import annotations

from . import spec as S
from .extract import MIXED

ALIGN = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute", 5: "distribute"}


def _names(v):
    return [v] if isinstance(v, str) else list(v)


def _close(a, b, tol=0.15):
    return a is not None and b is not None and abs(float(a) - float(b)) <= tol


def check(doc, paras, preset, limit=200, tables=None):
    issues = []
    checked = 0
    # 批注引用标记自带“批注引用”字号，会让整段字体读成“混合”，复核时绕开
    refs = []
    try:
        for k in range(1, doc.Comments.Count + 1):
            refs.append(doc.Comments(k).Reference.Start)
    except Exception:
        pass
    for p in paras:
        fmt = S.role_format(preset, p["role"])
        if not fmt or not p["len"]:
            continue
        checked += 1
        r = doc.Range(p["start"], p["end"])
        pf = r.ParagraphFormat
        cut = [x for x in refs if p["start"] < x < p["end"]]
        if cut:
            r = doc.Range(p["start"], min(cut))
        f = r.Font
        bad = []
        lead_keys = set((fmt.get("lead") or {}).keys()) | ({"font_cn", "font_en", "bold"} if fmt.get("lead_from_heading") else set())
        if lead_keys:  # 连排段开头小句另有格式，只查句子后面的部分
            from .apply import lead_end, lead_format
            le = lead_end(p["text"], fmt)
            if le:
                r = doc.Range(p["start"] + le, min(cut) if cut else p["end"])
                f = r.Font
                want = lead_format(preset, fmt, p["text"])
                if want:
                    hf = doc.Range(p["start"], p["start"] + le).Font
                    if want[1].get("bold") is not None and {0: False, -1: True, 1: True}.get(hf.Bold) is not bool(want[1]["bold"]):
                        bad.append(f"开头“{p['text'][:le].strip()}”加粗不对")
                    if not p.get("math") and want[1].get("font_cn") and hf.NameFarEast not in _names(want[1]["font_cn"]):
                        bad.append(f"开头“{p['text'][:le].strip()}”中文字体 {hf.NameFarEast or '混合'}≠{_names(want[1]['font_cn'])[0]}")
        math = bool(p.get("math"))  # 段内有公式（Cambria Math），字体名必然混合，不查
        if not math and fmt.get("font_cn") and f.NameFarEast not in _names(fmt["font_cn"]):
            bad.append(f"中文字体 {f.NameFarEast or '混合'}≠{_names(fmt['font_cn'])[0]}")
        if not math and fmt.get("font_en") and f.NameAscii not in _names(fmt["font_en"]):
            bad.append(f"西文字体 {f.NameAscii or '混合'}≠{_names(fmt['font_en'])[0]}")
        if fmt.get("size") is not None and not _close(f.Size if f.Size != MIXED else None, S.size_pt(fmt["size"])):
            bad.append(f"字号 {'混合' if f.Size == MIXED else f.Size}≠{S.size_pt(fmt['size'])}")
        if fmt.get("bold") is not None:
            b = {0: False, -1: True, 1: True}.get(f.Bold)
            if b is not bool(fmt["bold"]):
                bad.append(f"加粗 {'混合' if b is None else b}≠{bool(fmt['bold'])}")
        if fmt.get("align") and ALIGN.get(pf.Alignment) not in (fmt["align"], fmt.get("short_align"), "center" if p.get("has_image") and p["role"] == "figure_caption" else None):
            bad.append(f"对齐 {ALIGN.get(pf.Alignment, '混合')}≠{fmt['align']}")
        if fmt.get("first_line_chars") is not None:
            try:
                v = pf.CharacterUnitFirstLineIndent
                fl = pf.FirstLineIndent
                want = float(fmt["first_line_chars"])
                ok = _close(v, want) or (want == 0 and abs(fl) < 0.5)
                if not ok:
                    bad.append(f"首行缩进 {v:g}字≠{want:g}字")
            except Exception:
                pass
        hang = fmt.get("hanging_mm")
        for key, attr, want in (("left_mm", "LeftIndent", fmt.get("left_mm") if hang is None else hang),
                                ("first_line_mm", "FirstLineIndent", fmt.get("first_line_mm") if hang is None else -float(hang))):
            if want is not None and not _close(getattr(pf, attr) * 25.4 / 72, want, 0.3):
                bad.append(f"{'首行' if key[0] == 'f' else '左'}缩进 {getattr(pf, attr) * 25.4 / 72:.1f}≠{float(want):.1f} mm")
        ls = S.line_spacing(fmt.get("line_spacing"))
        if ls:
            rule, v = ls
            cur_rule, cur = pf.LineSpacingRule, pf.LineSpacing
            if rule == "exact" and not (cur_rule in ((3, 4) if p.get("has_image") else (4,)) and _close(cur, v)):
                bad.append(f"行距 规则{cur_rule}/{cur:g}磅≠固定{v:g}磅")
            elif rule == "multiple":
                want_pt = 12.0 * v
                if not (cur_rule in (0, 1, 2, 5) and _close(cur, want_pt, 0.3)):
                    bad.append(f"行距 {cur / 12:g}倍≠{v:g}倍")
        if bad:
            issues.append({"i": p["i"], "role": p["role"], "text": p["text"][:30], "problems": bad})
    # 页面
    page_issues = []
    pg = preset.get("page") or {}
    if pg:
        ps = doc.Sections(1).PageSetup
        for key, attr in (("margin_top_mm", "TopMargin"), ("margin_bottom_mm", "BottomMargin"),
                          ("margin_left_mm", "LeftMargin"), ("margin_right_mm", "RightMargin")):
            if pg.get(key) is not None:
                cur = getattr(ps, attr) * 25.4 / 72
                if abs(cur - float(pg[key])) > 0.3:
                    page_issues.append(f"{key} {cur:.1f}≠{float(pg[key]):.1f} mm")
        if pg.get("line_numbers") is not None:
            try:
                if bool(ps.LineNumbering.Active) != bool(pg["line_numbers"]):
                    page_issues.append("行号没开" if pg["line_numbers"] else "行号没关")
            except Exception:
                pass
    table_issues = check_tables(doc, tables or [], preset)
    from .figures import check_figures
    return {"checked": checked, "ok": checked - len(issues), "issues": issues[:limit],
            "issue_count": len(issues), "page_issues": page_issues,
            "tables_checked": sum(1 for t in tables or [] if t.get("role") == "data"),
            "table_issues": table_issues, **check_figures(doc, paras, preset)}


def _cells_ok(rng, size):
    """逐格看文字本身（不含单元格结束标记）的字号是否都对。"""
    for k in range(1, rng.Cells.Count + 1):
        r = rng.Cells(k).Range
        r.MoveEnd(1, -1)
        if r.End > r.Start and not _close(r.Font.Size if r.Font.Size != MIXED else None, size):
            return False
    return True


def check_tables(doc, tables, preset):
    from .apply import header_cells, line_width
    ts = preset.get("table") or {}
    out = []
    if not ts:
        return out
    cf = ts.get("cell") or {}
    want_cap = ts.get("caption_position", "above")
    for t in tables:
        if t.get("role") != "data":
            continue
        bad = []
        tbl = doc.Tables(t["t"])
        rng = tbl.Range
        hr = int(t.get("header_rows") or 0)
        hdr_end = header_cells(tbl, hr)[0] if hr else None
        body = doc.Range(hdr_end, rng.End) if hdr_end else rng
        f = body.Font
        if cf.get("font_cn") and f.NameFarEast not in _names(cf["font_cn"]):
            bad.append(f"表内中文字体 {f.NameFarEast or '混合'}≠{_names(cf['font_cn'])[0]}")
        if cf.get("size") is not None and f.Size == MIXED and _cells_ok(body, S.size_pt(cf["size"])):
            pass  # 只是单元格结束标记的字号不同，文字都对
        elif cf.get("size") is not None and not _close(f.Size if f.Size != MIXED else None, S.size_pt(cf["size"])):
            bad.append(f"表内字号 {'混合' if f.Size == MIXED else f.Size}≠{S.size_pt(cf['size'])}")
        st = ts.get("style", "keep")
        b = tbl.Borders
        if st == "three_line":
            for idx, key, name in ((-1, "top_pt", "顶线"), (-3, "bottom_pt", "底线")):
                bb = b(idx)
                want = line_width(ts.get(key, 1.5))
                if bb.LineStyle == 0 or bb.LineWidth != want:
                    bad.append(f"{name}不对（线型{bb.LineStyle}，线宽档{bb.LineWidth}≠{want}）")
            for idx, name in ((-6, "竖线"), (-2, "左边线"), (-4, "右边线")):
                if b(idx).LineStyle not in (0,):
                    bad.append(f"三线表不应有{name}")
        if t.get("caption_pos") is None:
            bad.append("没有找到表题")
        elif want_cap and t["caption_pos"] != want_cap:
            bad.append(f"表题在表{'下' if t['caption_pos'] == 'below' else '上'}方，规范要求在{'上' if want_cap == 'above' else '下'}方（预设 table.move_caption 设为 true 可自动挪；如果设了仍在这里，看 apply 结果里的 captions_not_moved）")
        if bad:
            out.append({"t": t["t"], "first_text": t["first_text"], "problems": bad})
    return out
