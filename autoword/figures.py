"""图片排版：居中、去缩进、超出版心的等比缩小、和图题放在同一页；独占一段的浮动图片先转成嵌入式。
只动位置和大小，不碰图片内容。大小和环绕方式的改动 Word 不记修订，可整步撤销。"""
from __future__ import annotations

from . import spec as S

PICTURE = {3, 11, 13}            # 图表、链接图片、图片：能转成嵌入式
DRAWING = {6, 20} | PICTURE      # 另加组合图形、画布
INLINE = {3, 4, 12}              # 嵌入图片、链接图片、图表（不含公式等 OLE 对象）
TOP_BOTTOM = 4                   # 上下型环绕
CENTER, COLUMN = -999995, 2


def _pt(mm):
    return float(mm) * 72 / 25.4


def mark_floats(doc, paras):
    """浮动图片不在段落文字里，按锚点记到所在段：float_images=张数。空段只锚着图片的，当图片段。"""
    try:
        n = doc.Shapes.Count
    except Exception:
        return
    for k in range(1, n + 1):
        try:
            s = doc.Shapes(k)
            if s.Type not in DRAWING:
                continue
            pos = s.Anchor.Start
        except Exception:
            continue
        p = next((p for p in paras if p["start"] <= pos < p["end"]), None)
        if p is None or p["in_table"]:
            continue
        p["float_images"] = p.get("float_images", 0) + 1
        if not p["len"]:
            p["has_image"] = p["image_only"] = True


def body_box(doc, preset):
    """版心宽、高（磅）。页面设置是最后一步才做的，所以按预设里的目标页面算，预设没写的取文档现在的值。"""
    pg = preset.get("page") or {}
    ps = doc.Sections(1).PageSetup
    w, h = (_pt(x) for x in S.PAPER[pg["paper"].upper()]) if pg.get("paper") else (ps.PageWidth, ps.PageHeight)

    def m(key, attr):
        return _pt(pg[key]) if pg.get(key) is not None else getattr(ps, attr)
    w -= m("margin_left_mm", "LeftMargin") + m("margin_right_mm", "RightMargin") + m("gutter_mm", "Gutter")
    h -= m("margin_top_mm", "TopMargin") + m("margin_bottom_mm", "BottomMargin")
    try:
        if ps.TextColumns.Count > 1:
            w = min(w, ps.TextColumns(1).Width)
    except Exception:
        pass
    return w, h


def _floats(doc, p):
    out = []
    for k in range(1, doc.Shapes.Count + 1):
        s = doc.Shapes(k)
        try:
            if s.Type in DRAWING and p["start"] <= s.Anchor.Start < p["end"]:
                out.append(s)
        except Exception:
            pass
    return out


def to_inline(doc, p, log):
    """独占一段的浮动图片转成嵌入式。返回转了几张；组合图形等转不了的留着。"""
    n = 0
    for s in _floats(doc, p):
        if s.Type not in PICTURE:
            continue
        try:
            s.ConvertToInlineShape()
            n += 1
        except Exception as e:
            log.warnings.append(f"段{p['i']} 的浮动图片没能转成嵌入式：{e}")
    return n


def center_floats(doc, p):
    """还浮动着的：上下型环绕的横向居中；四周型等会影响文字绕排，不动。返回 (居中几张, 没动几张)。"""
    done = left = 0
    for s in _floats(doc, p):
        try:
            if s.WrapFormat.Type != TOP_BOTTOM:
                left += 1
                continue
            s.RelativeHorizontalPosition = COLUMN
            s.Left = CENTER
            done += 1
        except Exception:
            left += 1
    return done, left


def resize(doc, p, fmt, box):
    """超出版心的等比缩小；预设写了 width_mm 且段里只有一张图时统一成该宽度。返回说明列表。"""
    out = []
    shapes = doc.Range(p["start"], p["end"]).InlineShapes
    n = shapes.Count
    for k in range(1, n + 1):
        s = shapes(k)
        if s.Type not in INLINE:
            continue
        w, h = s.Width, s.Height
        if not w or not h:
            continue
        want = min(_pt(fmt["width_mm"]), box[0]) if fmt.get("width_mm") and n == 1 else min(w, box[0])
        r = want / w
        r = min(r, box[1] * 0.85 / h)  # 给图题留位置
        if abs(r - 1) < 0.005:
            continue
        lock = s.LockAspectRatio
        s.LockAspectRatio = False
        s.Width, s.Height = w * r, h * r
        s.LockAspectRatio = lock
        out.append(f"宽 {w * 25.4 / 72:.0f}→{w * r * 25.4 / 72:.0f} mm")
    return out


def unclip(doc, p):
    """文字段里夹着图片时，固定行距会把图片裁成一条，改成同样磅值的最小值行距。"""
    pf = doc.Range(p["start"], p["end"]).ParagraphFormat
    if pf.LineSpacingRule == 4:
        v = pf.LineSpacing
        pf.LineSpacingRule = 3
        pf.LineSpacing = v


def short_caption(doc, p, fmt):
    """short_align：题注只有一行时用这个对齐，多行仍用 align。"""
    if not fmt.get("short_align") or not fmt.get("align") or p.get("has_image"):
        return
    r = doc.Range(p["start"], p["end"])
    want = {"left": 0, "center": 1, "right": 2, "justify": 3}[fmt["short_align"] if r.ComputeStatistics(1) <= 1 else fmt["align"]]
    if r.ParagraphFormat.Alignment != want:
        r.ParagraphFormat.Alignment = want


def check_figures(doc, paras, preset):
    """复核：图片超宽、仍浮动没排的。"""
    fmt = S.role_format(preset, "figure")
    if not fmt:
        return {"figures_checked": 0, "figure_issues": []}
    box, issues, n = body_box(doc, preset), [], 0
    for p in paras:
        if p.get("float_images"):
            left = center_floats_left(doc, p)
            if left:
                issues.append({"i": p["i"], "problem": f"{left} 张浮动图片是四周型等文字绕排，没动，请手动确认位置"})
        if p["role"] != "figure" or p.get("deleted"):
            continue
        shapes = doc.Range(p["start"], p["end"]).InlineShapes
        for k in range(1, shapes.Count + 1):
            s = shapes(k)
            if s.Type in INLINE:
                n += 1
                if s.Width > box[0] + 1:
                    issues.append({"i": p["i"], "problem": f"图片宽 {s.Width * 25.4 / 72:.0f} mm，超出版心 {box[0] * 25.4 / 72:.0f} mm"})
    return {"figures_checked": n, "figure_issues": issues}


def center_floats_left(doc, p):
    n = 0
    for s in _floats(doc, p):
        try:
            n += s.WrapFormat.Type != TOP_BOTTOM
        except Exception:
            n += 1
    return n
