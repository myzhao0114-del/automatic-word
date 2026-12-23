"""按角色分步改格式：开修订、每步一个撤销单元、实时滚到正在改的位置。"""
from __future__ import annotations

import json
import os
import re
import tempfile
import time
from contextlib import contextmanager

from . import figures as F
from .cursors import Cursors
from . import spec as S
from . import state
from .extract import extract, fingerprint
from .order import build_steps, items, new_roles
from .office import UndoGroup, frozen, wait_ready, retry, is_busy, set_markup, open_documents

AUTHOR = "Automatic Word"
ALIGN = {"left": 0, "center": 1, "right": 2, "justify": 3, "distribute": 4}
WD_COLOR_AUTO = -16777216
NAMED_COLOR = {"auto": WD_COLOR_AUTO, "black": 0, "red": 255}
BUILTIN_STYLE = {"normal": -1, **{f"heading{n}": -1 - n for n in range(1, 10)}}


def mm(v):
    return float(v) * 72.0 / 25.4


def color_value(c):
    if c is None:
        return None
    if isinstance(c, int):
        return c
    c = str(c).strip().lower()
    if c in NAMED_COLOR:
        return NAMED_COLOR[c]
    m = re.match(r"^#?([0-9a-f]{6})$", c)
    if m:
        r, g, b = int(m.group(1)[0:2], 16), int(m.group(1)[2:4], 16), int(m.group(1)[4:6], 16)
        return r + (g << 8) + (b << 16)  # Word 用 BGR
    raise ValueError(f"看不懂的颜色：{c}")


class Log:
    def __init__(self, app=None):
        self.warnings = []
        self.app = app
        self._fonts = None
        self.font_subs = {}

    def font(self, want):
        """want 可以是字体名或候选列表，取本机第一个装了的；都没装就用第一个并记警告。"""
        cands = [want] if isinstance(want, str) else list(want)
        if self._fonts is None:
            self._fonts = set()
            try:
                fn = self.app.FontNames
                for k in range(1, fn.Count + 1):
                    self._fonts.add(fn(k))
            except Exception:
                pass
        if not self._fonts:
            return cands[0]
        for c in cands:
            if c in self._fonts:
                if c != cands[0]:
                    self.font_subs[cands[0]] = c
                return c
        msg = f"本机没装字体 {cands[0]}（文档里仍写这个名字，换到装了该字体的电脑上会正常显示）"
        if msg not in self.warnings:
            self.warnings.append(msg)
        return cands[0]

    def set(self, obj, name, value, what=""):
        try:
            try:  # 已经是目标值就不写：每写一次 Word 都要重排、记修订，很慢
                cur = getattr(obj, name)
                if cur == value or (isinstance(value, float) and isinstance(cur, (int, float)) and abs(cur - value) < 0.01):
                    return True
            except Exception:
                pass
            retry(setattr, obj, name, value)
            return True
        except Exception as e:  # WPS 或旧版 Word 可能不支持某些属性
            msg = f"{what}{name}={value} 未生效：{getattr(e, 'excepinfo', None) and e.excepinfo[2] or e}"
            if msg not in self.warnings:
                self.warnings.append(msg)
            return False


def _author_file():
    return os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "AutomaticWord", "word_user.json")


def _put_author(app, old):
    for obj, k in ((app, "UserName"), (app, "UserInitials"), (app.Options, "UseLocalUserInfo")):
        if k in old:
            try:
                retry(setattr, obj, k, old[k])
            except Exception:
                pass


def restore_author(app):
    """上次被强行结束、没来得及改回的 Word 用户名，在这里补改回去。"""
    try:
        if app.UserName == AUTHOR:
            with open(_author_file(), encoding="utf-8") as f:
                _put_author(app, json.load(f))
    except Exception:
        pass


def only_document(doc):
    """除了正在排的、和本工具最近打开排过的文档，没有别的文档开着。"""
    try:
        mine = {os.path.normcase(doc.FullName), *state.own_docs()}
        return all(os.path.normcase(d.FullName) in mine for _, _, d in open_documents())
    except Exception:
        return False


@contextmanager
def as_author(app, name, doc=None):
    """修订和批注的作者名临时改成 name，结束后恢复；name 为空就不改。返回是否改成了。
    Word 的用户名是全机共用的，改了会马上影响其他 Word 窗口。所以还开着别的文档时不改，
    免得用户这时在自己稿子里做的修订被记到 name 名下。登录了 Office 账号的，要同时打开 UseLocalUserInfo 才生效。"""
    restore_author(app)
    if not name or (doc is not None and not only_document(doc)):
        yield False
        return
    old, ok = {}, False
    try:
        old = {"UserName": app.UserName, "UserInitials": app.UserInitials}
        try:
            old["UseLocalUserInfo"] = bool(app.Options.UseLocalUserInfo)
        except Exception:
            pass  # WPS 或老版本没有这一项
        os.makedirs(os.path.dirname(_author_file()), exist_ok=True)
        with open(_author_file(), "w", encoding="utf-8") as f:
            json.dump(old, f, ensure_ascii=False)
        if "UseLocalUserInfo" in old:
            app.Options.UseLocalUserInfo = True
        app.UserName, app.UserInitials = name, "AW"
        ok = True
    except Exception:
        pass
    try:
        yield ok
    finally:
        _put_author(app, old)


@contextmanager
def tracking(doc, on=True):
    old = None
    try:
        old = doc.TrackRevisions
        doc.TrackRevisions = bool(on)
        try:
            doc.TrackFormatting = True
        except Exception:
            pass
    except Exception:
        pass
    try:
        yield
    finally:
        if old is not None:
            try:
                doc.TrackRevisions = old
            except Exception:
                pass


def format_range(rng, fmt: dict, log: Log, app=None):
    """把一个角色的格式写到区域上。fmt 里没写的项不动。"""
    if fmt.get("style"):
        st = fmt["style"]
        log.set(rng, "Style", BUILTIN_STYLE.get(st, st), "样式 ")
    f = rng.Font
    if fmt.get("font_cn"):
        log.set(f, "NameFarEast", log.font(fmt["font_cn"]), "中文字体 ")
    if fmt.get("font_en"):
        en = log.font(fmt["font_en"])
        log.set(f, "NameAscii", en, "西文字体 ")
        log.set(f, "NameOther", en, "西文字体 ")
    if fmt.get("size") is not None:
        log.set(f, "Size", S.size_pt(fmt["size"]), "字号 ")
    for key, attr in (("bold", "Bold"), ("italic", "Italic"), ("underline", "Underline")):
        if fmt.get(key) is not None:
            log.set(f, attr, bool(fmt[key]) if key != "underline" else (1 if fmt[key] else 0))
    if fmt.get("color") is not None:
        log.set(f, "Color", color_value(fmt["color"]), "颜色 ")
    if fmt.get("char_spacing_pt") is not None:
        log.set(f, "Spacing", float(fmt["char_spacing_pt"]), "字间距 ")

    pf = rng.ParagraphFormat
    if fmt.get("align"):
        log.set(pf, "Alignment", ALIGN[fmt["align"]], "对齐 ")
    if fmt.get("left_chars") is not None:
        log.set(pf, "LeftIndent", 0)
        log.set(pf, "CharacterUnitLeftIndent", float(fmt["left_chars"]), "左缩进 ")
    if fmt.get("right_chars") is not None:
        log.set(pf, "RightIndent", 0)
        log.set(pf, "CharacterUnitRightIndent", float(fmt["right_chars"]), "右缩进 ")
    if fmt.get("first_line_chars") is not None:
        n = float(fmt["first_line_chars"])
        log.set(pf, "FirstLineIndent", 0)
        log.set(pf, "CharacterUnitFirstLineIndent", n, "首行缩进 ")
    for key, char_attr, attr in (("left_mm", "CharacterUnitLeftIndent", "LeftIndent"),
                                 ("first_line_mm", "CharacterUnitFirstLineIndent", "FirstLineIndent")):
        if fmt.get(key) is not None:
            log.set(pf, char_attr, 0)
            log.set(pf, attr, mm(fmt[key]), "缩进 ")
    if fmt.get("hanging_mm") is not None:  # 悬挂缩进：首行顶格，其余行缩进
        log.set(pf, "CharacterUnitFirstLineIndent", 0)
        log.set(pf, "CharacterUnitLeftIndent", 0)
        log.set(pf, "LeftIndent", mm(fmt["hanging_mm"]), "悬挂缩进 ")
        log.set(pf, "FirstLineIndent", -mm(fmt["hanging_mm"]), "悬挂缩进 ")
    ls = S.line_spacing(fmt.get("line_spacing"))
    if ls:
        rule, v = ls
        if rule == "exact":
            log.set(pf, "LineSpacingRule", 4)
            log.set(pf, "LineSpacing", v, "行距 ")
        elif rule == "at_least":
            log.set(pf, "LineSpacingRule", 3)
            log.set(pf, "LineSpacing", v, "行距 ")
        elif v == 1.0:
            log.set(pf, "LineSpacingRule", 0, "行距 ")
        elif v == 1.5:
            log.set(pf, "LineSpacingRule", 1, "行距 ")
        elif v == 2.0:
            log.set(pf, "LineSpacingRule", 2, "行距 ")
        else:
            log.set(pf, "LineSpacingRule", 5)
            log.set(pf, "LineSpacing", 12.0 * v, "行距 ")
    for key, unit_attr, pt_attr in (("space_before", "LineUnitBefore", "SpaceBefore"),
                                    ("space_after", "LineUnitAfter", "SpaceAfter")):
        sp = S.spacing(fmt.get(key))
        if sp:
            if sp[0] == "line":
                log.set(pf, unit_attr, sp[1], "段距 ")
            else:
                log.set(pf, unit_attr, 0)
                log.set(pf, pt_attr, sp[1], "段距 ")
    if fmt.get("outline_level") is not None:
        ol = fmt["outline_level"]
        log.set(pf, "OutlineLevel", 10 if ol in ("body", 0, "正文") else int(ol), "大纲级别 ")
    for key, attr in (("keep_with_next", "KeepWithNext"), ("page_break_before", "PageBreakBefore"),
                      ("widow_control", "WidowControl"), ("snap_to_grid", "DisableLineHeightGrid")):
        if fmt.get(key) is not None:
            val = bool(fmt[key])
            if key == "snap_to_grid":
                val = not val
            log.set(pf, attr, val)


CAPTION_LABEL = re.compile(r"^[/\s]*((extended data |supplementary )?(fig(ure)?s?|table|scheme|box)\.?|[图表])\s*[A-Z]?\d+([.\-－–]\d+)?[a-z]?\s*[.:|：]?", re.I)


def lead_end(text: str, fmt=None):
    """连排段开头那一小句的结束位置（含句号/冒号），找不到返回 None。fmt.lead_at=caption 时取题注编号（“Figure 1.”）。"""
    if (fmt or {}).get("lead_at") == "caption":
        m = CAPTION_LABEL.match(text)
        return m.end() if m else None
    if (fmt or {}).get("lead_at") == "abstract":  # 只认“Abstract:”这类字样，正文里的冒号不算
        m = re.match(r"^\s*(abstract|summary|摘\s*要)\s*[:：.—–-]", text, re.I)
        return m.end() if m else None
    m = re.search(r"[。：:]", text)
    if m and m.start() <= 40:
        return m.end()
    return None


def lead_heading_fmt(preset, text):
    """连排段的开头小句按它序号对应的标题级别取字体（只取字体、加粗）。"""
    from .classify import R
    t = text.strip()
    for pat, role in (("num3", "heading3"), ("num2", "heading2"), ("cn2", "heading2"),
                      ("cn1", "heading1"), ("ar4", "heading4"), ("ar3", "heading3")):
        if R[pat].match(t):
            hf = S.role_format(preset, role) or {}
            return {k: hf[k] for k in ("font_cn", "font_en", "bold", "italic") if k in hf} or None
    return None


def lead_format(preset, fmt, text):
    """开头小句（“一、××。”“Table 1.”）的 (长度, 格式)；没有就返回 None。"""
    if not (fmt.get("lead") or fmt.get("lead_from_heading")):
        return None
    le = lead_end(text, fmt)
    lf = fmt.get("lead") or lead_heading_fmt(preset, text)
    return (le, lf) if le and lf else None


def same_text(p, q):
    """识别时的段 p 和现在的段 q 是不是同一段。修订删除的段不比文字：Word 2016 读出来是空的。"""
    return q is not None and (bool(p.get("deleted")) or q["fp"] == p["fp"])


def verify_unchanged(doc, paras):
    """apply 前确认文档内容和识别时一致（段号、文字指纹对得上）。"""
    now = {p["i"]: p for p in extract(doc, light=True)}
    bad = []
    for p in paras:
        q = now.get(p["i"])
        if not same_text(p, q):
            bad.append(p["i"])
        else:  # 批注等会让位置偏移，文字没变就用新位置
            p["start"], p["end"] = q["start"], q["end"]
    return bad


def apply_page(doc, page: dict, log: Log, preset=None):
    """页面设置（对所有节）。返回改动说明。"""
    notes = []
    body = S.role_format(preset or {"roles": {}}, "body") or {}
    if page.get("grid") and body:
        # 字符网格的字距按“正文”样式的字号算，不改的话三号字会被网格撑开，一行只剩二十来字
        normal = doc.Styles(-1)
        if body.get("font_cn"):
            log.set(normal.Font, "NameFarEast", log.font(body["font_cn"]), "正文样式字体 ")
        if body.get("size") is not None:
            log.set(normal.Font, "Size", S.size_pt(body["size"]), "正文样式字号 ")
        try:  # 批注框文字不跟网格走，否则字距很散
            cs = doc.Styles(-31)  # wdStyleCommentText
            log.set(cs.Font, "Size", 9.0)
            log.set(cs.ParagraphFormat, "DisableLineHeightGrid", True)
        except Exception:
            pass
    for si in range(1, doc.Sections.Count + 1):
        ps = doc.Sections(si).PageSetup
        if page.get("paper"):
            w, h = S.PAPER[page["paper"].upper()]
            log.set(ps, "Orientation", 0)
            log.set(ps, "PageWidth", mm(w), "纸张 ")
            log.set(ps, "PageHeight", mm(h), "纸张 ")
        for key, attr in (("margin_top_mm", "TopMargin"), ("margin_bottom_mm", "BottomMargin"),
                          ("margin_left_mm", "LeftMargin"), ("margin_right_mm", "RightMargin"),
                          ("gutter_mm", "Gutter"), ("header_mm", "HeaderDistance"),
                          ("footer_mm", "FooterDistance")):
            if page.get(key) is not None:
                if si == 1:
                    try:
                        old = getattr(ps, attr) * 25.4 / 72
                        if abs(old - float(page[key])) > 0.05:
                            notes.append(f"{key.replace('_mm', '')} {old:.1f}→{float(page[key]):.1f} mm")
                    except Exception:
                        pass
                log.set(ps, attr, mm(page[key]), "页边距 ")
        ln = page.get("line_numbers")
        if ln is not None:  # 行号（SCI 投稿稿常用）：{restart: continuous/page/section, every: 1}；false=关掉
            try:
                n = ps.LineNumbering
                log.set(n, "Active", bool(ln), "行号 ")
                if ln:
                    ln = ln if isinstance(ln, dict) else {}
                    log.set(n, "CountBy", int(ln.get("every", 1)), "行号 ")
                    log.set(n, "RestartMode", {"continuous": 0, "section": 1, "page": 2}[ln.get("restart", "continuous")], "行号 ")
                if si == 1:
                    notes.append("加连续行号" if ln else "去掉行号")
            except Exception as e:
                log.warnings.append(f"行号未设：{e}")
        g = page.get("grid")
        if g:
            log.set(ps, "LayoutMode", 1 if g.get("chars_per_line") else 2, "文档网格 ")
            if g.get("chars_per_line"):
                log.set(ps, "CharsLine", int(g["chars_per_line"]), "每行字数 ")
            if g.get("lines_per_page"):
                log.set(ps, "LinesPage", int(g["lines_per_page"]), "每页行数 ")
            if si == 1:
                notes.append(f"网格 每页{g.get('lines_per_page', '-')}行 每行{g.get('chars_per_line', '-')}字")
    return notes


def apply_page_number(doc, pn: dict, log: Log):
    """页码：format 里的 {PAGE} 换成页码域；position: center/right/left/outside（单页右、双页左）。"""
    fmt_text = pn.get("format", "{PAGE}")
    pre, _, post = fmt_text.partition("{PAGE}")
    pos = pn.get("position", "center")
    if pos == "outside":
        log.set(doc.PageSetup, "OddAndEvenPagesHeaderFooter", True, "奇偶页不同 ")
    targets = [(1, {"outside": "right"}.get(pos, pos))]
    if pos == "outside":
        targets.append((3, "left"))
    n = 0
    old_track = doc.TrackRevisions
    doc.TrackRevisions = False  # 页脚里插域在修订模式下位置不好算，这一步不进修订，靠撤销单元回退
    try:
        for si in range(1, doc.Sections.Count + 1):
            sec = doc.Sections(si)
            for idx, align in targets:
                top = pn.get("location") == "header"
                ft = (sec.Headers if top else sec.Footers)(idx)
                if top:  # 页码改放页眉：页脚里原来只有页码的，清掉，免得出现两个页码
                    other = sec.Footers(idx)
                    if not (si > 1 and other.LinkToPrevious) and _only_page_number(other):
                        other.Range.Text = ""
                if si > 1 and ft.LinkToPrevious:
                    continue
                n += _write_footer(ft, pre, post, pn, pos, align, log)
    finally:
        doc.TrackRevisions = old_track
    return n


def _only_page_number(ft):
    """页眉/页脚里除了页码没有别的内容（空的也算）。"""
    t = (ft.Range.Text or "").strip()
    try:
        if ft.Range.InlineShapes.Count or ft.Range.Tables.Count:
            return False
    except Exception:
        pass
    return bool(re.match(r"^[\s\-—–_·/第页共Pageof\dIVXivx]*$", t))


def _write_footer(ft, pre, post, pn, pos, align, log):
    if _only_page_number(ft):
        ft.Range.Text = pre + post
    else:  # 已有刊名、页眉文字等，不能覆盖
        if any(ft.Range.Fields(k).Type == 33 for k in range(1, ft.Range.Fields.Count + 1)):
            log.warnings.append("页眉/页脚里已有文字和页码，保持原样未改")
            return 0
        ft.Range.InsertParagraphAfter()
        ft.Range.Paragraphs(ft.Range.Paragraphs.Count).Range.InsertBefore(pre + post)
    r = ft.Range.Paragraphs(ft.Range.Paragraphs.Count).Range
    r.SetRange(r.Start + len(pre), r.Start + len(pre))
    ft.Range.Fields.Add(r, 33)  # wdFieldPage
    rr = ft.Range.Paragraphs(ft.Range.Paragraphs.Count).Range
    fmt = {k: pn[k] for k in ("font_cn", "font_en", "size", "bold") if k in pn}
    fmt["align"] = align
    ind = pn.get("indent_chars", 1 if pos == "outside" else 0)
    if align == "right":
        fmt["right_chars"] = ind
        fmt["first_line_chars"] = 0
    elif align == "left":
        fmt["left_chars"] = ind
        fmt["first_line_chars"] = 0
    else:
        fmt["first_line_chars"] = 0
    format_range(rr, fmt, log)
    return 1


WESTERN_PUNCT = "[“”‘’–—…±°×÷·α-ωΑ-Ω]"


def fix_western_punct(doc, font, log: Log):
    """英文稿里，中文输入法打的弯引号、破折号、±、希腊字母等带“按中文显示”标记，会用宋体、占一个字宽。
    Word 不让直接去掉这个标记，只能原位换成同一个字符的西文版：文字不变，所以这一步不进修订。返回处理个数。"""
    font = log.font(font)
    n = 0
    old = doc.TrackRevisions
    doc.TrackRevisions = False
    try:
        rng, hits, last = doc.Content, [], -1
        f = rng.Find
        f.ClearFormatting()
        while f.Execute(WESTERN_PUNCT, False, False, True, False, False, True, 0):  # 命中后 rng 自动移到下一处
            if rng.Start <= last:
                break
            last = rng.Start
            if len(rng.Text or "") == 1 and (rng.Font.Name or "") not in (font, "Cambria Math", "Symbol") \
                    and not rng.OMaths.Count:
                hits.append(last)
        for start in reversed(hits):  # 先找全再改，改动不影响查找
            rng = doc.Range(start, start + 1)
            ch = rng.Text
            if any(rng.Revisions(k).Type == 2 for k in range(1, rng.Revisions.Count + 1)):
                continue
            keep = {a: getattr(rng.Font, a) for a in ("Bold", "Italic", "Superscript", "Subscript", "Size")}
            rng.InsertSymbol(ord(ch), font, True)
            new = doc.Range(start, start + 1)
            if new.Text != ch:
                raise RuntimeError(f"替换“{ch}”后文字不一致")
            for a, v in keep.items():
                if getattr(new.Font, a) != v:
                    setattr(new.Font, a, v)
            n += 1
    except Exception as e:
        log.warnings.append(f"西文标点字体只处理了 {n} 处：{e}")
    finally:
        doc.TrackRevisions = old
    return n


def add_comment(doc, rng, text, log: Log):
    try:
        head = text[:text.find("】") + 1] if text.startswith("【") else None
        if head:  # 同一步重做时不重复加批注
            for k in range(1, doc.Comments.Count + 1):
                if doc.Comments(k).Range.Text.startswith(head):
                    return
        retry(doc.Comments.Add, rng, text)
    except Exception as e:
        log.warnings.append(f"批注未添加：{e}")


FONT_KEYS = ("font_cn", "font_en", "size", "bold", "italic", "color")


def style_name(preset, role):
    prefix = preset.get("style_prefix", "AW")
    short = S.ROLES[role].split("（")[0].split(" / ")[0].split("、")[0]
    return f"{prefix}-{short}"


def ensure_style(doc, preset, role, fmt, log: Log, cache: dict):
    """建（或更新）这个角色的段落样式，把格式写进样式定义（样式定义不进修订）。"""
    name = style_name(preset, role)
    if name in cache:
        return name
    try:
        st = doc.Styles(name)
    except Exception:
        st = doc.Styles.Add(name, 1)  # wdStyleTypeParagraph
        try:
            st.BaseStyle = -1  # 基于“正文”
            st.QuickStyle = True
            # Styles.Add 会带上光标所在处的格式（如标题的加粗、缩进、段前分页），先清干净
            st.ParagraphFormat = doc.Styles(-1).ParagraphFormat
            st.Font.Bold = False
            st.Font.Italic = False
            st.Font.Color = WD_COLOR_AUTO
        except Exception:
            pass
    sfmt = {k: v for k, v in fmt.items() if k not in ("style", "lead", "lead_from_heading")}
    # 样式定义每改一项 Word 就全文重排一次（约 0.2 秒/项）。先在副本上改好，再整体赋回去，只重排两次
    try:
        class _Holder:
            pass
        h = _Holder()
        h.Font = st.Font.Duplicate
        h.ParagraphFormat = st.ParagraphFormat.Duplicate
        format_range(h, sfmt, log)
        retry(setattr, st, "Font", h.Font)
        retry(setattr, st, "ParagraphFormat", h.ParagraphFormat)
    except Exception:
        format_range(st, sfmt, log)  # 不支持副本（如某些 WPS 版本）就逐项改
    cache[name] = st
    return name


LINE_WIDTH = [(0.25, 2), (0.5, 4), (0.75, 6), (1.0, 8), (1.5, 12), (2.25, 18), (3.0, 24), (4.5, 36), (6.0, 48)]


def line_width(pt):
    """磅值 -> Word 的线宽枚举（取最接近的档）。"""
    return min(LINE_WIDTH, key=lambda x: abs(x[0] - float(pt)))[1]


def _border(b, pt, log, what):
    if pt in (None, 0, False):
        log.set(b, "LineStyle", 0, what)
    else:
        log.set(b, "LineStyle", 1, what)
        log.set(b, "LineWidth", line_width(pt), what)


def header_cells(tbl, header_rows):
    """按行序取单元格，返回 (表头最后一格的结束位置, 表头下一行的单元格列表)。合并单元格的表也能用。"""
    hdr_end, below = None, []
    cells = tbl.Range.Cells
    for k in range(1, cells.Count + 1):
        c = cells(k)
        ri = c.RowIndex
        if ri <= header_rows:
            hdr_end = c.Range.End
        elif ri == header_rows + 1:
            below.append(c)
        else:
            break
    return hdr_end, below


def keep_table_together(doc, tbl, log, caption_below=False):
    """小表不拆到两页：除最后一行外都“与下段同页”（表题在下方时，最后一行也要跟着表题）。"""
    try:
        rng = tbl.Range
        rng.ParagraphFormat.KeepWithNext = True
        if not caption_below:
            cells = rng.Cells
            k = cells.Count
            last = cells(k).RowIndex
            while k > 1 and cells(k - 1).RowIndex == last:
                k -= 1
            doc.Range(cells(k).Range.Start, rng.End).ParagraphFormat.KeepWithNext = False
    except Exception as e:
        log.warnings.append(f"表格跨页控制未设：{e}")


def format_table(doc, tbl, info, ts: dict, log: Log, preset, mode, styles):
    """排一张表：表内文字、表头、边框（三线表/网格）、表格居中与宽度、垂直居中、表头跨页重复。"""
    rng = tbl.Range
    cell_fmt = ts.get("cell") or S.role_format(preset, "table_text") or {}
    if cell_fmt:
        if mode == "style":
            sn = ensure_style(doc, preset, "table_text", cell_fmt, log, styles)
            log.set(rng, "Style", sn, "表格样式 ")
        # 不能对整张表 ParagraphFormat.Reset()：开着修订的 Word 2016 会把表格拆成一格一格。逐项设，已经对的不会重复写
        format_range(rng, cell_fmt, log)
    hr = int(info.get("header_rows") or 0)
    hdr_end, below = (None, [])
    if hr > 0:
        hdr_end, below = header_cells(tbl, hr)
    if hdr_end and ts.get("header"):
        format_range(doc.Range(rng.Start, hdr_end), ts["header"], log)
    if hdr_end and ts.get("repeat_header", True):
        try:
            doc.Range(rng.Start, hdr_end).Rows.HeadingFormat = True
        except Exception as e:
            log.warnings.append(f"表{info['t']} 表头跨页重复未设：{e}")
    style = ts.get("style", "keep")
    if style == "three_line":
        b = tbl.Borders
        log.set(b, "Enable", False, "边框 ")
        _border(b(-1), ts.get("top_pt", 1.5), log, "上边线 ")       # wdBorderTop
        _border(b(-3), ts.get("bottom_pt", 1.5), log, "下边线 ")    # wdBorderBottom
        for c in below:  # 表头下面那条线 = 表头下一行各格的上边线
            _border(c.Borders(-1), ts.get("header_line_pt", 0.75), log, "表头线 ")
    elif style == "grid":
        b = tbl.Borders
        log.set(b, "Enable", True, "边框 ")
        w = line_width(ts.get("grid_pt", 0.5))
        for attr in ("InsideLineStyle", "OutsideLineStyle"):
            log.set(b, attr, 1, "边框 ")
        log.set(b, "InsideLineWidth", w, "边框 ")
        log.set(b, "OutsideLineWidth", line_width(ts.get("outside_pt", ts.get("grid_pt", 0.5))), "边框 ")
    if ts.get("align"):
        log.set(tbl.Rows, "Alignment", {"left": 0, "center": 1, "right": 2}[ts["align"]], "表格对齐 ")
        log.set(tbl.Rows, "LeftIndent", 0, "表格缩进 ")
    if ts.get("width") == "window":
        try:
            tbl.AutoFitBehavior(2)  # wdAutoFitWindow：撑满版心
        except Exception as e:
            log.warnings.append(f"表{info['t']} 宽度未调：{e}")
    elif ts.get("width") == "content":
        try:
            tbl.AutoFitBehavior(1)
        except Exception as e:
            log.warnings.append(f"表{info['t']} 宽度未调：{e}")
    if ts.get("keep_together", True) and int(info.get("rows") or 99) <= 15:
        keep_table_together(doc, tbl, log, caption_below=ts.get("caption_position", "above") == "below")
    if ts.get("vertical_align"):
        log.set(rng.Cells, "VerticalAlignment", {"top": 0, "center": 1, "bottom": 3}[ts["vertical_align"]], "单元格垂直对齐 ")


def apply_role(doc, rng, role, fmt, preset, log: Log, mode, styles, app=None):
    """给一段区域套某个角色的格式。style 模式：清段落级直接格式 + 套角色样式，再把字体直接补上（不动斜体、上下标等字符格式）。"""
    if mode == "style" and not fmt.get("style"):
        sn = ensure_style(doc, preset, role, fmt, log, styles)
        try:  # 必须先清再套：开着修订的 Word 2016 里，Reset 会把段落样式也清回“正文”
            rng.ParagraphFormat.Reset()
        except Exception as e:
            log.warnings.append(f"清段落格式失败：{e}")
        log.set(rng, "Style", sn, "样式 ")
        format_range(rng, {k: fmt[k] for k in FONT_KEYS if k in fmt}, log, app)
    else:
        format_range(rng, fmt, log, app)


def move_caption(doc, tbl, t, want):
    """修订模式下把表题挪到表的上方（want=above）或下方（below）：目标处插入一份（字符格式原样保留），原段记为修订删除。
    返回 (新表题段的 Range, 新段的段号)；挪不了返回 (None, 原因)。调用时须处在“所有标记”视图（段号含已删段）。"""
    cap = doc.Paragraphs(t["caption_i"]).Range
    if want == "above":
        pos = tbl.Range.Start - 1
        if pos < 0 or t.get("before_i") is None:
            return None, "表格在文档最开头，上方没有段落可放表题"
        if doc.Range(pos, pos + 1).Information(12):  # wdWithInTable：上方紧挨着另一张表
            return None, "表格上方紧挨着别的表"
        # 在上一段的段落标记前插一个回车：上一段在新回车处结束，原段落标记归新表题段
        doc.Range(pos, pos).InsertAfter("\r")
        dst = doc.Range(pos + 1, pos + 1)
        k_new = t["before_i"] + 1
    else:
        pos = tbl.Range.End
        if t.get("after_i") is None:
            return None, "表格后面没有段落"
        doc.Range(pos, pos).InsertBefore("\r")
        dst = doc.Range(pos, pos)
        k_new = t["after_i"]
    # 新段的范围按全文长度的变化来算：Word 2016 赋值后 dst 不会跟着变长，删旧段时 Range 也可能缩短
    start, size = dst.Start, doc.Content.End
    dst.FormattedText = doc.Range(cap.Start, cap.End - 1).FormattedText
    end = start + (doc.Content.End - size) + 1  # 含段落标记
    cap_start, size = cap.Start, doc.Content.End
    cap.Delete()
    gone = size - doc.Content.End if cap_start < start else 0  # 没开修订时旧段真的删掉了，后面的位置前移
    return doc.Range(start - gone, end - gone), k_new


def shift_after_insert(paras, tables, k_new):
    """在段号 k_new 处插入了一段（原 k_new 及以后的段号都 +1）。"""
    for p in paras:
        if p["i"] >= k_new:
            p["i"] += 1
    for t in tables or []:
        for key in ("before_i", "after_i", "caption_i"):
            if t.get(key) is not None and t[key] >= k_new:
                t[key] += 1


def verify_tables(doc, tables):
    """表格没被增删、首格文字和行列数没变；顺带刷新位置。返回对不上的表号。"""
    from .extract import extract_tables
    now = {t["t"]: t for t in extract_tables(doc)}
    bad = []
    for t in tables:
        q = now.get(t["t"])
        if q is None or q["fp"] != t["fp"]:
            bad.append(t["t"])
        else:
            t["start"], t["end"] = q["start"], q["end"]
    return bad


def move_captions(doc, paras, tables, ts, preset, log: Log, mode, styles, app=None, only=None):
    """把位置不对的表题挪到规范要求的一侧，并同步段号（paras、tables 原地更新）。返回 (挪了的, 没挪的)。"""
    want = ts.get("caption_position")
    if not want or not ts.get("move_caption", True):
        return [], []
    moved, unmoved = [], []
    fmt = S.role_format(preset, "table_caption") or {}
    for t in tables:
        if only is not None and t["t"] != only:
            continue
        if t.get("role") != "data" or not t.get("caption_i") or t.get("caption_pos") == want:
            continue
        if any(p["i"] in (t["caption_i"] - 1, t["caption_i"] + 1) and p["role"] == "table_caption" for p in paras):
            unmoved.append({"t": t["t"], "why": "表号和表题分成两段，请手动挪"})
            continue
        tbl = doc.Tables(t["t"])
        old = next(p for p in paras if p["i"] == t["caption_i"])
        new, k = move_caption(doc, tbl, t, want)
        if new is None:
            unmoved.append({"t": t["t"], "why": k})
            continue
        shift_after_insert(paras, tables, k)
        tracked = True
        try:
            tracked = bool(doc.TrackRevisions)
        except Exception:
            pass
        if tracked:  # 修订模式：原段还在（显示为删除），段号保留
            old.update(role="skip", conf="high", deleted=True, why=f"表题已挪到表{'上' if want == 'above' else '下'}方，此段为修订删除")
        else:  # 不留修订时原段真的没了，后面的段号 -1
            gone = old["i"]
            paras.remove(old)
            for p in paras:
                if p["i"] > gone:
                    p["i"] -= 1
            for tt in tables:
                for key in ("before_i", "after_i", "caption_i"):
                    if tt.get(key) is not None and tt[key] > gone:
                        tt[key] -= 1
            if k > gone:
                k -= 1
        paras.append({"i": k, "start": new.Start, "end": new.End, "text": old["text"], "len": old.get("len"),
                      "fp": old["fp"], "in_table": False, "in_toc": False,
                      "role": "table_caption", "conf": "high", "why": f"从表{'下' if want == 'above' else '上'}方挪来"})
        paras.sort(key=lambda p: p["i"])
        t["caption_i"], t["caption_pos"] = k, want
        if fmt:
            start = new.Start
            apply_role(doc, new, "table_caption", fmt, preset, log, mode, styles, app)
            lead = lead_format(preset, fmt, old["text"])
            if lead:
                format_range(doc.Range(start, start + lead[0]), lead[1], log)
        moved.append(t["t"])
    if moved:  # 按新段号刷新位置，并核对挪动后段号对得上
        fresh = {q["i"]: q for q in extract(doc, light=True)}
        for p in paras:
            q = fresh.get(p["i"])
            if not same_text(p, q):
                log.warnings.append(f"挪表题后段 {p['i']} 对不上，请重新 extract")
                break
            p["start"], p["end"] = q["start"], q["end"]
        verify_tables(doc, tables)
    return moved, unmoved


@contextmanager
def _steady_view(doc, keep_hidden):
    """切到“所有标记”，并收起格式修订和批注气泡（一边改一边重画气泡会慢 5 倍，画面也乱）。
    keep_hidden() 为真（后面还有步骤没做）就保持收起；全部做完或中途出错，都显示出来。"""
    set_markup(doc, balloons=False)
    try:
        yield
    finally:
        if not keep_hidden():
            set_markup(doc, balloons=True)


def _refresh(doc, paras, tables, changed=()):
    """段落位置变了以后按段号重新取位置；changed 里的段文字指纹也变了，一并更新。"""
    fresh = {q["i"]: q for q in extract(doc, light=True)}
    for p in paras:
        q = fresh.get(p["i"])
        if q:
            p["start"], p["end"] = q["start"], q["end"]
            if p["i"] in changed:
                p.update({k: q[k] for k in ("fp", "text", "len")})
                p.pop("float_images", None)
    verify_tables(doc, tables)


def _figure_note(fig):
    out = [f"{fig['inlined']} 张浮动图片转成嵌入式"] if fig.get("inlined") else []
    if fig.get("resized"):
        out.append(f"{len(fig['resized'])} 张图缩放（{'，'.join(fig['resized'][:4])}）")
    if fig.get("left"):
        out.append(f"{fig['left']} 张文字绕排的浮动图片没动，请手动确认")
    return "图片：" + "；".join(out) + "。图片大小的改动不进修订，可 Ctrl+Z 撤销本步" if out else ""


def _scroll(doc, rng):
    try:
        doc.ActiveWindow.ScrollIntoView(rng, True)
    except Exception:
        pass


def _table_note(ts, res, preset):
    done, moved, unmoved = res["tables"], res.get("captions_moved", []), res.get("captions_not_moved", [])
    desc = {"three_line": "三线表", "grid": "网格表", "keep": "边框不动"}.get(ts.get("style", "keep"))
    return (f"{len(done)} 张表改为{desc}，表内文字：{describe(ts.get('cell') or {})}"
            + (f"；跳过 {len(res['tables_skipped'])} 张（封面信息栏等）" if res.get("tables_skipped") else "")
            + (f"；{len(moved)} 个表题挪到表{'上' if ts.get('caption_position', 'above') == 'above' else '下'}方（修订里是一处插入、一处删除）" if moved else "")
            + ("；" + "；".join(f"表{x['t']} 表题没挪：{x['why']}" for x in unmoved) if unmoved else "")
            + "。表格边框、宽度的改动不进修订，可 Ctrl+Z 撤销本步")


def _cursors(doc, steps, only):
    todo = []
    for k, st in enumerate(steps, 1):
        if not only or k in only:
            todo += [("table", it[1]) if it[0] == "table" else (it[1], it[2][0]) for it in items(st)]
            if st.get("page"):
                todo.append(("page", None))
    return Cursors(doc, todo)


@contextmanager
def closing_quietly(show):
    try:
        yield
    finally:
        if show:
            show.close()


def run_steps(app, doc, paras, preset, steps_to_run=None, delay=0.0, track=True,
              comments=True, author=None, on_step=None, mode="style", tables=None, order=None, cursors=False):
    """执行分步排版。steps_to_run: None=全部，或步骤序号列表（从 1 起）。order 见 order.py。"""
    wait_ready(app)
    log = Log(app)
    styles = {}
    tables = tables or []
    steps = build_steps(paras, tables, preset, order)
    fresh_roles = new_roles(steps)
    ts = preset.get("table") or {}
    pname = "Automatic Word · " + preset.get("name", "")
    results = []
    box = None
    # 整个过程只切一次视图：开头收起格式修订和批注气泡，最后一步做完再一起显示。
    # 分多次调用（一次一步）时，中间几次结束后保持收起，免得画面来回闪。
    finished = False
    show = _cursors(doc, steps, steps_to_run) if cursors else None
    with _steady_view(doc, lambda: finished and len(steps) not in {r["step"] for r in results}), \
            as_author(app, author, doc) as named, tracking(doc, track), closing_quietly(show):
        for k, st in enumerate(steps, 1):
            if steps_to_run and k not in steps_to_run:
                continue
            name = f"第{k}步 {st['name']}"
            res = {"step": k, "name": st["name"], "paragraphs": 0, "notes": []}
            t0 = time.time()
            try:
                app.StatusBar = f"Automatic Word：{name}…"
            except Exception:
                pass
            # 批注、页脚改动可能让位置偏移，每步开始按段号刷新位置
            fresh = {q["i"]: q for q in extract(doc, light=True)}
            for p in paras:
                q = fresh.get(p["i"])
                if q:
                    p["start"], p["end"] = q["start"], q["end"]
            if st["ts"]:
                verify_tables(doc, tables)
            for attempt in range(3):  # Word 正忙拒绝调用时整步重做（格式设置可重复，批注会查重）
                try:
                    res["paragraphs"] = 0
                    with UndoGroup(app, f"Automatic Word {name}"):
                        if st.get("western_punct"):
                            body = S.role_format(preset, "body") or {}
                            if body.get("font_en"):
                                with frozen(app):
                                    res["punct_fixed"] = fix_western_punct(doc, body["font_en"], log)
                        if st.get("page") and preset.get("page"):
                            _scroll(doc, doc.Range(0, 0))
                            if show:
                                show.work("page", None, 0, paras[0]["end"] - 1 if paras else 0, "页边距、行号、页码")
                            with frozen(app):
                                res["notes"] = apply_page(doc, preset["page"], log, preset)
                                # 版心定了，再看一遍题注是一行还是多行。要在加批注之前做：批注会占一个字符，位置就错了
                                for p in paras:
                                    if p["role"] in ("figure_caption", "table_caption") and not p.get("deleted"):
                                        F.short_caption(doc, p, S.role_format(preset, p["role"]) or {})
                            if show and paras:
                                show.done("page", None, 0, paras[0]["end"] - 1)
                            if comments and res["notes"] and doc.Paragraphs.Count:
                                add_comment(doc, doc.Paragraphs(1).Range,
                                            f"【{name}】{pname}：" + "；".join(res["notes"]) + "（页面设置不进修订，可 Ctrl+Z 撤销本步）", log)
                        if st.get("page_number") and preset.get("page_number"):
                            res["footers"] = apply_page_number(doc, preset["page_number"], log)
                        anchor, counts = None, {}
                        done = []
                        for it in items(st):  # 从上到下
                            if it[0] == "table":
                                t = it[1]
                                if t.get("role") != "data":
                                    if t["t"] not in res.setdefault("tables_skipped", []):
                                        res["tables_skipped"].append(t["t"])
                                    continue
                                tbl = doc.Tables(t["t"])
                                _scroll(doc, tbl.Range)
                                if show:
                                    show.work("table", t, tbl.Range.Start, tbl.Range.End - 1, {"three_line": "三线表", "grid": "网格表"}.get(ts.get("style"), "表格"))
                                with frozen(app):
                                    format_table(doc, tbl, t, ts, log, preset, mode, styles)
                                    moved, unmoved = move_captions(doc, paras, tables, ts, preset, log, mode, styles, app, only=t["t"])
                                done.append(t["t"])
                                if show:
                                    show.done("table", t, tbl.Range.Start, tbl.Range.End - 1)
                                if moved:
                                    res["paras_changed"] = True
                                    res.setdefault("captions_moved", []).extend(moved)
                                if unmoved:
                                    res["captions_not_moved"] = [x for x in res.get("captions_not_moved", []) if x["t"] != t["t"]] + unmoved
                                anchor = anchor or t
                            else:
                                role = it[1]
                                ps = [p for p in it[2] if p["role"] == role]  # 刚挪走的表题已记为删除，跳过
                                if not ps:
                                    continue
                                fmt = S.role_format(preset, role)
                                fig = res.setdefault("figures", {}) if any(p.get("has_image") or p.get("float_images") for p in ps) else {}
                                if role == "figure":
                                    hit = {p["i"]: n for p in ps if p.get("float_images") for n in [F.to_inline(doc, p, log)] if n}
                                    if hit:  # 转成嵌入式会占一个字符，后面的位置都变了
                                        fig["inlined"] = fig.get("inlined", 0) + sum(hit.values())
                                        _refresh(doc, paras, tables, hit)
                                        res["paras_changed"] = True
                                rng = doc.Range(ps[0]["start"], ps[-1]["end"])
                                _scroll(doc, rng)
                                if show:
                                    show.work(role, ps[0], rng.Start, rng.End - 1, describe(fmt))
                                with frozen(app):
                                    apply_role(doc, rng, role, fmt, preset, log, mode, styles, app)
                                    for p in ps:
                                        lead = lead_format(preset, fmt, p["text"])
                                        if lead:
                                            format_range(doc.Range(p["start"], p["start"] + lead[0]), lead[1], log)
                                        if role in ("figure_caption", "table_caption"):
                                            F.short_caption(doc, p, fmt)
                                        if p.get("float_images"):
                                            fig["left"] = fig.get("left", 0) + F.center_floats(doc, p)[1]
                                        if p.get("has_image"):
                                            if role == "figure_caption":  # 图和图题在同一段（用换行隔开）
                                                doc.Range(p["start"], p["end"]).ParagraphFormat.Alignment = 1
                                                F.unclip(doc, p)
                                            if role in ("figure", "figure_caption"):
                                                figure = S.role_format(preset, "figure")
                                                if figure:
                                                    box = box or F.body_box(doc, preset)
                                                    fig.setdefault("resized", []).extend(F.resize(doc, p, figure, box))
                                            else:
                                                F.unclip(doc, p)
                                if show:
                                    show.done(role, ps[0], ps[0]["start"], ps[-1]["end"] - 1)
                                counts[role] = counts.get(role, 0) + len(ps)
                                res["paragraphs"] += len(ps)
                                anchor = anchor or ps[0]
                            if delay:
                                time.sleep(min(delay, 0.3))
                        res["tables"] = done
                        if comments and anchor is not None:
                            desc = [f"{S.ROLES[r].split('（')[0]} {c} 段：{describe(S.role_format(preset, r))}"
                                    for r, c in counts.items() if r in fresh_roles[k - 1]]
                            same = [f"{S.ROLES[r].split('（')[0]} {c} 段" for r, c in counts.items() if r not in fresh_roles[k - 1]]
                            if same:
                                desc.append("格式同前：" + "、".join(same))
                            if done:
                                desc.append(_table_note(ts, res, preset))
                            if _figure_note(res.get("figures", {})):
                                desc.append(_figure_note(res["figures"]))
                            if "t" in anchor:
                                at = doc.Tables(anchor["t"]).Range.Cells(1).Range
                                at.MoveEnd(1, -1)
                            else:
                                at = doc.Range(anchor["start"], anchor["end"] - 1)
                            add_comment(doc, at, f"【{name}】{pname}。" + "；".join(desc), log)
                    break
                except Exception as e:
                    if not is_busy(e) or attempt == 2:
                        raise
                    log.warnings.append(f"{name}：Word 正忙，已重做本步")
                    time.sleep(2)
                    wait_ready(app, 60)
            res["seconds"] = round(time.time() - t0, 1)
            results.append(res)
            if on_step:
                on_step(res)
            if delay:
                time.sleep(delay)
        finished = True
        try:
            app.StatusBar = "Automatic Word：排版完成"
        except Exception:
            pass
    return {"steps": results, "warnings": log.warnings, "author": author if named else "Word 当前用户（还开着别的文档，没换署名）"}


def describe(fmt: dict) -> str:
    if not fmt:
        return ""
    parts = []
    if fmt.get("font_cn"):
        fc = fmt["font_cn"]
        parts.append(fc if isinstance(fc, str) else fc[0])
    if fmt.get("size") is not None:
        pt = S.size_pt(fmt["size"])
        name = next((k for k, v in S.ZIHAO.items() if v == pt), None)
        parts.append(name or f"{pt:g}pt")
    if fmt.get("bold"):
        parts.append("加粗")
    if fmt.get("italic"):
        parts.append("斜体")
    if fmt.get("first_line_mm"):
        parts.append(f"首行缩进{fmt['first_line_mm']:g}mm")
    if fmt.get("hanging_mm"):
        parts.append(f"悬挂缩进{fmt['hanging_mm']:g}mm")
    if fmt.get("align"):
        parts.append({"left": "左对齐", "center": "居中", "right": "右对齐", "justify": "两端对齐", "distribute": "分散对齐"}[fmt["align"]])
    if fmt.get("first_line_chars"):
        parts.append(f"首行缩进{fmt['first_line_chars']:g}字")
    ls = S.line_spacing(fmt.get("line_spacing"))
    if ls:
        parts.append(f"行距{'固定' if ls[0] == 'exact' else ''}{ls[1]:g}{'磅' if ls[0] != 'multiple' else '倍'}")
    return "、".join(parts)


def annotate(app, doc, paras, author=None, skip_roles=("body", "blank", "table_text", "skip")):
    """把识别结果用批注标在文档里，供人核对（不改格式）。"""
    log = Log(app)
    n = 0
    with as_author(app, author, doc), tracking(doc, False):
        for p in paras:
            if p["role"] in skip_roles:
                continue
            rng = doc.Range(p["start"], max(p["start"], p["end"] - 1))
            add_comment(doc, rng, f"识别为：{S.ROLES.get(p['role'], p['role'])}（{p['role']}；依据：{p.get('why', '')}）", log)
            n += 1
    return {"comments": n, "warnings": log.warnings}


COMMENT_PREFIXES = ("【第", "识别为：", "【检查")


def clear_comments(doc, prefixes=COMMENT_PREFIXES):
    """删掉本工具加的批注（按批注开头的固定字样认，不按作者，因为 Office 账号会改写作者名）。"""
    n = 0
    for k in range(doc.Comments.Count, 0, -1):
        c = doc.Comments(k)
        try:
            if c.Range.Text.startswith(prefixes):
                c.Delete()
                n += 1
        except Exception:
            pass
    return n
