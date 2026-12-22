"""英文期刊论文（SCI 投稿稿）的规则预识别。角色同 spec.ROLES，一级标题用 heading1。"""
from __future__ import annotations

import re

_I = re.I
FRONT_HEAD = re.compile(r"^(abstract|summary|highlights|graphical abstract|key ?points|significance( statement)?|plain language summary)\s*[:.]?$", _I)
ABS_INLINE = re.compile(r"^(abstract|summary)\s*[:.\u2014\u2013-]\s*\S", _I)
KEYWORDS = re.compile(r"^(key\s*-?words?|index terms)\b\s*([:\u2014\u2013-]|$)", _I)
REFS = re.compile(r"^(references?( and notes)?|bibliography|literature cited|works cited|reference list)\s*:?$", _I)
LEGENDS = re.compile(r"^((list of )?(figures?|tables?)( captions?| legends?)?|tables and figures|figures and tables)\s*:?$", _I)
CAP = re.compile(r"^(?P<kind>(extended data |supplementary )?(fig(ure)?s?|table|scheme|box))\.?\s*(?P<num>[A-Z]?\d+([.\-]\d+)?|[IVX]+)(?P<sub>[a-z])?\s*(?P<sep>[.:|\u2013\u2014]|$)?\s*(?P<rest>.*)$", _I)
VERB = re.compile(r"^(\([a-z]\)\s*)?(also |clearly |further )?(shows?|showed|presents?|illustrates?|displays?|depicts?|compares?|summari[sz]es?|lists?|gives?|provides?|reveals?|indicates?|demonstrates?|reports?|contains?|and|is|are|was|were|,)\b", _I)
MAIN = re.compile(r"^(introduction|background|related works?|literature review|theor(y|etical \w+)|materials? and methods?|methods?( and materials?)?|methodology|"
                  r"data( and methods?)?|data sources?|study (area|region|site)s?( and data)?|experiment(s|al)?( \w+)?|online methods|"
                  r"results?|results? and discussions?|discussions?|discussion and conclusions?|conclusions?( and \w+)?|concluding remarks|"
                  r"limitations?( and future (work|research))?|implications|main)\s*[:.]?$", _I)
BACK_WORDS = (r"acknowledge?ments?|funding( sources?| information| statement)?|(authors?'?\u2019?s? )?contributions?( statement)?|author contributions?( statement)?|"
              r"credit (authorship contribution statement|author statement)|declarations?( of (competing|conflicting|conflicts? of) interests?)?|"
              r"(conflicts? of|competing) interests?( statement)?|declaration of generative ai.*|"
              r"(data|code|data and code|data and materials?|software)( and \w+)? availability( statement)?|availability of data.*|ethic(s|al)( \w+){0,4}|consent (for|to) \w+|"
              r"supplementary (information|materials?|data)|supporting information|additional information|abbreviations|nomenclature|open research|orcid( ids?)?")
BACK = re.compile(rf"^({BACK_WORDS})\s*[:.]?$", _I)
BACK_INLINE = re.compile(rf"^({BACK_WORDS})\s*:\s*\S", _I)
APPENDIX = re.compile(r"^(appendix|appendices|annex)(\s+[A-Z\d]+)?\s*([.:].{0,100})?$", _I)
NUM = re.compile(r"^(?P<n>\d{1,2}(\.\d{1,2}){0,3})\.?\s+(?P<t>[A-Z\d(].*)$")
AFFIL = re.compile(r"\b(universit|institut|department|dept\b|school of|college|laborator|academy|cent(er|re) (for|of)|hospital|faculty|key lab|ministry|research station|co\., ltd)", _I)
CORR = re.compile(r"@|^\W*(corresponding|correspondence|e-?mail|these authors|equal contribution|contributed equally|present address)", _I)
NOTE = re.compile(r"^(notes?|sources?|data sources?)\s*[:.]\s*\S", _I)
STOP = (".", "?", "!", ";", ",")


def caption_kind(t):
    """题注返回 'figure' / 'table'；“Figure 1 shows…”这类正文句返回 None。"""
    m = CAP.match(t)
    if not m or VERB.match(m.group("rest")):
        return None
    if not m.group("rest"):  # 只有“Table 1”一行（APA 体例，表题在下一行）
        return "table" if "table" in m.group("kind").lower() else "figure"
    if not m.group("sep"):  # “Figure 1 Study area”：没有标点时，要求短、首字母大写、不以句号收
        rest = m.group("rest")
        if not (rest[:1].isupper() or rest[:1] == "(") or len(rest) > 100 or rest.endswith("."):
            return None
    kind = m.group("kind").lower()
    return "table" if "table" in kind else "figure"


def _short(p, t, n=120):
    return p["len"] <= n and not t.endswith(STOP)


def classify_sci(paras):
    state = "front"      # front -> abstract -> body -> refs / tail
    title = False
    in_high = want_kw = after_table = False
    label = None         # 上一段是单独一行的“Table 1”/“Figure 1”
    for p in paras:
        t = p["text"].strip().lstrip("/ ") if p.get("has_image") else p["text"].strip()  # 嵌入图片显示成“/”
        num = (p.get("list") or "").strip()
        role, conf, why = "body", "low", "默认正文"
        m = NUM.match(t)
        level = None
        if m:
            level = m.group("n").count(".") + 1
        elif re.match(r"^\d{1,2}(\.\d{1,2}){0,3}\.?$", num):
            level = num.strip(".").count(".") + 1
        core = m.group("t") if m else t
        looks_head = p.get("bold") is True or p.get("outline") in (1, 2, 3, 4)
        kind = caption_kind(t) if t else None

        if p.get("deleted"):
            role, conf, why = "skip", "high", "整段已被修订删除（未接受）"
        elif p.get("in_toc"):
            role, conf, why = "skip", "high", "自动目录内"
        elif p.get("in_table"):
            role, conf, why = "table_text", "high", "表格内"
        elif p.get("display_math") or (p.get("has_image") and re.match(r"^\(\s*[A-Z]?\d+([.\-]\d+)?\s*\)$", t)):
            role, conf, why = "equation", "high", "独立公式"
        elif not t or p.get("image_only"):
            role, conf, why = ("figure", "high", "图片段") if p.get("has_image") else ("blank", "high", "空段")
        elif want_kw:
            role, conf, why, want_kw = "keywords", "mid", "Keywords 下一行", False
        elif FRONT_HEAD.match(t):
            role, conf, why = "abstract_heading", "high", "摘要/亮点字样"
            in_high = not re.match(r"abstract|summary|sig|plain", t, _I)
            state = "abstract"
        elif ABS_INLINE.match(t):
            role, conf, why = "abstract_body", "high", "摘要连排"
            state, in_high = "abstract", False
        elif KEYWORDS.match(t):
            role, conf, why = "keywords", "high", "关键词"
            want_kw = p["len"] <= 12
            state = "body" if state != "refs" else state
        elif label and p["len"] <= 250:
            role, conf, why = label, "mid", "编号下一行的题名"
        elif kind:
            role, conf, why = f"{kind}_caption", "high", "图题" if kind == "figure" else "表题"
        elif REFS.match(core):
            role, conf, why, state = "references_heading", "high", "References 字样", "refs"
        elif LEGENDS.match(t):
            role, conf, why, state = "backmatter_heading", "high", "图表清单字样", "tail"
        elif APPENDIX.match(core):
            role, conf, why, state = "appendix_heading", "high", "Appendix 字样", "tail"
        elif BACK.match(core) and state != "front":
            ack = re.match(r"acknowl", core, _I)
            role, conf, why = ("acknowledgement_heading" if ack else "backmatter_heading"), "high", "文末小节"
            state = "tail"
        elif BACK_INLINE.match(t) and state != "front":
            role, conf, why = "body_lead", "mid", "文末小节连排"
            state = "tail" if state == "refs" else state
        elif state == "refs":
            role, conf, why = "reference_item", "high" if re.match(r"^(\[\d+\]|\d+[.)])", t) or num else "mid", "参考文献区"
        elif MAIN.match(core) and p["len"] <= 80:
            role, conf, why, state = f"heading{min(level or 1, 4)}", "high", "常见章节名", "body"
        elif title and level and level >= 2 and _short(p, t):
            role, conf, why, state = f"heading{min(level, 4)}", "high", "编号标题", "body"
        elif title and level == 1 and state != "front" and _short(p, t) and (looks_head or (not num and p["len"] <= 60)):
            role, conf, why, state = "heading1", "high" if looks_head else "mid", "一级编号", "body"
        elif not title:
            role, conf, why, title = "title", "high" if p["len"] <= 300 else "low", "首个非空段", True
        elif state == "front" and CORR.search(t) and p["len"] <= 300:
            role, conf, why = "correspondence", "high", "通讯作者/邮箱"
        elif state == "front" and AFFIL.search(t) and p["len"] <= 400:
            role, conf, why = "affiliation", "high", "单位字样"
        elif state == "front" and p["len"] <= 400 and not t.endswith("."):
            role, conf, why = "author", "mid", "题目与摘要之间"
        elif state == "abstract":
            role, conf, why = ("list_item", "mid", "亮点条目") if in_high else ("abstract_body", "high", "摘要之后")
        elif NOTE.match(t) and (after_table or p["len"] <= 200):
            role, conf, why = "note", "high" if after_table else "mid", "表注"
        elif p.get("outline") in (1, 2, 3, 4) and _short(p, t, 160):
            role, conf, why = f'heading{p["outline"]}', "mid", f'原文大纲级别 {p["outline"]}'
            state = "body"
        elif _short(p, t, 100) and not num and p.get("bold") is True:
            role, conf, why = "heading2", "mid", "整段加粗短句"
        elif _short(p, t, 100) and not num and p.get("italic") is True:
            role, conf, why = "heading3", "mid", "整段斜体短句"
        elif num or re.match(r"^([\u2022\u25cf\u25aa\u00b7]|[-\u2013]\s|\(?\d{1,2}[.)]\s|\(?[a-z][.)]\s)", t):
            role, conf, why = "list_item", "mid", "列表"
        if role not in ("blank",):
            after_table = role == "table_text"
            cm = CAP.match(t) if kind and role.endswith("_caption") else None
            label = role if cm and not cm.group("rest") else None
        p["role"], p["conf"], p["why"] = role, conf, why
