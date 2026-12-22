"""分步顺序。
document（默认）：从题目开始，按文档从上到下一节一节排，每节里标题、正文、图、表按出现的先后处理，最后统一标点、页面和页码。
kind：按预设 steps 里写的类别排（全文题目 → 全文标题 → 全文正文……）。"""
from . import spec as S

FRONT, ABSTRACT, TOC, MAIN, REFS, BACK, TAIL = "front", "abstract", "toc", "main", "refs", "back", "tail"
STARTS = {"abstract_heading": ABSTRACT, "abstract_body": ABSTRACT, "toc_heading": TOC, "references_heading": REFS,
          "acknowledgement_heading": BACK, "appendix_heading": BACK, "backmatter_heading": BACK,
          "attachment_note": TAIL, "signature": TAIL, "date": TAIL, "cc": TAIL}
FIXED = {ABSTRACT: "摘要与关键词", TOC: "目录", REFS: "参考文献", TAIL: "附件与落款"}


def sections(paras):
    """按大标题把段落切成几节：[(类别, 名称, [段...])]，保持文档顺序。"""
    ps = [p for p in sorted(paras, key=lambda p: p["i"]) if not p.get("in_table")]
    roles = {p["role"] for p in ps}
    top = {"chapter", "heading1"} & roles or next(({r} for r in ("heading2", "heading3") if r in roles), set())
    out = [[FRONT, "", []]]
    for p in ps:
        kind = MAIN if p["role"] in top else STARTS.get(p["role"])
        if kind == MAIN or (kind and kind != out[-1][0]):
            text = " ".join(p["text"].split()).replace("】", "]")
            out.append([kind, FIXED.get(kind) or "“" + (text[:28] + "…" if len(text) > 28 else text) + "”", []])
        out[-1][2].append(p)
    return out


def _front_name(ps):
    has = {p["role"] for p in ps}
    parts = [n for n, rs in (("版头", {"org_mark", "doc_number"}), ("题目", {"title", "subtitle"}),
                             ("作者与单位", {"author", "affiliation", "correspondence"}), ("主送机关", {"recipient"}),
                             ("开头正文", {"body", "body_lead", "list_item"})) if has & rs]
    return "、".join(parts) or "文档开头"


def build_steps(paras, tables, preset, order=None):
    """返回步骤列表；每步带 ps（要排的段）、ts（要处理的表）和 page / page_number / western_punct 标记。"""
    order = order or preset.get("order") or "document"
    if order not in ("document", "kind"):
        raise ValueError("order 只能是 document（从题目往下）或 kind（按类别）")
    base = S.default_steps(preset)
    tables = tables or []
    if order == "kind":
        out = []
        for st in base:
            rs = {r for r in st.get("roles", []) if S.role_format(preset, r)}
            out.append({**st, "ps": [p for p in paras if p["role"] in rs], "ts": tables if st.get("table") else []})
        return out
    rs = {r for st in base for r in st.get("roles", []) if S.role_format(preset, r)}
    left = list(tables) if preset.get("table") and any(st.get("table") for st in base) else []
    out, secs = [], sections(paras)
    for n, (kind, name, ps) in enumerate(secs):
        end = next((q[2][0]["start"] for q in secs[n + 1:] if q[2]), None)
        ts = [t for t in left if end is None or t["start"] < end]
        left = [t for t in left if t not in ts]
        todo = [p for p in ps if p["role"] in rs]
        if not todo and not any(t.get("role") == "data" for t in ts):
            continue  # 封面、目录这类不排的
        if kind == FRONT:
            name = _front_name(todo)
        elif kind == BACK:
            has = {p["role"] for p in todo}
            name = "、".join(x for x, r in (("文末声明", "backmatter_heading"), ("致谢", "acknowledgement_heading"),
                                          ("附录", "appendix_heading")) if r in has) or name
        out.append({"name": name, "ps": todo, "ts": ts})
    if any(st.get("western_punct") for st in base):
        out.append({"name": "全文西文标点字体", "western_punct": True, "ps": [], "ts": []})
    page = {k: True for k in ("page", "page_number") if preset.get(k) and any(st.get(k) for st in base)}
    if page:
        ln = (preset.get("page") or {}).get("line_numbers")
        out.append({"name": "最后统一页面" + ("、行号" if ln else "") + ("、页码" if "page_number" in page else ""),
                    **page, "ps": [], "ts": []})
    return out


def items(step):
    """一步里要做的事，按文档先后：("paras", 角色, [段...]) 相邻同角色的合成一项，或 ("table", 表)。"""
    todo = [(p["start"], "p", p) for p in step["ps"]] + [(t["start"], "t", t) for t in step["ts"]]
    out = []
    for _, k, x in sorted(todo, key=lambda a: a[0]):
        if k == "t":
            out.append(("table", x))
        elif out and out[-1][0] == "paras" and out[-1][1] == x["role"] and out[-1][2][-1]["end"] == x["start"]:
            out[-1][2].append(x)
        else:
            out.append(("paras", x["role"], [x]))
    return out


def new_roles(steps):
    """每步里第一次出现的角色（批注里只在第一次写明格式）。"""
    seen, out = set(), []
    for st in steps:
        rs = {p["role"] for p in st["ps"]}
        out.append(rs - seen)
        seen |= rs
    return out
