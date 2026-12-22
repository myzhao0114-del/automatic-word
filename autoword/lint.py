"""内容体检：只报告、不改字。查题注编号与引用、参考文献引用、全角标点、多余空格、单位空格等投稿常见问题。"""
from __future__ import annotations

import re

SKIP = {"skip", "blank", "cover", "table_text", "equation", "figure"}
CAPS = ("figure_caption", "table_caption")
NUMSEP = r"\d+(?:[.\-－–]\d+)?"
CAP_NUM = re.compile(rf"^\s*(?:(extended data|supplementary)\s+)?(fig(?:ure)?s?\.?|table|图|表)\s*(S?{NUMSEP})", re.I)
UNIT = re.compile(r"(?<![\w.])(\d+(?:\.\d+)?)(mm|cm|km|kg|mg|μm|µm|nm|mL|kPa|hPa|MPa|kHz|MHz|GHz|ha)\b")
RANGE = re.compile(r"(?<![\w\-./])(\d{1,4})-(\d{1,4})(?![\w\-/])")


def _norm(n):
    return re.sub(r"[－–\-]", ".", n).upper()


def _text(doc, p):
    t = doc.Range(p["start"], p["end"]).Text or ""
    return t.replace("\r", "").replace("\x07", "").replace("\x05", "").replace("\x0b", " ")


def _expand(s):
    out = []
    for part in re.split(r"[,，;；]", s):
        m = re.match(r"^\s*(\d+)\s*(?:[-–—~]\s*(\d+))?\s*$", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2) or m.group(1))
            if b - a < 200:
                out += range(a, b + 1)
    return out


def lint(doc, paras, scheme):
    en = scheme == "sci"
    items = [(p, _text(doc, p)) for p in paras if p["role"] not in SKIP and p["len"]]
    out = []

    def add(p, rule, msg):
        out.append({"i": p["i"] if p else None, "rule": rule, "problem": msg, "text": p["text"][:40] if p else ""})

    # 题注：重号、跳号、正文没引用、引用了不存在的
    caps, shown = {"figure": {}, "table": {}}, {}
    for p, t in items:
        if p["role"] in CAPS:
            m = CAP_NUM.match(t.lstrip("/ \x0b"))
            if not m:
                continue
            if m.group(1):  # Extended Data / Supplementary 单独编号，不参与
                continue
            kind, n = p["role"].split("_")[0], _norm(m.group(3))
            if n in caps[kind]:
                add(p, "题注重号", f"{m.group(0).strip()} 出现了不止一次")
            caps[kind][n] = p
            shown[n] = m.group(3)
    label = {"figure": ("Figure" if en else "图"), "table": ("Table" if en else "表")}
    pat = {"figure": r"(?:Figures?|Figs?\.?)\s*" if en else r"图\s*", "table": r"Tables?\s*" if en else r"表\s*"}
    body = [(p, t) for p, t in items if p["role"] not in CAPS and p["role"] not in ("reference_item", "attachment_note", "title")
            and not p["role"].startswith("heading")]
    for kind in caps:
        cited = {}
        # “Figs. 1, 2 and 4”“图1-3”之类连写也展开
        rx = re.compile(pat[kind] + rf"((?:S?{NUMSEP}[a-z]?(?:\([a-z]\))?)(?:\s*(?:,|and|&|、|和|至|–|—|to)\s*S?{NUMSEP}[a-z]?(?=[^\w%°]|$))*)", re.I if en else 0)
        for p, t in body:
            for m in rx.finditer(t):
                if re.search(r"(extended data|supplementary)\s*$", t[:m.start()], re.I):
                    continue
                seg = m.group(1)
                nums = [_norm(x) for x in re.findall(rf"S?{NUMSEP}", seg, re.I)]
                r = re.fullmatch(r"(\d+)\s*(?:[-–—]|to|至)\s*(\d+)", seg.strip())
                if r and int(r.group(1)) < int(r.group(2)) < int(r.group(1)) + 30 and _norm(seg) not in caps[kind]:
                    nums = [str(x) for x in range(int(r.group(1)), int(r.group(2)) + 1)]
                for n in nums:
                    cited.setdefault(n, p)
        for n, p in caps[kind].items():
            if n not in cited:
                add(p, "图表未引用", f"正文没有提到 {label[kind]} {shown.get(n, n)}")
        if caps[kind]:
            for n, p in cited.items():
                if n not in caps[kind] and not n.startswith("S"):
                    add(p, "引用了不存在的图表", f"正文提到 {label[kind]} {n}，但没有对应题注")
        plain = [int(n) for n in caps[kind] if n.isdigit()]
        gaps = sorted(set(range(1, max(plain) + 1)) - set(plain)) if plain else []
        if gaps:
            add(None, "题注跳号", f"{label[kind]} 缺 {gaps}")
        if plain != sorted(plain):
            add(None, "题注顺序", f"{label[kind]} 编号没有按出现顺序排：{plain}")

    # 方括号数字引用 与 参考文献条目
    refs = [(p, t) for p, t in items if p["role"] == "reference_item"]
    cites = {}
    for p, t in body:
        for m in re.finditer(r"[\[［](\d+(?:\s*[-–—~,，;；]\s*\d+)*)[\]］]", t):
            for n in _expand(m.group(1)):
                cites.setdefault(n, p)
    if refs and cites:
        n_ref = len(refs)
        for n, p in cites.items():
            if n > n_ref or n == 0:
                add(p, "引用越界", f"引用了 [{n}]，参考文献只有 {n_ref} 条")
        miss = [n for n in range(1, n_ref + 1) if n not in cites]
        if miss:
            add(None, "文献未引用", f"正文没有引用 {miss[:30]}")
        order = list(cites)
        if order != sorted(order):
            bad = next(b for a, b in zip(order, order[1:]) if b < a)
            add(cites[bad], "引用顺序", f"[{bad}] 首次出现得比更大的编号晚（顺序编码制要求按出现顺序编号）")

    # 逐段文字
    abbr, full = [], []
    for p, t in items:
        is_ref = p["role"] == "reference_item"
        if en:
            fw = re.findall(r"[，。；：（）？！、％～　]", t)
            if fw:
                add(p, "全角标点", "英文里混入全角符号 " + " ".join(sorted(set(fw))))
            zh = re.findall(r"[\u4e00-\u9fff]+", t)
            if zh:
                add(p, "残留中文", "、".join(zh[:5]))
            if not is_ref:
                m = RANGE.search(t)
                if m and int(m.group(1)) < int(m.group(2)):
                    add(p, "数字范围用连字符", f"{m.group(0)} 建议改为 {m.group(1)}–{m.group(2)}（en dash）")
            if re.search(r"\bFigs?\.\s*S?\d", t):
                abbr.append(p)
            if re.search(r"\bFigures?\s*S?\d", t):
                full.append(p)
        if re.search(r"\S {2,}\S", t) and p["role"] not in ("signature", "date", "org_mark", "abstract_heading", "acknowledgement_heading", "toc_heading", "author"):
            add(p, "连续空格", "有两个以上连续空格")
        m = UNIT.search(t)
        if m and not is_ref:
            add(p, "数字与单位间缺空格", f"{m.group(0)} 建议改为 {m.group(1)} {m.group(2)}")
    if abbr and full:
        few = min((abbr, full), key=len)
        add(few[0], "Fig./Figure 混用", f"Fig. 在 {len(abbr)} 段、Figure 在 {len(full)} 段，按期刊要求统一")
    counts = {}
    for x in out:
        counts[x["rule"]] = counts.get(x["rule"], 0) + 1
    return {"issue_count": len(out), "by_rule": counts, "issues": out[:300],
            "note": "只报告不改字。上标数字引用、作者-年份引用不核对；自动交叉引用按显示的文字核对。"}
