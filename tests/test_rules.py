"""不需要 Word 的规则测试：python tests/test_rules.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from autoword import spec as S  # noqa: E402
from autoword.apply import lead_end  # noqa: E402
from autoword.classify import classify, detect_scheme  # noqa: E402
from autoword.classify_en import caption_kind  # noqa: E402
from autoword.lint import _expand  # noqa: E402

for t, want in {
    "Figure 1. Study area": "figure", "Fig. 2 Study area": "figure", "Fig. S3. Extra": "figure", "Table 1": "table",
    "Table 2. Data | sources": "table", "Figure 1a. Panel": "figure", "Extended Data Fig. 1 | Map": "figure",
    "Figure 1 shows that the area grew.": None, "Table 2 lists the data.": None, "Figure 3a and b are maps": None,
    "Figures 1 and 2 show": None, "Tables were prepared": None, "Figure 4 (a) Regional map": "figure",
}.items():
    assert caption_kind(t) == want, (t, caption_kind(t))


def P(*rows):
    out = []
    for i, r in enumerate(rows, 1):
        t, kw = (r, {}) if isinstance(r, str) else r
        out.append({"i": i, "text": t[:120], "len": len(t.strip()), "start": i * 10, "end": i * 10 + 9, "in_table": False, "in_toc": False, **kw})
    return out


long = "This is an ordinary sentence of body text that goes on for a while and ends with a period. " * 3
ps = P("A study of something important", "A. Author, B. Author", "Example University, City, China", "Corresponding author: a@b.c",
       "Highlights", "Short point one", "Abstract", long, "Keywords", "one; two", "1 Introduction", long, "2. Methods", "2.1 Data", long,
       ("Statistical analysis", {"bold": True}), long, ("", {"image_only": True, "has_image": True, "len": 1}), "Fig. 1. A map of the area.",
       ("E=mc2 (1)", {"display_math": True}), "Results and Discussion", long, "Funding: This work was supported by X.", "Data availability", "On request.",
       "Acknowledgements", "Thanks.", "References", "Smith, J., 2020. A paper about things. Journal 1, 1–2.", "Figure captions", "Figure 1. A map.")
assert detect_scheme(ps) == "sci"
classify(ps)
want = """title author affiliation correspondence abstract_heading list_item abstract_heading abstract_body keywords keywords heading1 body heading1
heading2 body heading2 body figure figure_caption equation heading1 body body_lead backmatter_heading body acknowledgement_heading body
references_heading reference_item backmatter_heading figure_caption""".split()
got = [p["role"] for p in ps]
assert got == want, [(p["text"][:30], g, w) for p, g, w in zip(ps, got, want) if g != w]

cap = {"lead_at": "caption"}
assert "Figure 1. A map"[:lead_end("Figure 1. A map", cap)] == "Figure 1."
assert "Table 2 Data"[:lead_end("Table 2 Data", cap)].strip() == "Table 2"
assert lead_end("We studied: a", {"lead_at": "abstract"}) is None
assert _expand("1,3–5") == [1, 3, 4, 5]
for x in S.list_presets():
    d = S.load_preset(x["id"])
    assert d["roles"]["body"] and S.default_steps(d), x
a = S.load_preset("apa7")
assert a["page"]["line_numbers"] is False and a["roles"]["heading3"]["italic"] and a["table"]["style"] == "three_line"
print("ok")
