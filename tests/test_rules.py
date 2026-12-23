"""不需要 Word 的规则测试：python tests/test_rules.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from autoword import spec as S  # noqa: E402
from autoword.apply import lead_end  # noqa: E402
from autoword.classify import classify, detect_scheme  # noqa: E402
from autoword.classify_en import caption_kind  # noqa: E402
from autoword.lint import _expand  # noqa: E402
from autoword.order import build_steps, items  # noqa: E402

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
assert "/ Figure 3. Same"[:lead_end("/ Figure 3. Same", cap)] == "/ Figure 3."
one = P("Title of the paper", "Abstract", long, "1 Introduction", long, ("/ Figure 3. Same paragraph", {"has_image": True}))
classify(one, "sci")
assert one[-1]["role"] == "figure_caption", one[-1]
assert lead_end("We studied: a", {"lead_at": "abstract"}) is None
assert _expand("1,3–5") == [1, 3, 4, 5]
for x in S.list_presets():
    d = S.load_preset(x["id"])
    assert d["roles"]["body"] and S.default_steps(d), x
    fs = [st for st in S.default_steps(d) if "figure" in st.get("roles", [])]
    assert len(fs) == 1 and S.role_format(d, "figure")["keep_with_next"] is (x["id"] != "apa7"), x
a = S.load_preset("apa7")
assert a["page"]["line_numbers"] is False and a["roles"]["heading3"]["italic"] and a["table"]["style"] == "three_line"

# 顺序：从题目往下，页面页码在最后；不漏段、不重复
for p in ps:
    p["start"], p["end"] = p["i"] * 10, p["i"] * 10 + 10
pr = S.load_preset("sci_manuscript")
tb = [{"t": 1, "role": "data", "start": 135}]
st = build_steps(ps, tb, pr)
names = [x["name"] for x in st]
assert names == ["题目、作者与单位", "摘要与关键词", "“1 Introduction”", "“2. Methods”", "“Results and Discussion”", "文末声明、致谢",
                 "参考文献", "文末声明", "全文西文标点字体", "最后统一页面、行号、页码"], names
flat = [p["i"] for x in st for p in x["ps"]]
kinds = [p["i"] for x in build_steps(ps, tb, pr, "kind") for p in x["ps"]]
assert flat == sorted(flat) and len(set(flat)) == len(flat) and sorted(kinds) == flat
assert [x["name"] for x in st if x["ts"]] == ["“2. Methods”"]
its = items(st[3])
assert its[0][1] == "heading1" and [a[0] for a in its].count("table") == 1
# 多鼠标：每个角色都有人管；正文两个轮流；文字小挪动时等着的鼠标不跟着动
from autoword import cursors as CU
assert all(r in CU.OWNER for r in S.ROLES if r not in S.NO_TOUCH and r not in ("cover", "blank", "skip")) , [r for r in S.ROLES if r not in CU.OWNER]
c = CU.Cursors.__new__(CU.Cursors)
c.at, sent = {}, []
c._send = lambda **m: sent.append(m)
c._go("标题", 1, [100, 100, 300, 30])
c._go("标题", 1, [96, 104, 310, 30])
assert "x" in sent[0] and "x" not in sent[1], sent
c._go("标题", 1, [100, 400, 300, 30])
assert "x" in sent[2] and 260 <= sent[2]["ms"] <= 900

# 连着排几个文件：自己刚打开的不挡署名，用户的文档照样挡；过期的不算
import os, tempfile, time
from types import SimpleNamespace as N
from autoword import apply as AP, state as ST
from scripts.connect import allow_long_calls
with tempfile.TemporaryDirectory() as tmp:
    old_env, old_file, old_docs = os.environ.get("LOCALAPPDATA"), ST.SETTINGS, AP.open_documents
    os.environ["LOCALAPPDATA"], ST.SETTINGS = tmp, os.path.join(tmp, "s.json")
    try:
        assert ST.settings()["cursors"] is False and ST.settings(cursors=True)["cursors"] and ST.settings()["cursors"]
        assert ST.settings(cursors=False)["cursors"] is False
        ST.remember("D:\\a\\One.docx")
        one, two, mine = N(FullName="D:\\A\\one.docx"), N(FullName="D:\\a\\two.docx"), N(FullName="D:\\我的稿子.docx")
        AP.open_documents = lambda: [(0, 0, one), (0, 0, two)]
        assert AP.only_document(two)
        AP.open_documents = lambda: [(0, 0, one), (0, 0, two), (0, 0, mine)]
        assert not AP.only_document(two)
        t, ST.time = ST.time, N(time=lambda: time.time() + ST.RECENT + 1)
        assert not ST.own_docs()
        ST.time = t
        # Codex 配置：只加自己那一段，重复运行不重复加
        f = os.path.join(tmp, "c.toml")
        open(f, "w", encoding="utf-8").write('a = 1\n[mcp_servers.x]\ncommand = "x"\n\n[mcp_servers.automatic-word]\ncommand = "p"\n\n[z]\nb = 2\n')
        allow_long_calls(f), allow_long_calls(f)
        import tomllib
        c = tomllib.load(open(f, "rb"))
        assert c == {"a": 1, "z": {"b": 2}, "mcp_servers": {"x": {"command": "x"}, "automatic-word": {"command": "p", "tool_timeout_sec": 900}}}, c
    finally:
        os.environ["LOCALAPPDATA"], ST.SETTINGS, AP.open_documents = old_env, old_file, old_docs
g = S.load_preset("gbt9704_gongwen")
assert all(S.role_format(g, h)["keep_with_next"] for h in ("heading1", "heading2", "heading3", "heading4"))
# 两行表头：首列往下合并了一行
from autoword.extract import merged_header as mh
assert mh([(1, 1, "a"), (1, 2, "b"), (1, 3, "c"), (2, 2, "d"), (2, 3, "e"), (3, 1, "f")]) == 2
assert mh([(1, 1, "a"), (2, 1, "b"), (2, 2, "c"), (3, 1, "d")]) == 1          # 首行整行合并，猜不出，按 1 行
assert mh([(1, 1, "a"), (2, 2, "b"), (3, 2, "c"), (4, 1, "d")]) == 3
# Word 2016：先清格式再套样式；不对整张表 Reset；修订删除的段不比文字
assert AP.same_text({"fp": "a", "deleted": True}, {"fp": ""}) and AP.same_text({"fp": "a"}, {"fp": "a"})
assert not AP.same_text({"fp": "a"}, {"fp": ""}) and not AP.same_text({"fp": "a", "deleted": True}, None)
calls = []


class Rec:
    def __init__(self, path=""):
        self.__dict__["path"] = path

    def __getattr__(self, name):
        return Rec(f"{self.path}.{name}")

    def __setattr__(self, name, value):
        calls.append(f"{self.path}.{name}")

    def __call__(self, *a):
        calls.append(f"{self.path}()")
        return Rec(self.path)


pr = S.load_preset("thesis_undergrad")
ready = {AP.style_name(pr, r): 1 for r in ("body", "table_text")}
AP.apply_role(None, Rec(), "body", S.role_format(pr, "body"), pr, AP.Log(), "style", ready)
assert calls.index(".ParagraphFormat.Reset()") < calls.index(".Style"), calls
calls.clear()
AP.format_table(None, Rec(), {"t": 1, "header_rows": 0}, {"cell": pr["table"]["cell"]}, AP.Log(), pr, "style", ready)
assert ".Range.Style" in calls and ".Range.ParagraphFormat.Alignment" in calls and not [c for c in calls if "Reset" in c], calls
print("ok")
