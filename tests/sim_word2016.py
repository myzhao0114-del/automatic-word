"""在新版 Word 上模拟 Word 2016 的几处不同，跑样例论文：python tests/sim_word2016.py [代码所在目录]

用户反馈的 Word 2016 表现（开着修订时）：
1. 段落 Range 上 ParagraphFormat.Reset() 会把段落样式清回“正文”；
2. 对整张表的 Range 调 Reset 会把表格拆碎；
3. 给 Range.FormattedText 赋值后，这个 Range 不会跟着变长；
4. 被修订删除的段读出来是空文字。
会开一个独立的 Word 窗口，只动 tests/work 里的副本。"""
import json
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.dirname(HERE)
sys.path.insert(0, CODE)
from win32com.client import dynamic  # noqa: E402

from autoword import api, apply as AP, office  # noqa: E402
from autoword.extract import fingerprint  # noqa: E402

CD, split, gone = dynamic.CDispatch, [], []
_get, _set, _extract, _move = CD.__getattr__, CD.__setattr__, AP.extract, AP.move_caption


def fake_get(self, name):
    owner = self.__dict__.get("_sim_owner")
    if name == "Reset" and owner is not None:
        def reset():
            if _get(_get(owner, "Tables"), "Count") and _get(_get(owner, "Cells"), "Count") > 1:
                split.append((_get(owner, "Start"), _get(owner, "End")))
                return
            _get(self, "Reset")()
            _set(owner, "Style", -1)
        return reset
    v = _get(self, name)
    if name == "ParagraphFormat" and isinstance(v, CD):
        try:
            _get(self, "Paragraphs")          # 是 Range，不是 Style
            v.__dict__["_sim_owner"] = self
        except Exception:
            pass
    return v


def fake_set(self, name, value):
    if name != "FormattedText":
        return _set(self, name, value)
    start = _get(self, "Start")
    _set(self, name, value)
    _get(self, "SetRange")(start, start)


def fake_extract(doc, *a, **k):
    out = _extract(doc, *a, **k)
    for fp in gone:                           # 表题从下方挪到上方：靠后的那一份是被删除的原段
        old = [p for p in out if p["fp"] == fp]
        if len(old) > 1:
            old[-1].update(text="", fp=fingerprint(""))
    return out


def fake_move(doc, tbl, t, want):
    fp = fingerprint(doc.Paragraphs(t["caption_i"]).Range.Text.rstrip("\r"))
    r = _move(doc, tbl, t, want)
    if r[0] is not None:
        gone.append(fp)
    return r


def main():
    CD.__getattr__, CD.__setattr__, AP.extract, AP.move_caption = fake_get, fake_set, fake_extract, fake_move
    work = os.path.join(HERE, "work")
    os.makedirs(work, exist_ok=True)
    path = os.path.join(work, f"sim2016_{os.getpid()}.docx")
    shutil.copy(os.path.join(HERE, "samples", "样例_论文_格式凌乱.docx"), path)
    api.open_doc(path)
    app, _, doc = office.get_document(path)
    try:
        f = api.extract(None, path)["file"]
        try:
            r = api.apply(f, "thesis_undergrad", cursors=False)
            print("apply", r.get("error") or f"{len(r['steps'])} 步", "警告", r.get("warnings"))
        except Exception as e:
            r = {"error": repr(e)}
            print("apply 崩溃", e)
        c, q = api.check(f, "thesis_undergrad"), api.lint(f)
        print("check", c.get("error") or json.dumps({k: c[k] for k in ("checked", "ok", "table_issues", "page_issues")}, ensure_ascii=False))
        for x in (c.get("issues") or [])[:4]:
            print("   ", x["role"], x["problems"])
        print("lint", q.get("error") or f"{len(q['issues'])} 条")
        print("被拆碎的表", len(split))
        ok = not (r.get("error") or r.get("warnings") or c.get("error") or q.get("error") or split) and c["checked"] == c["ok"] \
            and not c["table_issues"] and not c["page_issues"]
        print("通过" if ok else "没通过")
        return ok
    finally:
        doc.Close(0)
        if app.Documents.Count == 0:
            app.Quit(0)
        os.remove(path)


if __name__ == "__main__":
    sys.exit(0 if main() else 1)
