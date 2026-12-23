"""对外的全部操作。命令行（cli.py）和 MCP 服务（mcp_server.py）都调这里，返回可 JSON 化的 dict。"""
from __future__ import annotations

import hashlib
import json
import os
import re
import tempfile
from collections import Counter

from . import office
from . import spec as S
from . import state
from .order import build_steps, new_roles
from .apply import AUTHOR, annotate as _annotate, clear_comments, run_steps, verify_unchanged, verify_tables, describe
from .check import check as _check
from .classify import classify, classify_tables
from .extract import extract as _extract, extract_tables
from .office import set_markup


def _load(paras_file):
    with open(paras_file, encoding="utf-8") as fh:
        return json.load(fh)


def _save(data, paras_file):
    os.makedirs(os.path.dirname(os.path.abspath(paras_file)), exist_ok=True)
    with open(paras_file, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)


def default_paras(d):
    """不指定识别文件位置时，放到本机临时数据目录（按文档路径区分，不写进用户的文件夹）。"""
    base = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "AutomaticWord", "paras")
    stem = re.sub(r"[^\w\-]+", "_", os.path.splitext(d.Name)[0])[:40]
    return os.path.join(base, f"{stem}_{hashlib.md5(d.FullName.lower().encode('utf-8')).hexdigest()[:8]}.json")


def _doc_for(data=None, doc=None, app="auto"):
    name = doc or (data or {}).get("path") or (data or {}).get("doc")
    return office.get_document(name, app)


def detect():
    return {"apps": office.detect()}


def presets():
    return {"presets": S.list_presets(), "preset_dir": S.PRESET_DIR}


def spec_template():
    return {
        "roles": S.ROLES,
        "fallback": S.FALLBACK,
        "zihao_pt": S.ZIHAO,
        "how_to": (
            "把学校/单位的格式规范逐条对应到 roles 下的角色，写成 YAML 存到 preset_dir（或任意路径）。"
            "每个角色可写：font_cn（可为候选列表）、font_en、size（三号/小四 或 磅值）、bold、italic、color、"
            "align（left/center/right/justify/distribute）、first_line_chars、left_chars、right_chars、"
            "first_line_mm、left_mm、hanging_mm（悬挂缩进，毫米，英文稿用）、"
            "line_spacing（1.5 表示倍数，'28pt' 表示固定值，'at_least 20pt'）、space_before/space_after（'0.5行' 或磅值）、"
            "outline_level（1–9 或 body）、keep_with_next、page_break_before、style（heading1 等内置样式）、short_align（题注只有一行时的对齐）、"
            "inherit（继承另一角色再覆盖）、lead（连排段开头小句的格式）、lead_at（caption=题注编号“Figure 1.”）、lead_from_heading。"
            "顶层可写 extends: <预设名>，以它为底稿，只写不同的项（期刊、学校小改最省事）。"
            "figure（图片段）默认居中、去缩进、单倍行距、与下段同页、超出版心等比缩小，只写要改的项，可写 width_mm 统一图宽；写 figure: false 就不动图片。"
            "page：paper、margin_*_mm、gutter_mm、header_mm、footer_mm、grid{lines_per_page,chars_per_line}、line_numbers{restart:continuous/page/section, every:1}（或 false）。"
            "page_number：format（如 '— {PAGE} —'）、font_cn、size、position（center/right/left/outside）、location（footer/header）。"
            "table：keep_together（默认 true：15 行以内的表不拆到两页）、style（three_line 三线表 / grid 全框线 / keep 不动）、top_pt、bottom_pt、header_line_pt、grid_pt、"
            "align（表格在版心的对齐）、width（window 撑满 / content 按内容 / keep）、vertical_align、repeat_header、"
            "caption_position（above/below）、move_caption（表题放错一侧时自动挪，默认 true）、cell（表内文字格式，键同角色）、header（表头行额外格式）。"
            "steps：[{name, roles:[...]} 或 {name, page:true} 或 {name, page_number:true} 或 {name, table:true} 或 {name, western_punct:true}]，不写则用默认清单。steps 决定排哪些角色；执行时默认按文档从上到下一节一节排，预设里写 order: kind 才照这里的类别顺序排。"
            "规范里没写的项不要编，留空即不改。"
        ),
        "example_preset": os.path.join(S.PRESET_DIR, "thesis_undergrad.yaml"),
    }


def open_doc(path, app="auto", same_window=False):
    a, kind, d = office.open_document(path, app, same_window)
    state.remember(d.FullName)
    return {"app": kind, "doc": d.Name, "path": d.FullName, "paragraphs": d.Paragraphs.Count}


def extract(out=None, doc=None, app="auto", scheme=None):
    """读出各段特征并做规则预识别，写到 out（JSON），返回摘要和需要 AI 复核的段。"""
    a, kind, d = _doc_for(doc=doc, app=app)
    office.wait_ready(a)
    paras = _extract(d)
    sch = classify(paras, scheme)
    tables = classify_tables(extract_tables(d, paras), paras)
    data = {"doc": d.Name, "path": d.FullName, "app": kind, "scheme": sch, "paras": paras, "tables": tables}
    out = out or default_paras(d)
    _save(data, out)
    return summary(out)


def summary(paras_file, show="review"):
    """show: review=只列需要复核的段（非正文或把握度不高），all=全部。"""
    data = _load(paras_file)
    paras = data["paras"]
    cnt = Counter(p["role"] for p in paras)
    rows = []
    for p in paras:
        if show == "all" or (p["role"] not in ("blank", "table_text", "skip") and (p["role"] != "body" or p["conf"] != "low" or p["len"] <= 30)):
            rows.append(f'{p["i"]}\t{p["role"]}\t{p["conf"]}\t{p["text"][:50]}')
    tabs = data.get("tables") or []
    trows = [f'表{t["t"]}\t{t["role"]}\t{t["rows"]}行×{t["cols"]}列{"，有合并格" if t.get("merged") else ""}\t'
             f'表头{t.get("header_rows", 1)}行\t表题：{("段" + str(t["caption_i"]) + ("（在表上方）" if t["caption_pos"] == "above" else "（在表下方）")) if t.get("caption_i") else "无"}'
             f'\t首格：{t["first_text"]}\t{t.get("why", "")}{("；前三行：" + t["head"]) if t.get("head") else ""}' for t in tabs]
    out = {"file": os.path.abspath(paras_file), "doc": data["doc"], "scheme": data["scheme"],
           "suggested_preset": {"sci": "sci_manuscript", "thesis": "thesis_undergrad", "gongwen": "gbt9704_gongwen"}.get(data["scheme"]),
           "paragraphs": len(paras), "tables": len(tabs), "role_counts": dict(cnt),
           "review_rows": "段号\t角色\t把握\t文字\n" + "\n".join(rows)
                          + ("\n\n表号\t角色\t规模\t表头\t表题\t首格\t依据\n" + "\n".join(trows) if trows else ""),
           "hint": "逐行核对角色；要改就用 set-roles，例如 {\"12\":\"heading2\",\"30-35\":\"reference_item\"}。"
                   "可用角色见 spec-template。表格用 set-tables 改，如 {\"1\":\"skip\",\"2\":{\"header_rows\":2}}。"}
    return out


def set_tables(paras_file, mapping):
    """mapping: {"1": "skip", "2": "data", "3": {"header_rows": 2, "role": "data"}}。"""
    if isinstance(mapping, str):
        mapping = json.loads(mapping)
    data = _load(paras_file)
    by_t = {t["t"]: t for t in data.get("tables") or []}
    changed = []
    for key, v in mapping.items():
        t = by_t.get(int(str(key).lstrip("Tt表")))
        if t is None:
            raise ValueError(f"没有表 {key}（共 {len(by_t)} 张）")
        if isinstance(v, str):
            v = {"role": v}
        if v.get("role") and v["role"] not in ("data", "skip"):
            raise ValueError("表格角色只能是 data 或 skip")
        if "header_rows" in v:
            v["header_rows"] = int(v["header_rows"])
        t.update(v, why="AI/人工指定")
        changed.append(t["t"])
    _save(data, paras_file)
    return {"changed": changed}


def set_roles(paras_file, mapping):
    """mapping: {"12": "heading2", "30-35": "reference_item"}；也可传 JSON 字符串。"""
    if isinstance(mapping, str):
        mapping = json.loads(mapping)
    data = _load(paras_file)
    by_i = {p["i"]: p for p in data["paras"]}
    changed = []
    for key, role in mapping.items():
        if role not in S.ROLES:
            raise ValueError(f"未知角色 {role}；可用：{list(S.ROLES)}")
        m = re.match(r"^(\d+)\s*[-~]\s*(\d+)$", str(key))
        idx = range(int(m.group(1)), int(m.group(2)) + 1) if m else [int(key)]
        for i in idx:
            if i in by_i and by_i[i]["role"] != role:
                by_i[i].update(role=role, conf="ai", why="AI/人工指定")
                changed.append(i)
    _save(data, paras_file)
    return {"changed": len(changed), "paragraphs": changed[:200]}


def annotate(paras_file, app="auto"):
    data = _load(paras_file)
    a, kind, d = _doc_for(data, app=app)
    bad = verify_unchanged(d, data["paras"])
    if bad:
        return {"error": f"文档内容已变（段 {bad[:10]}…），请重新 extract"}
    return _annotate(a, d, data["paras"], AUTHOR)


def clear_annotations(paras_file=None, doc=None, app="auto"):
    data = _load(paras_file) if paras_file else None
    a, kind, d = _doc_for(data, doc=doc, app=app)
    return {"deleted": clear_comments(d)}


def plan(paras_file, preset, order=None):
    """分步计划。order: document（默认，从题目往下一节一节排）/ kind（按预设写的类别排）。"""
    data = _load(paras_file)
    pr = S.load_preset(preset)
    cnt = Counter(p["role"] for p in data["paras"])
    steps = []
    built = build_steps(data["paras"], data.get("tables"), pr, order)
    fresh = new_roles(built)
    for k, st in enumerate(built, 1):
        c = Counter(p["role"] for p in st["ps"])
        what = [f"{r}×{n} → " + (describe(S.role_format(pr, r)) if r in fresh[k - 1] else "同前") for r, n in c.items()]
        nt = sum(1 for t in st["ts"] if t["role"] == "data")
        if nt:
            what.append(f"表格：{nt} 张数据表 → " + json.dumps(pr.get("table", {}), ensure_ascii=False))
        if st.get("western_punct"):
            what.append("弯引号、破折号、±、希腊字母等按中文字体显示的，换成西文字体（文字不变，不进修订）")
        if st.get("page"):
            what.append("页面设置：" + json.dumps(pr.get("page", {}), ensure_ascii=False))
        if st.get("page_number"):
            what.append("页码：" + json.dumps(pr.get("page_number", {}), ensure_ascii=False))
        steps.append({"step": k, "name": st["name"], "what": "；".join(what) or "（本文档没有这类段落）"})
    untouched = {r: c for r, c in cnt.items() if not S.role_format(pr, r)}
    return {"preset": pr.get("name"), "steps": steps, "not_formatted_roles": untouched}


def apply(paras_file, preset, steps=None, delay=0.0, track=True, comments=True, app="auto", mode="style", order=None, cursors=None):
    """steps: None/'all' 全部；'2' 或 '2,3' 或 [2,3] 指定步骤。
    cursors: 排版时显示多个彩色鼠标的效果（只是看的，不改文档；会慢一些）。None=按 settings 里的设置。
    order: document=从题目往下一节一节排（默认）；kind=按预设写的类别排。步骤序号以同一 order 的 plan 为准。
    mode: style=每个角色建样式再套用（快、修订干净、目录导航可用）；direct=逐项直接设格式。"""
    data = _load(paras_file)
    pr = S.load_preset(preset)
    a, kind, d = _doc_for(data, app=app)
    state.remember(d.FullName)
    bad = verify_unchanged(d, data["paras"])
    if bad:
        return {"error": f"文档内容和识别时不一致（段 {bad[:10]}），请重新 extract 再识别"}
    tables = data.get("tables") or []
    badt = verify_tables(d, tables)
    if badt:
        return {"error": f"表格和识别时不一致（表 {badt}），请重新 extract 再识别"}
    if steps in (None, "", "all"):
        sel = None
    elif isinstance(steps, (list, tuple)):
        sel = [int(x) for x in steps]
    else:
        sel = [int(x) for x in str(steps).split(",") if x.strip()]
    def on_step(st):  # 挪了表题，段号变了：当步就写回识别文件，后面中断也能接着做
        if st.get("paras_changed"):
            _save(data, paras_file)

    res = run_steps(a, d, data["paras"], pr, sel, float(delay or 0), track, comments, mode=mode, tables=tables,
                    on_step=on_step, order=order, author=AUTHOR,
                    cursors=state.settings()["cursors"] if cursors is None else cursors)
    if any(st.get("paras_changed") for st in res["steps"]):  # 挪了表题，段号变了，写回识别文件
        res["paras_file_updated"] = "挪了表题或转换了浮动图片，段号有变动，已更新识别文件"
    res["preset"] = pr.get("name")
    res["doc"] = d.Name
    if len(build_steps(data["paras"], tables, pr, order)) not in {st["step"] for st in res["steps"]}:
        res["view"] = "格式修订和批注先收起了，做完最后一步会一起显示；中途停下就调用 check，它会显示出来。"
    res["tip"] = "在 Word/WPS 的“审阅”里可逐条接受/拒绝修订；每一步也可 Ctrl+Z 整步撤销。文档未保存，确认后自己保存或调用 save。"
    return res


def settings(cursors=None):
    """看或改本机偏好。cursors=True/False：以后排版默认显示/不显示多鼠标效果。"""
    return {"settings": state.settings(cursors=cursors), "file": state.SETTINGS}


def check(paras_file, preset, app="auto"):
    data = _load(paras_file)
    pr = S.load_preset(preset)
    a, kind, d = _doc_for(data, app=app)
    set_markup(d, balloons=True)  # 切到“所有标记”再读格式；分步排到一半就停的，也在这里把收起的修订和批注显示出来
    bad = verify_unchanged(d, data["paras"])  # 顺带把位置刷新成当前值
    tables = data.get("tables") or []
    bad += [f"表{t}" for t in verify_tables(d, tables)]
    if bad:
        return {"error": f"文档内容和识别时不一致（{bad[:10]}），请重新 extract"}
    res = _check(d, data["paras"], pr, tables=tables)
    return res


def lint(paras_file, comment=False, app="auto"):
    """内容体检（只报告）；comment=True 时把问题作为批注标在对应段落。"""
    from .apply import Log, add_comment, as_author, tracking
    from .lint import lint as _lint
    from .office import frozen, markup_view
    from contextlib import nullcontext
    data = _load(paras_file)
    a, kind, d = _doc_for(data, app=app)
    bad = verify_unchanged(d, data["paras"])
    if bad:
        return {"error": f"文档内容已变（段 {bad[:10]}），请重新 extract"}
    with frozen(a) if comment else nullcontext(), markup_view(d, fast=comment):
        res = _lint(d, data["paras"], data.get("scheme"))
        if comment:
            by_i = {p["i"]: p for p in data["paras"]}
            todo = {}
            for x in res["issues"]:
                if x["i"]:
                    todo.setdefault(x["i"], []).append(f"{x['rule']}：{x['problem']}")
            log = Log(a)
            with as_author(a, AUTHOR, d), tracking(d, False):
                for i in sorted(todo, reverse=True):  # 从后往前加，前面的位置不受影响
                    p = by_i[i]
                    add_comment(d, d.Range(p["start"], p["end"] - 1), f"【检查 段{i}】" + "；".join(todo[i]), log)
            res["comments"] = len(todo)
            res["warnings"] = log.warnings
    return res


def save(paras_file=None, doc=None, save_as=None, app="auto"):
    data = _load(paras_file) if paras_file else None
    a, kind, d = _doc_for(data, doc=doc, app=app)
    set_markup(d, balloons=True)
    if save_as:
        save_as = os.path.abspath(save_as)
        fmt = 16 if save_as.lower().endswith(".docx") else None  # wdFormatDocumentDefault
        d.SaveAs2(save_as, fmt) if fmt is not None else d.SaveAs2(save_as)
    else:
        d.Save()
    return {"saved": d.FullName}
