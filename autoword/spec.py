"""格式规范（预设）的读取与单位换算。

预设是 YAML：页面 page、页码 page_number、各角色格式 roles、分步 steps。
角色（role）是语义标签，如 title / heading1 / body，见 ROLES。
"""
from __future__ import annotations

import os
import re

import yaml

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PRESET_DIR = os.path.join(HERE, "presets")

# 语义角色：名称 -> 说明（给 AI 看，识别时只能用这些名字）
ROLES = {
    "cover": "封面、扉页、声明页等不动的内容",
    "org_mark": "发文机关标志（红头，如“××市人民政府文件”）",
    "title": "文档大标题 / 论文题目",
    "subtitle": "副标题",
    "author": "作者署名行（英文论文题目下面）",
    "affiliation": "作者单位、地址",
    "correspondence": "通讯作者、邮箱、共同一作说明",
    "doc_number": "发文字号（如 ×政发〔2026〕1号）",
    "recipient": "主送机关（顶格、以冒号结尾）",
    "abstract_heading": "“摘要”“Abstract”字样标题",
    "abstract_body": "摘要正文",
    "keywords": "关键词行",
    "toc_heading": "“目录”字样",
    "chapter": "章级标题（第一章 / 第1章 / 前言 / 结论 等，论文的一级）",
    "heading1": "一级标题（公文“一、”；论文“1.1”所在层级之上一层）",
    "heading2": "二级标题（公文“（一）”；论文“1.1”）",
    "heading3": "三级标题（公文“1.”；论文“1.1.1”）",
    "heading4": "四级标题（公文“（1）”）",
    "body": "正文段落",
    "body_lead": "以短标题开头、与正文连排的段落（如“1.加强领导。要……”）",
    "list_item": "列表项 / 依据清单（按正文排）",
    "figure_caption": "图题（图1 ××）",
    "table_caption": "表题（表1 ××）",
    "figure": "图片（只含图片的段落）",
    "equation": "公式",
    "note": "注释、资料来源",
    "references_heading": "“参考文献”字样",
    "reference_item": "参考文献条目",
    "acknowledgement_heading": "“致谢”“后记”字样",
    "appendix_heading": "“附录”字样",
    "backmatter_heading": "英文论文文末小节标题（Data availability、Funding、CRediT 作者贡献、Declaration of competing interest 等）",
    "attachment_note": "附件说明（附件：1.××）",
    "signature": "发文机关署名 / 落款单位",
    "date": "成文日期 / 落款日期",
    "cc": "抄送、印发机关与印发日期（版记）",
    "table_text": "表格内文字",
    "blank": "空段",
    "skip": "不处理",
}

# 预设里没写的角色，按这里找替代
FALLBACK = {
    "subtitle": "title",
    "chapter": "heading1",
    "heading4": "heading3",
    "body_lead": "body",
    "list_item": "body",
    "abstract_body": "body",
    "keywords": "body",
    "note": "body",
    "reference_item": "body",
    "attachment_note": "body",
    "signature": "body",
    "date": "body",
    "doc_number": "body",
    "recipient": "body",
    "references_heading": "chapter",
    "acknowledgement_heading": "chapter",
    "appendix_heading": "chapter",
    "abstract_heading": "chapter",
    "toc_heading": "chapter",
    "table_caption": "figure_caption",
    "author": "body",
    "affiliation": "author",
    "correspondence": "affiliation",
    "backmatter_heading": "references_heading",
}
NO_TOUCH = {"cover", "blank", "skip", "equation", "table_text"}
# 图片段的默认格式；预设里 figure 只写不同的项，写 figure: false 就不动图片
FIGURE = {"align": "center", "first_line_chars": 0, "left_chars": 0, "right_chars": 0, "line_spacing": 1.0,
          "space_before": 6, "space_after": 6, "keep_with_next": True, "snap_to_grid": False}

# 中文字号 -> 磅
ZIHAO = {
    "初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18,
    "三号": 16, "小三": 15, "四号": 14, "小四": 12, "五号": 10.5, "小五": 9,
    "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5,
}
PAPER = {"A4": (210, 297), "A3": (297, 420), "B5": (176, 250), "16K": (184, 260), "LETTER": (215.9, 279.4)}


def size_pt(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s in ZIHAO:
        return float(ZIHAO[s])
    m = re.match(r"^([\d.]+)\s*(pt|磅)?$", s)
    if m:
        return float(m.group(1))
    raise ValueError(f"看不懂的字号：{v}")


def line_spacing(v):
    """返回 (规则, 值)：('multiple', 1.5) / ('exact', 28) / ('at_least', 20)。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return ("multiple", float(v))
    s = str(v).strip().replace(" ", "")
    m = re.match(r"^(固定值?|exact)?([\d.]+)(pt|磅)$", s)
    if m:
        return ("exact", float(m.group(2)))
    m = re.match(r"^(最小值?|至少|at_least|atleast)([\d.]+)(pt|磅)?$", s)
    if m:
        return ("at_least", float(m.group(2)))
    m = re.match(r"^([\d.]+)(倍|x)?$", s)
    if m:
        return ("multiple", float(m.group(1)))
    if s in ("单倍", "single"):
        return ("multiple", 1.0)
    raise ValueError(f"看不懂的行距：{v}")


def spacing(v):
    """段前段后：返回 ('pt', 6) 或 ('line', 0.5)。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return ("pt", float(v))
    s = str(v).strip().replace(" ", "")
    m = re.match(r"^([\d.]+)(pt|磅)?$", s)
    if m:
        return ("pt", float(m.group(1)))
    m = re.match(r"^([\d.]+)(行|line|lines)$", s)
    if m:
        return ("line", float(m.group(1)))
    raise ValueError(f"看不懂的段前段后：{v}")


def list_presets():
    out = []
    for f in sorted(os.listdir(PRESET_DIR)):
        if f.endswith((".yaml", ".yml")):
            with open(os.path.join(PRESET_DIR, f), encoding="utf-8") as fh:
                d = yaml.safe_load(fh) or {}
            out.append({"id": os.path.splitext(f)[0], "name": d.get("name", ""),
                        "description": d.get("description", "")})
    return out


def _merge(base, over):
    """逐层合并：over 里写了的覆盖 base，没写的沿用。"""
    out = dict(base)
    for k, v in over.items():
        out[k] = _merge(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out


def _read_preset(name_or_path, near=None, seen=()):
    """读 YAML；写了 extends: <预设名或路径> 时，以那份为底稿，只覆盖本文件写了的项。"""
    p = name_or_path
    if near and not os.path.isabs(p) and os.path.isfile(os.path.join(near, p)):
        p = os.path.join(near, p)
    if not os.path.isfile(p):
        p = os.path.join(PRESET_DIR, name_or_path + ("" if name_or_path.endswith((".yaml", ".yml")) else ".yaml"))
    if not os.path.exists(p):
        raise FileNotFoundError(f"找不到预设：{name_or_path}（可用：{[x['id'] for x in list_presets()]}）")
    p = os.path.abspath(p)
    if p in seen:
        raise ValueError(f"预设 extends 成环：{p}")
    with open(p, encoding="utf-8-sig") as fh:
        d = yaml.safe_load(fh) or {}
    parent = d.pop("extends", None)
    if parent:
        base, _ = _read_preset(parent, os.path.dirname(p), seen + (p,))
        d = _merge(base, d)
    return d, p


def load_preset(name_or_path: str) -> dict:
    d, p = _read_preset(name_or_path)
    d.setdefault("roles", {})
    d["_path"] = p
    # 展开 inherit
    roles = d["roles"]

    def resolve(name, seen=()):
        r = dict(roles.get(name) or {})
        parent = r.pop("inherit", None)
        if parent:
            if parent in seen:
                raise ValueError(f"预设里 inherit 成环：{name}")
            base = resolve(parent, seen + (name,))
            base.update(r)
            r = base
        return r

    no_figure = roles.get("figure") is False
    d["roles"] = {k: resolve(k) for k in roles if not (k == "figure" and no_figure)}
    if not no_figure:
        d["roles"]["figure"] = {**FIGURE, **d["roles"].get("figure", {})}
        steps = d.get("steps") or []
        if steps and not any("figure" in st.get("roles", []) for st in steps):  # 旧预设没写图片：跟图题一起排
            st = next((st for r in ("figure_caption", "body") for st in steps if r in st.get("roles", [])), None)
            if st:
                st["roles"] = ["figure", *st["roles"]]
    tb = d.get("table")
    if tb:
        for part in ("cell", "header"):
            if tb.get(part) and "size" in tb[part]:
                tb[part]["size"] = size_pt(tb[part]["size"])
        if tb.get("style", "keep") not in ("three_line", "grid", "keep"):
            raise ValueError("table.style 只能是 three_line / grid / keep")
    for k, v in d["roles"].items():
        if k not in ROLES:
            raise ValueError(f"预设 {p} 里有未知角色：{k}")
        if "size" in v:
            v["size"] = size_pt(v["size"])
        if "lead" in v and v["lead"] and "size" in v["lead"]:
            v["lead"]["size"] = size_pt(v["lead"]["size"])
    return d


def role_format(preset: dict, role: str):
    """角色的格式；没写就沿 FALLBACK 找；不处理的返回 None。"""
    if role in NO_TOUCH:
        return None
    seen = set()
    r = role
    while r and r not in seen:
        if r in preset["roles"]:
            return preset["roles"][r]
        seen.add(r)
        r = FALLBACK.get(r)
    return None


def default_steps(preset: dict):
    if preset.get("steps"):
        return preset["steps"]
    return [
        {"name": "页面设置", "page": True},
        {"name": "正文", "roles": ["body", "body_lead", "list_item", "abstract_body", "keywords", "note",
                                 "author", "affiliation", "correspondence"]},
        {"name": "各级标题", "roles": ["chapter", "heading1", "heading2", "heading3", "heading4",
                                     "abstract_heading", "toc_heading", "references_heading",
                                     "acknowledgement_heading", "appendix_heading", "backmatter_heading"]},
        {"name": "表格", "table": True},
        {"name": "图片与图表题注", "roles": ["figure", "figure_caption", "table_caption"]},
        {"name": "参考文献", "roles": ["reference_item"]},
        {"name": "题目与落款", "roles": ["org_mark", "title", "subtitle", "doc_number", "recipient",
                                      "attachment_note", "signature", "date", "cc"]},
        {"name": "页码", "page_number": True},
    ]
