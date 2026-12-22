"""规则预识别：先用正则给每段一个候选角色和把握度，AI 再逐段确认、改正。

规则来自公文（GB/T 9704）与中文学位论文的常见体例，参考了
shuzhao1133/gbt9704-format（MIT）的标题/清单二分思路。
"""
from __future__ import annotations

import re

CN = "一二三四五六七八九十百零〇"
END_PUNCT = "。！？；;!?"

R = {
    "abstract_heading": re.compile(r"^(摘\s*要|abstract)$", re.I),
    "abstract_inline": re.compile(r"^(摘\s*要|abstract)\s*[:：]", re.I),
    "keywords": re.compile(r"^(关\s*键\s*[词字]|key\s*words?)\s*[:：]", re.I),
    "toc_heading": re.compile(r"^目\s*录$"),
    "references_heading": re.compile(r"^(参\s*考\s*文\s*献|references|bibliography)$", re.I),
    "ack": re.compile(r"^(致\s*谢|谢\s*辞|后\s*记|acknowledge?ments?)$", re.I),
    "appendix": re.compile(r"^附\s*录(\s*[A-Z\d一二三四五六七八九十]+)?(\s|$|[:：])"),
    "chapter": re.compile(rf"^第\s*[{CN}\d]+\s*[章篇编]|^第\s*[{CN}\d]+\s*部分"),
    "chapter_word": re.compile(r"^(前\s*言|引\s*言|绪\s*论|结\s*论|结\s*语|结束语|序\s*言|总\s*结|结论与展望|总结与展望)$"),
    "num3": re.compile(r"^\d+\.\d+\.\d+(?!\.\d)\s*[^\d\s.]"),
    "num2": re.compile(r"^\d+\.\d+(?![.\d])\s*[^\d\s.%倍]"),
    "num1_space": re.compile(r"^\d+\s+[^\d\s]"),
    "cn1": re.compile(rf"^[{CN}]+\s*[、，,.．]"),
    "cn2": re.compile(rf"^[（(][{CN}]+[）)]"),
    "ar3": re.compile(r"^\d+\s*[.．、](?!\d)"),
    "ar4": re.compile(r"^[（(]\d+[）)]"),
    "fig": re.compile(r"^(图|figure|fig\.)\s*[\d一二三四五六七八九十]+([.\-－–]\d+)?", re.I),
    "tab": re.compile(r"^(表|table)\s*[\d一二三四五六七八九十]+([.\-－–]\d+)?", re.I),
    "ref_item": re.compile(r"^\s*[\[［]\d+[\]］]"),
    "doc_number": re.compile(r"〔\s*\d{4}\s*〕\s*\d+\s*号$|\[\d{4}\]\s*\d+\s*号$"),
    "attach": re.compile(r"^附\s*件\s*\d*\s*[:：]"),
    "date": re.compile(rf"^(\d{{4}}|[{CN}]{{4}})\s*年\s*[\d{CN}]{{1,3}}\s*月\s*[\d{CN}]{{1,3}}\s*日$"),
    "org_mark": re.compile(r"^.{2,40}(文件|文件\s*（\S+）|简报|通报|纪要)$"),
    "cc": re.compile(r"^抄\s*送\s*[:：]|印\s*发$|^印发机关"),
}


def _short_heading(t: str, limit=40) -> bool:
    return len(t) <= limit and not t.endswith(tuple(END_PUNCT)) and "。" not in t


def _lead(t: str) -> bool:
    """“1.加强领导。要……”这种：开头一小句以句号收，后面还有正文。"""
    m = re.search(r"[。：:]", t)
    return bool(m) and m.start() <= 40 and len(t) > m.end() + 2


def _is_equation(p, t):
    return bool(p.get("display_math")) or bool(p.get("has_image") and re.match(r"^[(（]\s*[A-Z]?\d+([.\-]\d+)?\s*[)）]$", t))


def detect_scheme(paras) -> str:
    txt = [p["text"].strip() for p in paras if p["len"]]
    alltxt = "".join(txt)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", alltxt))
    latin = len(re.findall(r"[A-Za-z]", alltxt))
    if latin > 200 and cjk < latin * 0.05:
        return "sci"
    thesis = sum(1 for t in txt if R["chapter"].match(t) or R["abstract_heading"].match(t)
                 or R["references_heading"].match(t) or R["num2"].match(t))
    gongwen = sum(1 for t in txt if R["cn1"].match(t) or R["cn2"].match(t)
                  or R["doc_number"].search(t) or R["date"].match(t))
    return "thesis" if thesis > gongwen else "gongwen"


def classify(paras, scheme: str | None = None):
    """给 paras（extract 的输出）加 role、conf（high/mid/low）、why。返回 scheme。"""
    scheme = scheme or detect_scheme(paras)
    if scheme == "sci":
        from .classify_en import classify_sci
        classify_sci(paras)
        return scheme
    in_refs = False
    title_done = False
    heading_seen = False
    nonblank_seen = 0
    prev = None
    for p in paras:
        t = p["text"].strip().lstrip("/ ") if p.get("has_image") else p["text"].strip()  # 嵌入图片显示成“/”
        role, conf, why = "body", "low", "默认正文"
        if p.get("deleted"):
            role, conf, why = "skip", "high", "整段已被修订删除（未接受）"
        elif p.get("in_toc"):
            role, conf, why = "skip", "high", "自动目录内"
        elif p.get("in_table"):
            role, conf, why = "table_text", "high", "表格内"
        elif _is_equation(p, t):
            role, conf, why = "equation", "high", "独立公式"
        elif not t or p.get("image_only"):
            role, conf, why = ("figure", "high", "图片段") if p.get("has_image") else ("blank", "high", "空段")
        elif R["abstract_heading"].match(t):
            role, conf, why = "abstract_heading", "high", "摘要字样"
        elif R["abstract_inline"].match(t):
            role, conf, why = "abstract_body", "mid", "摘要连排"
        elif R["keywords"].match(t):
            role, conf, why = "keywords", "high", "关键词"
        elif R["toc_heading"].match(t):
            role, conf, why = "toc_heading", "high", "目录字样"
        elif R["references_heading"].match(t):
            role, conf, why = "references_heading", "high", "参考文献字样"
            in_refs = True
        elif R["ack"].match(t):
            role, conf, why = "acknowledgement_heading", "high", "致谢字样"
            in_refs = False
        elif R["appendix"].match(t) and len(t) <= 30:
            role, conf, why = "appendix_heading", "high", "附录字样"
            in_refs = False
        elif in_refs and (R["ref_item"].match(t) or len(t) > 10):
            role, conf, why = "reference_item", "high" if R["ref_item"].match(t) else "mid", "参考文献区"
        elif (R["chapter"].match(t) or R["chapter_word"].match(t)) and _short_heading(t):
            role, conf, why = "chapter", "high", "章级"
        elif R["fig"].match(t) and len(t) <= 60:
            role, conf, why = "figure_caption", "high", "图题"
        elif R["tab"].match(t) and len(t) <= 60:
            role, conf, why = "table_caption", "high", "表题"
        elif nonblank_seen == 0 and scheme == "gongwen" and R["org_mark"].match(t):
            role, conf, why = "org_mark", "mid", "首段“××文件”"
        elif prev is not None and prev["role"] == "attachment_note" and R["ar3"].match(t) and len(t) <= 60:
            role, conf, why = "attachment_note", "high", "附件说明续行"
        elif R["doc_number"].search(t) and len(t) <= 30:
            role, conf, why = "doc_number", "high", "发文字号"
        elif R["attach"].match(t):
            role, conf, why = "attachment_note", "high", "附件说明"
        elif R["date"].match(t):
            role, conf, why = "date", "high", "成文日期"
        elif R["cc"].search(t) and len(t) <= 60:
            role, conf, why = "cc", "mid", "版记"
        elif R["num3"].match(t):
            role, conf, why = ("heading3", "high", "1.1.1 编号") if _short_heading(t) else ("body_lead", "mid", "1.1.1 连排")
        elif R["num2"].match(t):
            role, conf, why = ("heading2", "high", "1.1 编号") if _short_heading(t) else ("body_lead", "mid", "1.1 连排")
        elif R["cn2"].match(t):
            role, conf, why = ("heading2", "high", "（一）") if _short_heading(t, 50) else ("body_lead", "mid", "（一）连排")
        elif R["cn1"].match(t):
            role, conf, why = ("heading1", "high", "一、") if _short_heading(t, 50) else ("body_lead", "mid", "一、连排")
        elif R["ar4"].match(t):
            if _short_heading(t, 30):
                role, conf, why = "heading4", "mid", "（1）"
            else:
                role, conf, why = ("body_lead", "mid", "（1）连排") if _lead(t) else ("list_item", "mid", "（1）清单")
        elif R["ar3"].match(t):
            if "《" in t[:6]:
                role, conf, why = "list_item", "high", "依据清单"
            elif _short_heading(t, 30):
                role, conf, why = "heading3", "mid", "1. 短标题"
            else:
                role, conf, why = ("body_lead", "mid", "1. 连排") if _lead(t) else ("list_item", "mid", "1. 清单")
        elif scheme == "thesis" and R["num1_space"].match(t) and _short_heading(t, 30):
            role, conf, why = "chapter", "mid", "“1 绪论”式章标题"
        elif p.get("outline") in (1, 2, 3, 4) and _short_heading(t, 60):
            lv = p["outline"]
            role = ("chapter", "heading2", "heading3", "heading4")[lv - 1] if scheme == "thesis" else f"heading{lv}"
            conf, why = "mid", f"原文大纲级别 {lv}"
        elif not title_done and not heading_seen and nonblank_seen <= 3 and _short_heading(t, 60):
            role, conf, why = "title", "mid", "首个非空短段"
        elif scheme == "gongwen" and nonblank_seen <= 4 and t.endswith(("：", ":")) and len(t) <= 40:
            role, conf, why = "recipient", "mid", "前几段、冒号结尾"
        if role == "title":
            title_done = True
        if role.startswith("heading") or role in ("chapter", "abstract_heading", "recipient"):
            heading_seen = True
        if t and role not in ("skip", "table_text"):
            nonblank_seen += 1
            prev = p
        p["role"], p["conf"], p["why"] = role, conf, why

    # 署名：成文日期前紧挨的一个短段
    for k, p in enumerate(paras):
        if p["role"] == "date":
            j = k - 1
            while j >= 0 and paras[j]["role"] == "blank":
                j -= 1
            if j >= 0 and paras[j]["role"] == "body" and paras[j]["len"] <= 30:
                paras[j].update(role="signature", conf="mid", why="日期上一行")
    # 摘要标题到关键词之间的正文是摘要正文
    in_abs = False
    for p in paras:
        if p["role"] == "abstract_heading":
            in_abs = True
        elif p["role"] in ("keywords", "chapter", "toc_heading") or p["role"].startswith("heading"):
            in_abs = False
        elif in_abs and p["role"] == "body":
            p.update(role="abstract_body", conf="mid", why="摘要标题之后")
    # 论文：一级用“chapter”，往下各降一级的数字编号已在上面处理；公文：无 chapter 时保持
    return scheme


def classify_tables(tables, paras):
    """给每张表定角色：data（数据表，按预设排）或 skip（封面信息栏等布局表）；找表题并判断在表上还是表下。"""
    by_i = {p["i"]: p for p in paras}
    first_struct = next((p["start"] for p in paras if p["role"] in (
        "title", "chapter", "heading1", "abstract_heading", "abstract_body", "recipient", "doc_number")), None)

    def near(i, step):
        while i is not None and i in by_i and by_i[i]["role"] == "blank":
            i += step
        return by_i.get(i)

    for t in tables:
        t.setdefault("header_rows", 1)
        cap_before = near(t["before_i"], -1) if t["before_i"] else None
        cap_after = near(t["after_i"], 1) if t["after_i"] else None
        t["caption_i"], t["caption_pos"] = None, None
        if cap_before is not None and cap_before["role"] == "table_caption":
            t["caption_i"], t["caption_pos"] = cap_before["i"], "above"
        elif cap_after is not None and cap_after["role"] == "table_caption":
            t["caption_i"], t["caption_pos"] = cap_after["i"], "below"
        if first_struct is not None and t["end"] <= first_struct and not t["caption_i"]:
            t["role"], t["why"] = "skip", "在题目/首个标题之前，像封面信息栏"
        elif t.get("borders") is False and not t["caption_i"]:
            t["role"], t["why"] = "skip", "无边框且没有表题，像排版用的布局表"
        else:
            t["role"], t["why"] = "data", "数据表" + ("（有表题）" if t["caption_i"] else "（没找到表题）")
        # 合并单元格的表，表头常是两行：首行有横向合并、第二行有空白格时猜 2 行
        if t.get("merged") and t.get("rows") and t["rows"] >= 3 and t["header_rows"] == 1:
            t["header_rows_guess"] = "可能是多行表头，请核对 header_rows"
    return tables
