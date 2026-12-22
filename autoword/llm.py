"""可选：不在 AI 助手里用时，直接调任意 OpenAI 兼容接口做语义识别。

豆包（火山方舟）、DeepSeek、通义、Kimi、GPT、Gemini（OpenAI 兼容端点）都可以。
环境变量：AUTOWORD_API_BASE（如 https://ark.cn-beijing.volces.com/api/v3）、
AUTOWORD_API_KEY、AUTOWORD_MODEL。
"""
from __future__ import annotations

import json
import os
import re
import urllib.request

from . import spec as S

PROMPT = """你是文档排版助手。下面是一份{kind}的段落列表，每行：段号|规则预判角色|文字。
请判断每段的语义角色，只能用这些角色名：
{roles}
要点：看编号体例和上下文（标题短、不以句号结尾；“1.加强领导。要……”这种是 body_lead；参考文献区的条目是 reference_item；
封面、声明页用 cover）。只输出 JSON 对象 {{"段号": "角色", ...}}，只列和预判不同的段，没有就输出 {{}}。

{rows}"""


def _chat(messages, base, key, model, timeout=120):
    req = urllib.request.Request(
        base.rstrip("/") + "/chat/completions",
        data=json.dumps({"model": model, "messages": messages, "temperature": 0}).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as r:
        d = json.load(r)
    return d["choices"][0]["message"]["content"]


def build_prompt(data, batch=150):
    """生成语义识别提示词（一批一条），给 API 调用或手动粘到豆包等聊天软件用。"""
    kind = {"thesis": "学位论文", "sci": "英文期刊论文（SCI）"}.get(data.get("scheme"), "公文/单位文件")
    roles = "\n".join(f"- {k}：{v}" for k, v in S.ROLES.items())
    paras = [p for p in data["paras"] if p["role"] not in ("blank", "table_text", "skip")]
    for k in range(0, len(paras), batch):
        rows = "\n".join(f'{p["i"]}|{p["role"]}|{p["text"][:80]}' for p in paras[k:k + batch])
        yield PROMPT.format(kind=kind, roles=roles, rows=rows)


def llm_classify(paras_file, batch=150, base=None, key=None, model=None):
    base = base or os.environ.get("AUTOWORD_API_BASE")
    key = key or os.environ.get("AUTOWORD_API_KEY")
    model = model or os.environ.get("AUTOWORD_MODEL")
    if not (base and key and model):
        raise RuntimeError("需要环境变量 AUTOWORD_API_BASE、AUTOWORD_API_KEY、AUTOWORD_MODEL")
    from .api import _load, set_roles
    data = _load(paras_file)
    total = {}
    for prompt in build_prompt(data, batch):
        txt = _chat([{"role": "user", "content": prompt}], base, key, model)
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            got = json.loads(m.group(0))
            total.update({str(i): r for i, r in got.items() if r in S.ROLES})
    res = set_roles(paras_file, total) if total else {"changed": 0}
    res["model"] = model
    return res
