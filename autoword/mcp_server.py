"""MCP 服务（stdio）：给支持 MCP 的客户端用（Claude Desktop、Cursor、Gemini CLI、Codex、Trae、Cherry Studio 等）。

启动：<venv>\\Scripts\\python.exe -m autoword.mcp_server
工具和命令行一一对应，流程见 SKILL.md。
"""
from __future__ import annotations

import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pythoncom  # noqa: E402
try:  # mcp 2.x 把 FastMCP 改名为 MCPServer
    from mcp.server.mcpserver import MCPServer as _Server  # noqa: E402
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server  # noqa: E402

from mcp.types import ToolAnnotations  # noqa: E402

from autoword import api  # noqa: E402

mcp = _Server(
    "automatic-word",
    instructions=(
        "在用户打开的 Word/WPS 里做语义识别和修订模式排版。流程：word_open → word_extract → "
        "你逐段核对 review_rows 里的段落角色和表格（word_set_roles / word_set_tables 改正） → word_plan → "
        "word_apply（可逐步 steps='1'、'2'…让用户看着改）→ word_check → word_lint（题注、引用、标点体检）。不要替用户保存，除非用户要求。"
        "用户一次给了几个文件并让你开始时：不要再问，按给的顺序一个一个来，每个文件从 word_open 做到 word_lint 都完成，再打开下一个；"
        "预设用 word_extract 返回的 suggested_preset（明显不对才换），word_apply 用 steps='all'；全部文件都留着不关、不保存，最后一起汇报。"
    ),
)


# 告诉客户端哪些工具只读（可少弹确认）；改文档的都在修订模式下、可撤销，标为非破坏性
READ = ToolAnnotations(readOnlyHint=True, openWorldHint=False)
EDIT = ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False)
SAVE = ToolAnnotations(readOnlyHint=False, destructiveHint=True, openWorldHint=False)


def _run(fn, *a, **k):
    pythoncom.CoInitialize()
    try:
        r = fn(*a, **k)
    except Exception as e:
        r = {"error": f"{type(e).__name__}: {e}"}
    return json.dumps(r, ensure_ascii=False, indent=1)


@mcp.tool(annotations=READ)
def word_detect() -> str:
    """看本机装了 Word 还是 WPS，以及开着哪些文档。"""
    return _run(api.detect)


@mcp.tool(annotations=READ)
def word_presets() -> str:
    """列出内置格式预设（公文 GB/T 9704、本科论文、英文 SCI 投稿稿、APA 7 等）及预设目录。"""
    return _run(api.presets)


@mcp.tool(annotations=READ)
def word_spec_template() -> str:
    """返回全部语义角色和预设 YAML 的写法，用于把学校/单位的格式规范转写成新预设。"""
    return _run(api.spec_template)


@mcp.tool(annotations=EDIT)
def word_open(path: str, app: str = "auto") -> str:
    """在 Word/WPS 中打开文件（app: auto/word/wps）。"""
    return _run(api.open_doc, path, app)


@mcp.tool(annotations=READ)
def word_extract(out: str = "", doc: str = "", scheme: str = "") -> str:
    """读出文档每段的特征并规则预识别，写到 out（JSON 路径，留空自动放到本机 AppData；返回里的 file 就是后面各工具要的 paras）。返回需要核对的段（段号、角色、把握、文字）。
    doc 为空则用当前活动文档；scheme 可填 gongwen / thesis / sci（英文论文），留空自动判断。"""
    return _run(api.extract, out or None, doc or None, "auto", scheme or None)


@mcp.tool(annotations=READ)
def word_summary(paras: str, show_all: bool = False) -> str:
    """查看识别结果。"""
    return _run(api.summary, paras, "all" if show_all else "review")


@mcp.tool(annotations=EDIT)
def word_set_roles(paras: str, mapping: dict) -> str:
    """改正角色，如 {"12": "heading2", "30-35": "reference_item"}。"""
    return _run(api.set_roles, paras, mapping)


@mcp.tool(annotations=EDIT)
def word_set_tables(paras: str, mapping: dict) -> str:
    """改表格识别：{"1": "skip"} 跳过封面信息栏等布局表；{"2": {"header_rows": 2}} 指定表头行数。"""
    return _run(api.set_tables, paras, mapping)


@mcp.tool(annotations=EDIT)
def word_annotate(paras: str) -> str:
    """把识别结果作为批注标在文档里，让用户在 Word 里核对（不改格式）。"""
    return _run(api.annotate, paras)


@mcp.tool(annotations=EDIT)
def word_clear_annotations(paras: str = "") -> str:
    """删除本工具加的批注。"""
    return _run(api.clear_annotations, paras or None)


@mcp.tool(annotations=READ)
def word_plan(paras: str, preset: str, order: str = "document") -> str:
    """列出分步计划（每步改哪些段、改成什么）。order=document（默认）从题目开始、按文档从上到下一节一节排；kind 按类别排。"""
    return _run(api.plan, paras, preset, order or None)


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False))
def word_settings(cursors: bool | None = None) -> str:
    """看或改用户的偏好。cursors=true/false：以后排版默认显示/不显示多鼠标效果。只在用户要求时改。"""
    return _run(api.settings, cursors)


@mcp.tool(annotations=EDIT)
def word_apply(paras: str, preset: str, steps: str = "all", delay: float = 0.8,
               track: bool = True, comments: bool = True, mode: str = "style", order: str = "document", cursors: bool | None = None) -> str:
    """在修订模式下分步排版。steps='all' 或 '1'、'2,3'；每步是一个撤销单元并附说明批注。
    默认从题目开始往下排；order 要和 word_plan 用的一致。mode=style（默认，按角色建样式）或 direct。
    cursors：多个彩色鼠标的效果。不传就按用户的设置（word_settings）；用户这次说要或不要，才传 true/false。"""
    return _run(api.apply, paras, preset, steps, delay, track, comments, "auto", mode, order or None, cursors)


@mcp.tool(annotations=READ)
def word_check(paras: str, preset: str) -> str:
    """复核：逐段对照预设，列出仍不合规的地方。"""
    return _run(api.check, paras, preset)


@mcp.tool(annotations=EDIT)
def word_lint(paras: str, comment: bool = False) -> str:
    """内容体检，只报告不改字：图表编号与引用、参考文献引用、全角标点、单位空格等。comment=True 时把问题标成批注。"""
    return _run(api.lint, paras, comment)


@mcp.tool(annotations=SAVE)
def word_save(paras: str = "", save_as: str = "") -> str:
    """保存文档（仅在用户要求时调用）；save_as 给路径则另存。"""
    return _run(api.save, paras or None, None, save_as or None)


if __name__ == "__main__":
    mcp.run()
