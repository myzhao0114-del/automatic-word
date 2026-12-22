"""命令行入口：python scripts/agent_call.py <命令> [参数]，结果以 JSON 打到标准输出。"""
from __future__ import annotations

import argparse
import json
import sys
import traceback

from . import api


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="autoword", description="Word/WPS 语义识别 + 修订模式分步排版")
    ap.add_argument("--app", default="auto", choices=["auto", "word", "wps"], help="用 Word 还是 WPS")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("detect", help="看本机装了哪个、开着哪些文档")
    sub.add_parser("presets", help="列出内置预设")
    sub.add_parser("spec-template", help="角色清单与预设写法（让 AI 把学校规范转成预设）")

    p = sub.add_parser("open", help="在 Word/WPS 里打开文件")
    p.add_argument("path")
    p.add_argument("--same-window", action="store_true", help="用现有的 Word 进程打开（默认：已开着别的文档时另起独立进程，互不影响）")

    p = sub.add_parser("extract", help="读各段特征并规则预识别，写到 --out")
    p.add_argument("--out", help="识别结果 JSON 的位置；不写则放到本机 AppData，输出里的 file 就是路径")
    p.add_argument("--doc", help="已打开文档的名字或路径，默认当前活动文档")
    p.add_argument("--scheme", choices=["gongwen", "thesis", "sci"])

    p = sub.add_parser("summary", help="查看识别结果")
    p.add_argument("--paras", required=True)
    p.add_argument("--all", action="store_true")

    p = sub.add_parser("set-roles", help="改角色，如 '{\"12\":\"heading2\",\"30-35\":\"reference_item\"}'")
    p.add_argument("--paras", required=True)
    p.add_argument("--set", required=True, help="JSON 字符串，或 @文件路径")

    p = sub.add_parser("set-tables", help="改表格：'{\"1\":\"skip\",\"2\":{\"header_rows\":2}}'")
    p.add_argument("--paras", required=True)
    p.add_argument("--set", required=True, help="JSON 字符串，或 @文件路径")

    p = sub.add_parser("annotate", help="把识别结果作为批注标在文档里给人核对")
    p.add_argument("--paras", required=True)
    p = sub.add_parser("clear-annotations", help="删掉本工具加的批注")
    p.add_argument("--paras")

    p = sub.add_parser("settings", help="看或改本机偏好")
    p.add_argument("--cursors", choices=["on", "off"], help="排版时默认显不显示多鼠标效果")

    for name in ("plan", "apply", "check"):
        p = sub.add_parser(name)
        p.add_argument("--paras", required=True)
        p.add_argument("--preset", required=True, help="预设名（presets 列出）或 YAML 路径")
        if name in ("plan", "apply"):
            if name == "apply":
                p.add_argument("--cursors", action=argparse.BooleanOptionalAction, default=None, help="多个彩色鼠标的效果；不写就按 settings 的设置")
            p.add_argument("--order", choices=["document", "kind"], help="document=从题目往下一节一节排（默认）；kind=按类别排")
        if name == "apply":
            p.add_argument("--steps", default="all", help="all 或 1,2,3")
            p.add_argument("--delay", type=float, default=0.8, help="每步之间停几秒，方便看")
            p.add_argument("--no-track", action="store_true", help="不开修订（不建议）")
            p.add_argument("--no-comments", action="store_true", help="不加每步说明批注")
            p.add_argument("--mode", default="style", choices=["style", "direct"],
                           help="style=按角色建样式再套用（默认，快）；direct=逐项直接改")

    p = sub.add_parser("lint", help="内容体检：题注编号与引用、参考文献引用、全角标点、单位空格等（只报告）")
    p.add_argument("--paras", required=True)
    p.add_argument("--comment", action="store_true", help="同时把问题作为批注标在文档里")

    p = sub.add_parser("save", help="保存文档（默认不保存，需显式调用）")
    p.add_argument("--paras")
    p.add_argument("--as", dest="save_as")

    p = sub.add_parser("llm-classify", help="用 OpenAI 兼容接口（豆包/DeepSeek/GPT/Gemini…）做语义识别")
    p.add_argument("--paras", required=True)

    p = sub.add_parser("prompt", help="生成识别提示词，手动粘到豆包等不支持 MCP 的聊天软件；回答存成文件后用 set-roles --set @文件 导回")
    p.add_argument("--paras", required=True)

    a = ap.parse_args(argv)
    try:
        if a.cmd == "detect":
            r = api.detect()
        elif a.cmd == "presets":
            r = api.presets()
        elif a.cmd == "spec-template":
            r = api.spec_template()
        elif a.cmd == "open":
            r = api.open_doc(a.path, a.app, a.same_window)
        elif a.cmd == "extract":
            r = api.extract(a.out, a.doc, a.app, a.scheme)
        elif a.cmd == "summary":
            r = api.summary(a.paras, "all" if a.all else "review")
        elif a.cmd == "set-roles":
            s = a.set
            if s.startswith("@"):
                s = open(s[1:], encoding="utf-8").read()
            r = api.set_roles(a.paras, s)
        elif a.cmd == "set-tables":
            s = a.set
            if s.startswith("@"):
                s = open(s[1:], encoding="utf-8").read()
            r = api.set_tables(a.paras, s)
        elif a.cmd == "annotate":
            r = api.annotate(a.paras, a.app)
        elif a.cmd == "clear-annotations":
            r = api.clear_annotations(a.paras, app=a.app)
        elif a.cmd == "plan":
            r = api.plan(a.paras, a.preset, a.order)
        elif a.cmd == "settings":
            r = api.settings({"on": True, "off": False}.get(a.cursors))
        elif a.cmd == "apply":
            r = api.apply(a.paras, a.preset, a.steps, a.delay, not a.no_track, not a.no_comments, a.app, a.mode, a.order, a.cursors)
        elif a.cmd == "check":
            r = api.check(a.paras, a.preset, a.app)
        elif a.cmd == "lint":
            r = api.lint(a.paras, a.comment, a.app)
        elif a.cmd == "save":
            r = api.save(a.paras, save_as=a.save_as, app=a.app)
        elif a.cmd == "prompt":
            from .llm import build_prompt
            for t in build_prompt(api._load(a.paras)):
                print(t + "\n")
            return 0
        elif a.cmd == "llm-classify":
            from .llm import llm_classify
            r = llm_classify(a.paras)
        out = r
        code = 1 if isinstance(r, dict) and r.get("error") else 0
    except Exception as e:
        out = {"error": f"{type(e).__name__}: {e}", "trace": traceback.format_exc(limit=3)}
        code = 1
    if isinstance(out, dict) and "review_rows" in out:
        rows = out.pop("review_rows")
        print(json.dumps(out, ensure_ascii=False, indent=1))
        print(rows)
    else:
        print(json.dumps(out, ensure_ascii=False, indent=1))
    return code


if __name__ == "__main__":
    sys.exit(main())
