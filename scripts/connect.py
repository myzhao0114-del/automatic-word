"""把 Automatic Word 接到本机的各个桌面 AI（技能目录 + MCP 配置）。

  python scripts/connect.py                 看本机有哪些 AI、接没接上（不改任何东西）
  python scripts/connect.py codex claude    接到指定的
  python scripts/connect.py auto            接到本机检测到的全部
  python scripts/connect.py codex --remove  撤掉

技能用目录联接指向本目录，改一处处处生效（豆包除外：放一个只含说明和转发脚本的小文件夹，SKILL.md 改了要重新接一次）。改配置文件前都先备份成 .bak-automatic-word，只动自己那一项。
"""
import glob
import json
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY = os.path.join(ROOT, ".venv", "Scripts", "python.exe")
SERVER = os.path.join(ROOT, "autoword", "mcp_server.py")
HOME = os.path.expanduser("~")
APPDATA = os.environ.get("APPDATA", "")
LOCAL = os.environ.get("LOCALAPPDATA", "")
NAME = "automatic-word"
DOUBAO = os.path.join(LOCAL, "Doubao", "User Data", "Default", ".doubao", "agent_mode", "workspace")
MARK = ".automatic-word-stub"
FORWARD = '''"""转发到 Automatic Word 本体（由 connect.py 生成，不要改）。"""
import subprocess
import sys

sys.exit(subprocess.call([{py!r}, {target!r}, *sys.argv[1:]]))
'''


def h(*p):
    return os.path.join(HOME, *p)


# skill=技能目录；mcp=(配置文件, 顶层键)；has=判断装没装的路径
TARGETS = {
    "codex": dict(label="Codex（桌面版 / CLI）", has=[h(".codex")], skill=h(".agents", "skills"), mcp="codex"),
    "claude": dict(label="Claude Code（含桌面版 Code 页）", has=[h(".claude")], skill=h(".claude", "skills")),
    "workbuddy": dict(label="WorkBuddy", has=[h(".workbuddy")], skill=h(".workbuddy", "skills"), mcp=(h(".workbuddy", "mcp.json"), "mcpServers")),
    "doubao": dict(label="豆包桌面版", has=[DOUBAO], skill=os.path.join(DOUBAO, ".user_skills"), stub=True),
    "antigravity": dict(label="Antigravity（Gemini）", has=[h(".gemini", "antigravity"), h(".gemini", "antigravity-ide")],
                        mcp=(h(".gemini", "config", "mcp_config.json"), "mcpServers")),
    "gemini": dict(label="Gemini CLI", has=[h(".gemini", "settings.json")], mcp=(h(".gemini", "settings.json"), "mcpServers")),
    "cursor": dict(label="Cursor", has=[h(".cursor")], mcp=(h(".cursor", "mcp.json"), "mcpServers")),
    "trae": dict(label="Trae 国内版", has=[h(".trae-cn")], skill=h(".trae-cn", "skills")),
    "kimi": dict(label="Kimi CLI", has=[h(".kimi")], skill=h(".kimi", "skills")),
    "opencode": dict(label="OpenCode", has=[h(".config", "opencode")], skill=h(".config", "opencode", "skills")),
    "claude-desktop": dict(label="Claude 桌面版聊天页（先退出 Claude 再接；只点名时才改）", manual=True,
                           has=[os.path.join(APPDATA, "Claude", "claude_desktop_config.json")],
                           mcp=(os.path.join(APPDATA, "Claude", "claude_desktop_config.json"), "mcpServers")),
}


def is_link(p):
    try:
        return os.path.islink(p) or bool(os.readlink(p))
    except (OSError, ValueError):
        return False


def codex_exe():
    c = glob.glob(os.path.join(LOCAL, "OpenAI", "Codex", "bin", "*", "codex.exe"))
    return max(c, key=os.path.getmtime) if c else shutil.which("codex")


def codex_has():
    p = h(".codex", "config.toml")
    return os.path.exists(p) and f"[mcp_servers.{NAME}]" in open(p, encoding="utf-8-sig").read()


def backup(p):
    if os.path.exists(p) and os.path.getsize(p):
        shutil.copy2(p, p + ".bak-" + NAME)


def read_json(p):
    if not os.path.exists(p) or not os.path.getsize(p):
        return {}
    with open(p, encoding="utf-8-sig") as f:
        return json.load(f)  # 解析不了就报错退出，绝不覆盖用户的配置


def state(t):
    out = {}
    if t.get("skill"):
        d = os.path.join(t["skill"], NAME)
        out["skill"] = os.path.exists(os.path.join(d, "SKILL.md"))
    if t.get("mcp") == "codex":
        out["mcp"] = codex_has()
    elif t.get("mcp"):
        try:
            out["mcp"] = NAME in read_json(t["mcp"][0]).get(t["mcp"][1], {})
        except ValueError:
            out["mcp"] = "配置文件不是合法 JSON"
    return out


def link_skill(base, remove):
    d = os.path.join(base, NAME)
    if is_link(d):
        os.rmdir(d)  # 只删联接本身，不动指向的目录
    elif os.path.exists(d):
        return f"{d} 是个真实文件夹，不是本工具建的联接，没动它"
    if remove:
        return "技能已撤掉"
    os.makedirs(base, exist_ok=True)
    r = subprocess.run(["cmd", "/c", "mklink", "/J", d, ROOT], capture_output=True)
    return f"技能 → {d}" if r.returncode == 0 else "技能联接失败：" + r.stderr.decode("gbk", "replace").strip()


def stub_skill(base, remove):
    """放一个真实的小文件夹：SKILL.md + 转发脚本。在那个软件里删技能时不会碰到本项目。"""
    d = os.path.join(base, NAME)
    if os.path.exists(d):
        if is_link(d) or not os.path.exists(os.path.join(d, MARK)):
            return f"{d} 不是本工具建的，没动它"
        shutil.rmtree(d)
    if remove:
        return "技能已撤掉"
    os.makedirs(os.path.join(d, "scripts"))
    with open(os.path.join(ROOT, "SKILL.md"), encoding="utf-8") as f:
        _, head, body = f.read().split("---\n", 2)
    note = (f"\n> 本技能的程序在 `{ROOT}`，这里的 `scripts\\agent_call.py` 会转发过去。"
            f"下文说的 `presets/`、`install.ps1` 都在那个目录。当前环境没有 python 命令时，用 `{PY}` 代替 `python`。\n")
    with open(os.path.join(d, "SKILL.md"), "w", encoding="utf-8", newline="\n") as f:
        f.write("---\n" + head + "---\n" + note + body)
    with open(os.path.join(d, "scripts", "agent_call.py"), "w", encoding="utf-8", newline="\n") as f:
        f.write(FORWARD.format(py=PY, target=os.path.join(ROOT, "scripts", "agent_call.py")))
    open(os.path.join(d, MARK), "w").close()
    return f"技能 → {d}"


def allow_long_calls(path):
    """Codex 默认一次工具调用最多等 60 秒，排一篇长文档不够，放宽到 15 分钟。"""
    with open(path, encoding="utf-8") as f:
        s = f.read()
    head = f"[mcp_servers.{NAME}]\n"
    i = s.find(head)
    if i < 0 or "tool_timeout_sec" in s[i + len(head):].split("\n[", 1)[0]:
        return
    i += len(head)
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(s[:i] + "tool_timeout_sec = 900\n" + s[i:])


def set_mcp(t, remove):
    if t["mcp"] == "codex":
        exe = codex_exe()
        if not exe:
            return "没找到 codex.exe，请在 Codex 设置里手动加 MCP：命令 " + PY + "，参数 " + SERVER
        backup(h(".codex", "config.toml"))
        if codex_has():
            subprocess.run([exe, "mcp", "remove", NAME], capture_output=True)
        if remove:
            return "MCP 已撤掉"
        r = subprocess.run([exe, "mcp", "add", NAME, "--", PY, SERVER], capture_output=True)
        allow_long_calls(h(".codex", "config.toml"))
        return "MCP 已写入 ~/.codex/config.toml" if codex_has() else "MCP 写入失败：" + r.stderr.decode("utf-8", "replace")
    p, key = t["mcp"]
    d = read_json(p)
    sv = d.setdefault(key, {})
    if remove:
        if sv.pop(NAME, None) is None:
            return "MCP 本来就没有"
    else:
        sv[NAME] = {"command": PY, "args": [SERVER]}
    backup(p)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)
    return ("MCP 已撤掉：" if remove else "MCP → ") + p


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    remove = "--remove" in sys.argv
    found = {k: any(os.path.exists(x) for x in t["has"]) for k, t in TARGETS.items()}
    if not args:
        for k, t in TARGETS.items():
            s = "，".join(f"{'技能' if a == 'skill' else 'MCP'}{'已接' if b is True else '未接' if b is False else b}" for a, b in state(t).items())
            print(f"{k:15}{t['label']}：{s if found[k] else '本机没装'}")
        print("\n其他支持 MCP 的软件（Cherry Studio、Chatbox、VS Code 等），把这段加进它的 MCP 配置：")
        print(json.dumps({"mcpServers": {NAME: {"command": PY, "args": [SERVER]}}}, ensure_ascii=False, indent=2))
        print("\n网页版等不能调用工具的聊天软件：用 agent_call.py prompt 生成提示词，粘过去，再把它的回答用 set-roles 导回来。")
        return 0
    if not remove and not os.path.exists(PY):
        print("还没装依赖，先运行 install.ps1")
        return 1
    names = [k for k in TARGETS if found[k] and not TARGETS[k].get("manual")] if "auto" in args or "all" in args else args
    code = 0
    for k in names:
        t = TARGETS.get(k)
        if not t:
            print(f"不认识 {k}；可选：{', '.join(TARGETS)}")
            code = 1
            continue
        msg = []
        try:
            if t.get("skill"):
                msg.append((stub_skill if t.get("stub") else link_skill)(t["skill"], remove))
            if t.get("mcp"):
                msg.append(set_mcp(t, remove))
        except (OSError, ValueError) as e:
            msg.append(f"失败，配置未改：{e}")
            code = 1
        print(f"{t['label']}：" + "；".join(msg))
    if names:
        print("重启对应的 AI 软件（或新开一个对话）后生效。")
    return code


if __name__ == "__main__":
    sys.exit(main())
