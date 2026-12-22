"""AI 助手调用的统一入口（Claude Code / Codex / WorkBuddy / Trae / Gemini CLI 等都用这一个）。

用法：python scripts/agent_call.py <命令> [参数]；python scripts/agent_call.py -h 看全部命令。
当前 python 缺依赖时，自动改用本技能的 .venv（或 VENV_PATH.txt 里记的解释器）重新运行。
"""
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _venv_python():
    cands = [os.path.join(ROOT, ".venv", "Scripts", "python.exe")]
    vp = os.path.join(ROOT, "VENV_PATH.txt")
    if os.path.exists(vp):
        cands.insert(0, open(vp, encoding="utf-8-sig").read().strip())
    for c in cands:
        if c and os.path.exists(c) and os.path.normcase(os.path.abspath(c)) != os.path.normcase(sys.executable):
            return c
    return None


try:
    import win32com.client  # noqa: F401
    import yaml  # noqa: F401
except ImportError:
    py = _venv_python()
    if py and not os.environ.get("AUTOWORD_RELAUNCHED"):
        env = dict(os.environ, AUTOWORD_RELAUNCHED="1", PYTHONIOENCODING="utf-8")
        sys.exit(subprocess.call([py, os.path.abspath(__file__), *sys.argv[1:]], env=env))
    print('{"error": "缺少依赖 pywin32 / pyyaml：请在技能目录运行 install.ps1"}')
    sys.exit(1)

sys.path.insert(0, ROOT)
from autoword.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
