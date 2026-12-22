"""两样要跨进程记住的东西：用户的偏好设置，和本工具最近打开、排过的文档。"""
import json
import os
import tempfile
import time

SETTINGS = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "settings.local.json")
DEFAULTS = {"cursors": False}      # cursors: apply 没指明时，要不要显示多鼠标效果
RECENT = 3600                      # 一小时内打开或排过的才算“自己的”


def _read(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def settings(**change):
    """读设置；给了参数就改掉并存盘。"""
    now = {**DEFAULTS, **_read(SETTINGS)}
    change = {k: v for k, v in change.items() if v is not None}
    if change:
        now.update(change)
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(now, f, ensure_ascii=False, indent=1)
    return now


def _docs_file():
    return os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "AutomaticWord", "docs.json")


def own_docs():
    """本工具最近打开或排过的文档：{规范化路径: 时间}。"""
    return {p: t for p, t in _read(_docs_file()).items() if time.time() - t < RECENT}


def remember(path):
    docs = {**own_docs(), os.path.normcase(path): time.time()}
    try:
        os.makedirs(os.path.dirname(_docs_file()), exist_ok=True)
        with open(_docs_file(), "w", encoding="utf-8") as f:
            json.dump(docs, f, ensure_ascii=False)
    except OSError:
        pass
