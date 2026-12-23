"""连接 Word 或 WPS（COM），两者对象模型基本一致。

只用动态调度（late binding），不依赖 gen_py 缓存，WPS 也能用。
"""
from __future__ import annotations

import os
import time
from contextlib import contextmanager

import pythoncom
import win32com.client
from win32com.client import dynamic

from . import state

# 各软件的 ProgID，按优先顺序
PROGIDS = {
    "word": ["Word.Application"],
    "wps": ["KWPS.Application", "WPS.Application"],
}


class OfficeError(RuntimeError):
    pass


BUSY_CODES = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED、RPC_E_SERVERCALL_RETRYLATER


def is_busy(e) -> bool:
    """Word/WPS 正忙（后台分页、自动保存、弹框）时拒绝 COM 调用。"""
    return isinstance(e, pythoncom.com_error) and e.args and e.args[0] in BUSY_CODES


def retry(fn, *a, tries=150, wait=0.2, **k):
    """忙就等一会儿再试，最多约 30 秒。"""
    for n in range(tries):
        try:
            return fn(*a, **k)
        except pythoncom.com_error as e:
            if not is_busy(e) or n == tries - 1:
                raise
            time.sleep(wait)


def _com_init():
    pythoncom.CoInitialize()


def _dyn(obj):
    return dynamic.Dispatch(obj._oleobj_ if hasattr(obj, "_oleobj_") else obj)


def _active(progid):
    try:
        unk = pythoncom.GetActiveObject(progid)
        return dynamic.Dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
    except pythoncom.com_error:
        return None


def installed(progid) -> bool:
    import pywintypes
    try:
        pywintypes.IID(progid)  # 能把 ProgID 解析成 CLSID 就说明注册了
        return True
    except pywintypes.com_error:
        return False


DOC_EXT = (".docx", ".doc", ".docm", ".dotx", ".rtf", ".wps", ".wpt")


def _kind_of(app):
    try:
        return "wps" if "wps" in ((app.Path or "") + (app.Name or "")).lower() else "word"
    except Exception:
        return "word"


def open_documents(kind="auto"):
    """列出所有 Word/WPS 进程里打开的文档 [(app, kind, doc)]。同时开着几个 Word 进程时，
    GetActiveObject 只给得出其中一个，所以再查“运行对象表”，它按文件路径登记每个打开的文档。"""
    _com_init()
    out, seen = [], set()

    def add(d, app=None):
        try:
            key = os.path.normcase(d.FullName)
            if key in seen:
                return
            app = app or dynamic.Dispatch(d.Application._oleobj_)
            k = _kind_of(app)
            if kind in ("auto", k):
                seen.add(key)
                out.append((app, k, d))
        except Exception:
            pass

    try:
        rot, ctx = pythoncom.GetRunningObjectTable(), pythoncom.CreateBindCtx(0)
        for m in rot:
            try:
                name = m.GetDisplayName(ctx, None)
                if not name.lower().endswith(DOC_EXT):
                    continue
                add(dynamic.Dispatch(rot.GetObject(m).QueryInterface(pythoncom.IID_IDispatch)))
            except Exception:
                continue
    except Exception:
        pass
    for k in (["word", "wps"] if kind == "auto" else [kind]):  # 还没存过盘的新文档不在运行对象表里
        for pid in PROGIDS[k]:
            app = _active(pid)
            if app is None:
                continue
            try:
                for i in range(1, app.Documents.Count + 1):
                    add(app.Documents(i), app)
            except Exception:
                pass
    return out


def _topmost(docs):
    """几个文档里窗口最靠前的那个（用户眼前的）。"""
    import win32gui
    order = []
    try:
        win32gui.EnumWindows(lambda h, _: order.append(h) or True, None)  # 枚举顺序就是从前到后
    except Exception:
        pass
    best = None
    for item in docs:
        try:
            rank = order.index(item[2].ActiveWindow.Hwnd)
        except Exception:
            continue
        if best is None or rank < best[0]:
            best = (rank, item)
    return best[1] if best else None


def _start_new(kind):
    """启动一个独立的 Word/WPS 进程。"""
    for k in (["word", "wps"] if kind == "auto" else [kind]):
        for pid in PROGIDS[k]:
            if installed(pid):
                app = dynamic.Dispatch(pythoncom.CoCreateInstance(pid, None, pythoncom.CLSCTX_LOCAL_SERVER,
                                                                  pythoncom.IID_IDispatch))
                app.Visible = True
                return app, k
    raise OfficeError("本机没有安装 Word 或 WPS（找不到 COM 注册）")


def detect():
    """返回本机可用的软件及正在运行的实例情况。"""
    _com_init()
    out = {}
    for kind, ids in PROGIDS.items():
        for pid in ids:
            if installed(pid):
                app = _active(pid)
                docs = [{"name": d.Name, "path": d.FullName} for _, _, d in open_documents(kind)]
                out[kind] = {"progid": pid, "running": app is not None, "documents": docs}
                break
    return out


def get_app(kind: str = "auto", start: bool = True):
    """取正在运行的 Word/WPS；没有就启动一个（可见）。kind: word / wps / auto。"""
    _com_init()
    kinds = ["word", "wps"] if kind == "auto" else [kind]
    # 先找正在运行且有文档的
    for k in kinds:
        for pid in PROGIDS[k]:
            app = _active(pid)
            if app is not None:
                try:
                    if app.Documents.Count > 0:
                        return app, k
                except Exception:
                    pass
    for k in kinds:
        for pid in PROGIDS[k]:
            app = _active(pid)
            if app is not None:
                return app, k
    if not start:
        raise OfficeError("没有正在运行的 Word/WPS")
    for k in kinds:
        for pid in PROGIDS[k]:
            if installed(pid):
                app = dynamic.Dispatch(pid)
                app.Visible = True
                return app, k
    raise OfficeError("本机没有安装 Word 或 WPS（找不到 COM 注册）")


def _window(doc):
    try:
        return int(doc.ActiveWindow.Hwnd)
    except Exception:
        return None


def _bring_up(hwnd, like=None):
    """刚打开的窗口放到最前面（不抢键盘焦点）；like 是上一个文档的窗口，照它的位置和大小摆。"""
    if not hwnd:
        return
    try:
        import ctypes

        import win32con
        import win32gui
        u32 = ctypes.windll.user32
        u32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
        u32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
        old = u32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
        try:
            keep = win32con.SWP_NOACTIVATE | win32con.SWP_NOMOVE | win32con.SWP_NOSIZE
            if like and like != hwnd and win32gui.IsWindow(like):
                place = win32gui.GetWindowPlacement(like)   # 上一个被最小化了，就用它还原后的位置
                small = win32gui.IsIconic(like)
                if place[1] == win32con.SW_SHOWMAXIMIZED or small and place[0] & win32con.WPF_RESTORETOMAXIMIZED:
                    win32gui.ShowWindow(hwnd, win32con.SW_SHOWMAXIMIZED)
                else:
                    if win32gui.GetWindowPlacement(hwnd)[1] != win32con.SW_SHOWNORMAL:
                        win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE)
                    x, y, r, b = place[4] if small else win32gui.GetWindowRect(like)
                    for _ in range(2):  # 跨到缩放比例不同的屏幕时，第一次尺寸会被改掉
                        win32gui.SetWindowPos(hwnd, 0, x, y, r - x, b - y, win32con.SWP_NOACTIVATE | win32con.SWP_NOZORDER)
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE)
            for z in (win32con.HWND_TOPMOST, win32con.HWND_NOTOPMOST):
                win32gui.SetWindowPos(hwnd, z, 0, 0, 0, 0, keep)
        finally:
            u32.SetThreadDpiAwarenessContext(old)
    except Exception:
        pass


def open_document(path: str, kind: str = "auto", same_window: bool = False):
    """打开文件。已经开着就直接用；用户正开着别的文档时，在独立的 Word 进程里打开，
    这样排版万一让 Word 出错，不会连累用户没保存的稿子（same_window=True 则用现有进程）。"""
    path = os.path.abspath(path)
    if not os.path.exists(path):
        raise OfficeError(f"文件不存在：{path}")
    docs = open_documents(kind)
    for app, k, d in docs:
        if os.path.normcase(d.FullName) == os.path.normcase(path):
            d.Activate()
            return app, k, d
    mine = state.own_docs()
    ours = sorted((x for x in docs if os.path.normcase(x[2].FullName) in mine), key=lambda x: mine[os.path.normcase(x[2].FullName)])
    if ours and not same_window:   # 连着排几个文件：接着用上一个的 Word 进程，窗口也放在同一位置
        app, k = ours[-1][:2]
    else:
        app, k = _start_new(kind) if docs and not same_window else get_app(kind)
    prev = _window(ours[-1][2]) if ours else None
    doc = retry(app.Documents.Open, path)
    app.Visible = True
    _bring_up(_window(doc), prev)
    try:
        doc.Activate()
    except Exception:
        pass
    return app, k, doc


def get_document(doc_name: str | None = None, kind: str = "auto"):
    """取已打开的文档（所有 Word/WPS 进程里找）：给名字/路径就按它找，否则取窗口最靠前的那个。"""
    docs = open_documents(kind)
    if not docs:
        raise OfficeError("Word/WPS 里没有打开的文档，先用 open 打开")
    if not doc_name:
        top = _topmost(docs)
        if top:
            return top
        app, k = get_app(kind, start=False)
        return app, k, app.ActiveDocument
    if os.path.isabs(doc_name):
        target = os.path.normcase(os.path.abspath(doc_name))
        for item in docs:
            if os.path.normcase(item[2].FullName) == target:
                return item
        raise OfficeError(f"没有打开这个文档：{doc_name}，先用 open 打开")
    hits = [x for x in docs if x[2].Name.lower() == doc_name.lower()]
    if len(hits) == 1:
        return hits[0]
    if not hits:
        raise OfficeError(f"没有找到打开的文档：{doc_name}（开着的：{[x[2].Name for x in docs]}）")
    raise OfficeError(f"有多个同名文档 {doc_name}，请给完整路径")


def wait_ready(app, timeout=10.0):
    """Word 弹着对话框或正忙时 COM 调用会失败，稍等重试。"""
    t0 = time.time()
    while True:
        try:
            _ = app.Documents.Count
            return
        except pythoncom.com_error:
            if time.time() - t0 > timeout:
                raise OfficeError("Word/WPS 正忙（可能有对话框没关），请先关掉对话框")
            time.sleep(0.5)


class UndoGroup:
    """把一步里的所有改动合成一个撤销单元（Word 2010+ 支持；WPS 不支持则忽略）。"""

    def __init__(self, app, name):
        self.app, self.name, self.rec = app, name, None

    def __enter__(self):
        try:
            self.rec = self.app.UndoRecord
            if not self.rec.IsRecordingCustomRecord:
                self.rec.StartCustomRecord(self.name)
            else:
                self.rec = None
        except Exception:
            self.rec = None
        return self

    def __exit__(self, *exc):
        if self.rec is not None:
            try:
                self.rec.EndCustomRecord()
            except Exception:
                pass
        return False


def set_markup(doc, balloons):
    """切到“所有标记”视图并留在那里；balloons 决定格式修订和批注气泡显示还是收起。已经是这样就不动，免得闪。"""
    try:
        v = doc.ActiveWindow.View
        want = [(v, "ShowRevisionsAndComments", True), (v, "RevisionsView", 0), (v, "ShowInsertionsAndDeletions", True),
                (v, "ShowFormatChanges", balloons), (v, "ShowComments", balloons)]
        try:
            want[2:2] = [(v.RevisionsFilter, "View", 0), (v.RevisionsFilter, "Markup", 2)]
        except Exception:
            pass
        todo = [x for x in want if getattr(x[0], x[1]) != x[2]]
    except Exception:
        return
    if todo:
        with frozen(doc.Application):  # 几项一起生效，只刷新一次
            for o, name, val in todo:
                try:
                    setattr(o, name, val)
                except Exception:
                    pass


@contextmanager
def frozen(app):
    """一项改动做完再刷新画面，不让半成品（边框先清后画、字体先变后改）一帧帧闪出来。"""
    try:
        app.ScreenUpdating = False
    except Exception:
        pass
    try:
        yield
    finally:
        try:
            retry(setattr, app, "ScreenUpdating", True)
        except Exception:
            pass


@contextmanager
def markup_view(doc, fast=True):
    """固定成“所有标记”视图：被修订删除的文字仍算在段落和字符位置里，段号、位置才和识别时一致
    （“简单标记/无标记”下 Word 会把删掉的段从 Paragraphs 里拿掉，位置也跟着变）。
    fast=True 时再暂时不画格式修订和批注气泡：气泡重绘让每次改动慢 5 倍以上。退出时全部恢复原样。"""
    saved = []
    try:
        v = doc.ActiveWindow.View
    except Exception:
        v = None

    def put(o, name, val):
        try:
            old = getattr(o, name)
            if old != val:
                setattr(o, name, val)
                saved.append((o, name, old))
        except Exception:
            pass

    if v is not None:
        put(v, "ShowRevisionsAndComments", True)
        put(v, "RevisionsView", 0)  # wdRevisionsViewFinal（显示修订后的样子 + 标记）
        try:
            put(v.RevisionsFilter, "View", 0)    # 停在“原始状态”时，读到的是没排版前的格式
            put(v.RevisionsFilter, "Markup", 2)  # wdRevisionsMarkupAll
        except Exception:
            pass
        put(v, "ShowInsertionsAndDeletions", True)
        if fast:
            put(v, "ShowFormatChanges", False)
            put(v, "ShowComments", False)
    try:
        yield
    finally:
        for o, name, old in reversed(saved):
            try:
                setattr(o, name, old)
            except Exception:
                pass
