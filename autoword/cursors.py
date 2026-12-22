"""多鼠标效果：排版时在 Word 窗口上方画几个带名字的彩色鼠标（标题、正文、图片、表格…各一个），
停在各自下一处要改的地方，轮到谁谁就点下去、框住正在改的内容。
只是看的：窗口透明、鼠标点得穿、不进文档。排版仍是一处一处改，出错也不影响排版。
排版进程用 Cursors 发指令，画面由另一个进程（python cursors.py --serve 窗口句柄）按屏幕刷新率画。
移动方式参考了几个开源项目的思路（代码自己写的）：steveruizok/perfect-cursors 的平滑插值、
JoelBastoneLopez/swarm-rebuild 和 MartinGeltl21/build-crew 的弧线飞行、停下就完全不动。"""
import gc
import json
import math
import os
import subprocess
import sys
import time

TEAM = {  # 名字 → (颜色, 管哪些角色)
    "标题": ("E5484D", ("title", "subtitle", "chapter", "heading1", "heading2", "heading3", "heading4",
                      "toc_heading", "references_heading", "acknowledgement_heading", "appendix_heading", "backmatter_heading")),
    "版头": ("B4308B", ("org_mark", "doc_number", "recipient")),
    "作者": ("B4308B", ("author", "affiliation", "correspondence")),
    "摘要": ("8E4EC6", ("abstract_heading", "abstract_body", "keywords")),
    "正文 1": ("0B7BD3", ("body", "body_lead", "list_item", "equation")),
    "正文 2": ("3D5BD9", ()),   # 正文最多，两个轮流：一个改，另一个先去下一段等着
    "图片": ("18864B", ("figure", "figure_caption")),
    "表格": ("C2570C", ("table", "table_caption", "note")),
    "文献": ("0C7C86", ("reference_item",)),
    "落款": ("9A6700", ("attachment_note", "signature", "date", "cc")),
    "版面": ("4A5568", ("page",)),
}
OWNER = {r: n for n, (_, rs) in TEAM.items() for r in rs}


def owner(role):
    return OWNER.get(role, "正文 1")


class Cursors:
    """排版进程这头。todo 是全部要做的事 [(角色, 段或表)]，按先后。任何一步失败就静静停掉。"""

    def __init__(self, doc, todo):
        self.doc, self.todo = doc, [(owner(r), x) for r, x in todo]
        turn = 0
        for k, (n, x) in enumerate(self.todo):
            if n == "正文 1":
                turn += 1
                if turn % 2 == 0:
                    self.todo[k] = ("正文 2", x)
        self.who = {id(x): n for n, x in self.todo if x is not None}
        self.last = None
        self.names = [n for n in TEAM if any(n == a for a, _ in self.todo)]
        self.at, self.gone, self.proc = {}, set(), None
        try:
            self.win = doc.ActiveWindow
            self.hwnd = int(self.win.Hwnd)
            self._ole = self.win._oleobj_
            self._id = self._ole.GetIDsOfNames(0, "GetPoint")
            self.proc = subprocess.Popen([sys.executable, os.path.abspath(__file__), "--serve", str(self.hwnd)],
                                         stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            self._hover()
        except Exception:
            self._stop()

    def _stop(self):
        p, self.proc = self.proc, None
        if p:
            try:
                p.stdin.close()
            except Exception:
                pass

    def _send(self, **m):
        if self.proc:
            try:
                self.proc.stdin.write((json.dumps(m) + "\n").encode())
                self.proc.stdin.flush()
            except Exception:
                self._stop()

    def _view(self):
        import win32gui
        found = []

        def visit(h, _):
            if win32gui.GetClassName(h) == "_WwG" and win32gui.IsWindowVisible(h):
                found.append(win32gui.GetWindowRect(h))
        win32gui.EnumChildWindows(self.hwnd, visit, None)
        return max(found, key=lambda r: (r[2] - r[0]) * (r[3] - r[1])) if found else win32gui.GetWindowRect(self.hwnd)

    def _rect(self, start, end, view):
        """这段文字在屏幕上露出来的部分；不在屏幕上返回 None。"""
        try:
            r = self.doc.Range(start, max(start, end))
            x, y, w, h = self._ole.InvokeTypes(self._id, 0, 1, (24, 0), ((16387, 2),) * 4 + ((9, 1),), 0, 0, 0, 0, r._oleobj_)
        except Exception:
            return None
        l, t = max(x, view[0] + 4), max(y, view[1] + 4)
        r, b = min(x + w, view[2] - 4), min(y + h, view[3] - 4)
        return [l, t, r - l, b - t] if r - l > 3 and b - t > 6 else None

    def _go(self, name, dim, box=None, park=None):
        """飞到 box 里（或页边 park 处）。已经在 box 里就原地不动：旁边的文字挪几个像素，鼠标不该跟着抖。"""
        old = self.at.get(name)
        if box and old and box[0] <= old[0] <= box[0] + box[2] and box[1] <= old[1] <= box[1] + box[3]:
            x, y = old[:2]
        else:
            x, y = self._tip(box) if box else park
        if old and (x, y) == old[:2]:
            self._send(c="go", a=name, dim=dim)
            return
        d = math.hypot(x - old[0], y - old[1]) if old else 600
        ms = max(260, min(900, 180 + math.sqrt(d) * 23))  # 时长随距离的平方根增长，远近都不突兀
        self.at[name] = (x, y, time.time() + ms / 1000)
        self._send(c="go", a=name, x=x, y=y, ms=ms, dim=dim)

    @staticmethod
    def _tip(box):
        return int(box[0] + min(box[2] * 0.7, 420)), int(box[1] + min(box[3] * 0.55, 60))

    def _hover(self, busy=None):
        """其余鼠标：下一处在屏幕上的，先飞过去等着；不在的，停到页边。"""
        view = self._view()
        for k, n in enumerate(self.names):
            if n == busy or n in self.gone:
                continue
            if not any(a == n for a, _ in self.todo):  # 活干完了：打勾离场
                self.gone.add(n)
                self._send(c="leave", a=n)
                continue
            x = next((x for a, x in self.todo if a == n), None)
            box = self._rect(x["start"], x["end"] - 1, view) if x else None
            if box:
                self._go(n, 0.85, box)
            else:
                self._go(n, 0.5, park=(view[2] - 34, int(view[1] + (view[3] - view[1]) * (0.1 + 0.8 * k / max(1, len(self.names) - 1)))))

    def work(self, role, x, start, end, text):
        """轮到这一处：框住、点下去。x 是 todo 里的那一项（没有就是整页的事）。"""
        if not self.proc:
            return
        try:
            k = next((k for k, (_, y) in enumerate(self.todo) if y is x), None)
            if k is not None:
                del self.todo[:k + 1]
            n, view = self.who.get(id(x), owner(role)), self._view()
            if self.last and self._rect(*self.last[1:3], view) != self.last[3]:  # 页面滚动了，上一处的框不能留在原地
                self._send(c="off", a=self.last[0])
            self.last = None
            box = self._rect(start, end, view)
            if box:
                self._go(n, 1, box)
            self._hover(n)
            if box:
                time.sleep(max(0, min(0.9, self.at[n][2] - time.time())))
                self.began = time.time()
                self._send(c="hit", a=n, box=box, text=text[:30])
                time.sleep(0.12)
        except Exception:
            self._stop()

    def done(self, role, x, start, end):
        if self.proc:
            try:
                n, box = self.who.get(id(x), owner(role)), self._rect(start, end, self._view())
                self._send(c="ok", a=n, box=box)
                if box:
                    if time.time() - getattr(self, "began", 0) > 0.9:  # 改得久的，鼠标已经在框里走动过，重新落位
                        self.at[n] = (-1, -1, 0)
                    self._go(n, 1, box)
                self.last = (n, start, end, box)
            except Exception:
                self._stop()

    def close(self):
        self._send(c="bye")
        self._stop()


# ---------------------------------------------------------------- 画面进程

def serve(word):
    import ctypes
    import queue
    import threading
    from ctypes import byref, c_float, c_int, c_uint, c_void_p, wintypes

    import win32api
    import win32con
    import win32gui

    u32, g32, gdip, dwm = ctypes.windll.user32, ctypes.windll.gdi32, ctypes.windll.gdiplus, ctypes.windll.dwmapi
    try:
        u32.SetProcessDpiAwarenessContext(c_void_p(-4))
    except Exception:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    g32.CreateCompatibleDC.restype = g32.CreateDIBSection.restype = g32.SelectObject.restype = c_void_p
    g32.CreateDIBSection.argtypes = [c_void_p, c_void_p, c_uint, c_void_p, c_void_p, wintypes.DWORD]
    g32.SelectObject.argtypes = [c_void_p, c_void_p]
    g32.DeleteObject.argtypes = g32.DeleteDC.argtypes = g32.CreateCompatibleDC.argtypes = [c_void_p]
    u32.UpdateLayeredWindow.argtypes = [c_void_p] * 5 + [c_void_p, wintypes.DWORD, c_void_p, wintypes.DWORD]

    class Startup(ctypes.Structure):
        _fields_ = [("v", c_uint), ("cb", c_void_p), ("a", c_int), ("b", c_int)]

    class RectF(ctypes.Structure):
        _fields_ = [("x", c_float), ("y", c_float), ("w", c_float), ("h", c_float)]

    class Blend(ctypes.Structure):
        _fields_ = [("op", ctypes.c_ubyte), ("flags", ctypes.c_ubyte), ("alpha", ctypes.c_ubyte), ("fmt", ctypes.c_ubyte)]

    token = c_void_p()
    gdip.GdiplusStartup(byref(token), byref(Startup(1, None, 0, 0)), None)
    S = max(1.0, u32.GetDpiForWindow(c_void_p(word)) / 96) * 1.15

    fam = c_void_p()
    for f in ("Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI"):
        if gdip.GdipCreateFontFamilyFromName(f, None, byref(fam)) == 0:
            break
    font = c_void_p()
    gdip.GdipCreateFont(fam, c_float(12.5 * S), 1, 2, byref(font))
    sfmt = c_void_p()
    gdip.GdipStringFormatGetGenericTypographic(byref(sfmt))

    class Surface:
        """透明画布 + 一个浮在上面、点得穿的小窗口。"""

        def __init__(self):
            self.hwnd = win32gui.CreateWindowEx(
                win32con.WS_EX_LAYERED | win32con.WS_EX_TRANSPARENT | win32con.WS_EX_TOOLWINDOW | 0x08000000,
                "AutoWordCursor", "", win32con.WS_POPUP, 0, 0, 1, 1, 0, 0, 0, None)
            self.w = self.h = 0
            self.dc = None
            self.shown = False
            self.last = None           # 上次摆出去的 (位置, 透明度)；没变就不重画

        def size(self, w, h):
            """准备一块清空的画布。"""
            self.last = None
            w, h = max(1, int(w)), max(1, int(h))
            if (w, h) != (self.w, self.h):
                self.free()
                self.w, self.h = w, h
                bi = (ctypes.c_uint32 * 11)(40, w, (-h) & 0xFFFFFFFF, 1 | 32 << 16, 0, 0, 0, 0, 0, 0, 0)
                bits = c_void_p()
                self.dc = g32.CreateCompatibleDC(None)
                self.bmp = g32.CreateDIBSection(self.dc, bi, 0, byref(bits), None, 0)
                self.old = g32.SelectObject(self.dc, self.bmp)
                self.img, self.g = c_void_p(), c_void_p()
                gdip.GdipCreateBitmapFromScan0(w, h, w * 4, 0xE200B, bits, byref(self.img))  # 32 位预乘透明
                gdip.GdipGetImageGraphicsContext(self.img, byref(self.g))
                gdip.GdipSetSmoothingMode(self.g, 4)
                gdip.GdipSetTextRenderingHint(self.g, 3)
            gdip.GdipGraphicsClear(self.g, c_uint(0))

        def free(self):
            if self.dc:
                gdip.GdipDeleteGraphics(self.g)
                gdip.GdipDisposeImage(self.img)
                g32.SelectObject(self.dc, self.old)
                g32.DeleteObject(self.bmp)
                g32.DeleteDC(self.dc)
                self.dc = None

        def show(self, x, y, alpha):
            a = int(max(0, min(1, alpha)) * 255)
            if a == 0 or not self.dc:
                if self.shown:
                    win32gui.ShowWindow(self.hwnd, 0)
                    self.shown, self.last = False, None
                return
            if self.last == (x, y, a):
                return
            self.last = (x, y, a)
            gdip.GdipFlush(self.g, 1)
            u32.UpdateLayeredWindow(self.hwnd, None, byref(wintypes.POINT(int(round(x)), int(round(y)))),
                                    byref(wintypes.SIZE(self.w, self.h)), self.dc, byref(wintypes.POINT(0, 0)), 0,
                                    byref(Blend(0, 0, a, 1)), 2)
            if not self.shown:
                win32gui.ShowWindow(self.hwnd, 4)
                self.shown = True

        def blit(self, src, fx, fy):
            """把 src 平移不到一个像素画过来：慢速移动时不按整像素跳。"""
            self.size(src.w + 1, src.h + 1)
            gdip.GdipFlush(src.g, 1)
            gdip.GdipSetInterpolationMode(self.g, 3)
            gdip.GdipSetPixelOffsetMode(self.g, 4)
            gdip.GdipDrawImageRect(self.g, src.img, c_float(fx), c_float(fy), c_float(src.w), c_float(src.h))

        def path(self, shape, fill=None, line=None, width=0.0):
            p = c_void_p()
            gdip.GdipCreatePath(0, byref(p))
            shape(p)
            if fill is not None:
                b = c_void_p()
                gdip.GdipCreateSolidFill(c_uint(fill), byref(b))
                gdip.GdipFillPath(self.g, b, p)
                gdip.GdipDeleteBrush(b)
            if line is not None:
                q = c_void_p()
                gdip.GdipCreatePen1(c_uint(line), c_float(width), 2, byref(q))
                gdip.GdipSetPenLineJoin(q, 2)
                gdip.GdipDrawPath(self.g, q, p)
                gdip.GdipDeletePen(q)
            gdip.GdipDeletePath(p)

        def text(self, s, x, y, color):
            b = c_void_p()
            gdip.GdipCreateSolidFill(c_uint(color), byref(b))
            gdip.GdipDrawString(self.g, s, -1, font, byref(RectF(x, y, 4000, 200)), sfmt, b)
            gdip.GdipDeleteBrush(b)

    def rounded(x, y, w, h, r):
        r = min(r, w / 2, h / 2)

        def f(p):
            for ax, ay, a in ((x, y, 180), (x + w - 2 * r, y, 270), (x + w - 2 * r, y + h - 2 * r, 0), (x, y + h - 2 * r, 90)):
                gdip.GdipAddPathArc(p, c_float(ax), c_float(ay), c_float(2 * r), c_float(2 * r), c_float(a), c_float(90))
            gdip.GdipClosePathFigure(p)
        return f

    def polygon(pts):
        def f(p):
            a = (c_float * (2 * len(pts)))(*[v for q in pts for v in q])
            gdip.GdipAddPathPolygon(p, a, len(pts))
        return f

    def ellipse(x, y, d):
        return lambda p: gdip.GdipAddPathEllipse(p, c_float(x), c_float(y), c_float(d), c_float(d))

    win32gui.RegisterClass(_wndclass(win32gui))
    probe = Surface()
    probe.size(8, 8)

    def text_width(s):
        out = RectF()
        gdip.GdipMeasureString(probe.g, s, -1, font, byref(RectF(0, 0, 4000, 200)), sfmt, byref(out), None, None)
        return out.w

    class Agent:
        """位置是一条五次多项式：起点接着当前的速度和加速度，终点速度和加速度都是 0。
        途中改目标也不会顿一下；到了就完全静止。"""

        def __init__(self, name):
            self.name, self.rgb = name, int(TEAM[name][0], 16)
            self.boxs, self.ring, self.arrow = Surface(), Surface(), Surface()  # 后建的在上面
            self.art = Surface()       # 画好的鼠标原图，arrow 是摆到屏幕上的那份
            self.way = None            # (两轴系数, 开始时刻, 时长)
            self.p = None
            self.dim = self.alpha = 0.0
            self.label, self.drawn, self.placed = name, None, None
            self.flip = self.up = False
            self.back = 0              # 到这个时刻标签变回只有名字
            self.box = self.box_drawn = None
            self.box_a, self.box_until = 0.0, 0
            self.hit, self.busy, self.gone, self.lap = -9, False, 0, 0
            self.side = 1 if sum(map(ord, name)) % 2 else -1

        def motion(self, now):
            """现在的位置、速度、加速度（每轴）。"""
            if not self.way:
                return [(v, 0.0, 0.0) for v in self.p]
            axes, t0, T = self.way
            k = min(1.0, max(0.0, (now - t0) / T))
            return [(sum(c * k ** i for i, c in enumerate(cs)),
                     sum(i * c * k ** (i - 1) for i, c in enumerate(cs) if i) / T if k < 1 else 0.0,
                     sum(i * (i - 1) * c * k ** (i - 2) for i, c in enumerate(cs) if i > 1) / T / T if k < 1 else 0.0) for cs in axes]

        def go(self, x, y, T, now):
            if self.p is None:  # 第一次出现：从窗口右下角飞进来
                r = win32gui.GetWindowRect(word)
                self.p = (r[2] - 80 * S, r[3] - 80 * S)
            state, d = self.motion(now), (x - self.p[0], y - self.p[1])
            far = 0.10 * self.side * min(1, max(0, (math.hypot(*d) - 150) / 350))  # 远的微微走弧线，近的走直线
            arc = (-d[1] * far, d[0] * far)
            axes = []
            for (p, v, a), end, b in zip(state, (x, y), arc):
                v, a, h = v * T, a * T * T, end - p
                axes.append((p, v, a / 2 + 16 * b, 10 * h - 6 * v - 1.5 * a - 32 * b, -15 * h + 8 * v + 1.5 * a + 16 * b, 6 * h - 3 * v - 0.5 * a))
            self.way = (axes, now, T)

        def shift(self, dx, dy):
            """Word 窗口被拖动：整体平移。"""
            if self.p:
                self.p = (self.p[0] + dx, self.p[1] + dy)
            if self.way:
                (ax, ay), t0, T = self.way
                self.way = (((ax[0] + dx, *ax[1:]), (ay[0] + dy, *ay[1:])), t0, T)
            if self.box:
                self.box = [self.box[0] + dx, self.box[1] + dy, *self.box[2:]]

        def draw_arrow(self):
            key = (self.label, self.flip, self.up)
            if key == self.drawn:
                return
            self.drawn, self.placed, (_, flip, up) = key, None, key
            tw, pad = text_width(self.label), round(6 * S)  # 箭头尖取整像素，换标签时不会挪半格
            pw, ph = tw + 18 * S, round(25 * S)
            w = math.ceil(pad * 2 + 18 * S + pw)
            self.art.size(w, pad * 2 + 21 * S + ph)
            self.tip = (w - pad - round(20 * S) if flip else pad, pad + ph if up else pad)
            tx, ty = self.tip
            pts = [(0, 0), (6.6, 19.5), (10.2, 11.2), (18.6, 7.9)]
            for d, a in ((3.2, 0x16), (2.0, 0x24)):
                self.art.path(polygon([(tx + x * S, ty + y * S + d * S * .6) for x, y in pts]), line=a << 24, width=d * 2 * S)
            arrow = polygon([(tx + x * S, ty + y * S) for x, y in pts])
            self.art.path(arrow, line=0xFFFFFFFF, width=4.2 * S)
            self.art.path(arrow, fill=0xFF000000 | self.rgb, line=0xFF000000 | self.rgb, width=1.2 * S)
            px, py = (pad if flip else tx + 14 * S), (pad - 3 * S if up else ty + 19 * S)
            self.art.path(rounded(px, py + 1.5 * S, pw, ph, 8 * S), fill=0x28000000)
            self.art.path(rounded(px, py, pw, ph, 8 * S), fill=0xFF000000 | self.rgb)
            self.art.text(self.label, px + 9 * S, py + 3.2 * S, 0xFFFFFFFF)

        def tick(self, now, dt, right, bottom, fade):
            """画一帧；返回是不是还有东西在动。"""
            if self.p is None:
                return False
            was = (self.p, self.alpha, self.box_a)
            if self.box and self.busy and now - self.hit > 0.9 and not self.way:  # 改得久的（表格）：一行一行往下看
                bx, by, bw, bh = self.box
                row = (self.lap // 2) % 4
                self.go(bx + bw * (0.78 if self.lap % 2 else 0.24), by + bh * (0.2 + 0.2 * row), 0.95, now)
                self.lap += 1
            if self.way:
                self.p = tuple(m[0] for m in self.motion(now))
                if now >= self.way[1] + self.way[2]:
                    self.p, self.way = (round(self.p[0]), round(self.p[1])), None
            if self.back and now > self.back:
                self.label, self.back = self.name, 0
            if self.gone and now > self.gone:
                self.dim = 0
            self.alpha += (self.dim - self.alpha) * (1 - math.exp(-dt * (5 if self.gone else 10)))
            if abs(self.dim - self.alpha) < 0.01:
                self.alpha = self.dim
            x, y = self.p
            # 标签快超出窗口时翻到左边 / 上面；停着的时候不翻回来，免得标签跳来跳去
            self.flip = x + 32 * S + text_width(self.label) > right - 4 or self.flip and not self.way
            self.up = y + 47 * S > bottom or self.up and not self.way
            self.draw_arrow()
            fx, fy = x - self.tip[0], y - self.tip[1]
            ix, iy = math.floor(fx), math.floor(fy)
            sub = (round((fx - ix) * 8) / 8, round((fy - iy) * 8) / 8) if self.way else (0, 0)
            if not self.way:
                ix, iy = round(fx), round(fy)
            if sub != self.placed:
                self.placed = sub
                self.arrow.blit(self.art, *sub)
            self.arrow.show(ix, iy, self.alpha * fade)
            t = (now - self.hit) / 0.45
            if 0 <= t < 1:
                d = 92 * S
                self.ring.size(d, d)
                r = (0.25 + 0.75 * (1 - (1 - t) ** 3)) * (d - 8 * S)
                self.ring.path(ellipse((d - r) / 2, (d - r) / 2, r), line=int(230 * (1 - t)) << 24 | self.rgb, width=3.2 * S)
                self.ring.show(round(self.at[0] - d / 2), round(self.at[1] - d / 2), fade)
            else:
                self.ring.show(0, 0, 0)
            if self.box:
                m = 5 * S
                if self.box[2:] != self.box_drawn:
                    self.box_drawn = list(self.box[2:])
                    self.boxs.size(self.box[2] + 2 * m, self.box[3] + 2 * m)
                    self.boxs.path(rounded(1.5 * S, 1.5 * S, self.box[2] + 2 * m - 3 * S, self.box[3] + 2 * m - 3 * S, 6 * S),
                                   fill=0x1C000000 | self.rgb, line=0xE6000000 | self.rgb, width=2 * S)
                want = 1 if now < self.box_until else 0
                self.box_a += (want - self.box_a) * (1 - math.exp(-dt * (25 if want else 9)))
                if not want and self.box_a < 0.02:
                    self.boxs.show(0, 0, 0)
                    self.box, self.box_a = None, 0
                else:
                    self.boxs.show(self.box[0] - m, self.box[1] - m, self.box_a * fade)
            return bool(self.way or 0 <= t < 1 or self.back or self.box or self.gone and self.alpha or was != (self.p, self.alpha, self.box_a))

    q = queue.Queue()

    def reader():
        for line in sys.stdin.buffer:
            try:
                q.put(json.loads(line))
            except ValueError:
                pass
        q.put({"c": "eof"})
    threading.Thread(target=reader, daemon=True).start()

    agents, bye, look, right, bottom, fade, hidden = {}, None, 0, 0, 0, 1.0, False
    home = win32gui.GetWindowRect(word)[:2]
    gc.disable()                       # 画面循环里别让垃圾回收卡一下
    ctypes.windll.winmm.timeBeginPeriod(1)
    ctypes.windll.kernel32.SetPriorityClass(c_void_p(-1), 0x8000)  # 略高于普通
    moving, last = True, time.perf_counter()
    while True:
        todo = []
        if moving:
            if dwm.DwmFlush() != 0:    # 跟着屏幕刷新走，每次刷新画一帧
                time.sleep(0.008)
        else:
            try:                       # 都停着就不画，等下一条指令
                todo.append(q.get(timeout=0.05))
            except queue.Empty:
                pass
        now = time.perf_counter()
        dt, last = min(0.05, now - last), now
        while not q.empty():
            todo.append(q.get())
        for m in todo:
            c = m["c"]
            if c in ("bye", "eof"):
                if bye is None:
                    bye = now + (0.9 if c == "bye" else 0)
                    for a in agents.values() if c == "bye" else ():
                        if not a.gone:
                            a.label, a.back, a.dim = a.name + " ✓", 0, 1
                continue
            a = agents.get(m["a"]) or agents.setdefault(m["a"], Agent(m["a"]))
            if c == "leave":
                a.label, a.back, a.gone = a.name + " ✓", 0, now + 0.7
            elif c == "go":
                a.dim = m["dim"]
                if "x" in m:
                    a.go(m["x"], m["y"], m["ms"] / 1000, now)
            elif c == "hit":
                a.hit, a.back, a.busy, a.lap, a.at = now, 0, True, 0, a.p
                a.label = a.name + (" · " + m["text"] if m["text"] else "")
                a.box, a.box_until, a.box_a = m["box"], now + 60, max(a.box_a, 0.3)
            elif c == "off":
                a.box_until = a.box_a = 0
            elif c == "ok":
                if m["box"]:
                    a.box = m["box"]
                a.box_until, a.back, a.busy = now + 0.45, now + 0.8, False
                a.label += " ✓"
        if now > look:  # 跟着 Word 窗口：移动、最小化、被别的窗口盖住都跟着变
            look = now + 0.1
            if not win32gui.IsWindow(word):
                return
            hidden = win32gui.IsIconic(word) or not win32gui.IsWindowVisible(word)
            if not hidden:
                r = win32gui.GetWindowRect(word)
                right, bottom = r[2], r[3]
                if r[:2] != home:
                    for a in agents.values():
                        a.shift(r[0] - home[0], r[1] - home[1])
                    home = r[:2]
                _stack(win32gui, win32con, word, [s.hwnd for k in ("boxs", "ring", "arrow") for a in agents.values() for s in (getattr(a, k),)])
        if bye is not None and now > bye:
            fade = 1 - (now - bye) / 0.4
            if fade <= 0:
                return
        moving = bye is not None
        for a in agents.values():
            moving = a.tick(now, dt, right, bottom, 0 if hidden else fade) or moving
        win32gui.PumpWaitingMessages()


def _wndclass(win32gui):
    wc = win32gui.WNDCLASS()
    wc.lpszClassName = "AutoWordCursor"
    wc.lpfnWndProc = win32gui.DefWindowProc
    return wc


def _stack(win32gui, win32con, word, ours):
    """把鼠标层紧贴在 Word 窗口上面一层：别的程序盖住 Word 时，也盖住鼠标。"""
    top = lambda h: win32gui.GetWindowLong(h, win32con.GWL_EXSTYLE) & win32con.WS_EX_TOPMOST  # noqa: E731
    h, mine = word, set(ours)
    above = []
    for _ in range(len(ours)):
        h = win32gui.GetWindow(h, win32con.GW_HWNDPREV)
        if h not in mine:
            break
        above.append(h)
    if above == ours or not ours:
        return
    prev = win32gui.GetWindow(word, win32con.GW_HWNDPREV)
    while prev in mine:
        prev = win32gui.GetWindow(prev, win32con.GW_HWNDPREV)
    if top(word):
        after = prev or win32con.HWND_TOPMOST
    else:
        after = prev if prev and not top(prev) else win32con.HWND_TOP
    for x in reversed(ours):  # ours 从下到上
        try:
            win32gui.SetWindowPos(x, after, 0, 0, 0, 0, win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE)
        except Exception:
            pass
        after = x


if __name__ == "__main__" and "--serve" in sys.argv:
    try:
        serve(int(sys.argv[-1]))
    except Exception:
        import traceback
        log = os.environ.get("AUTOWORD_CURSOR_LOG")
        if log:
            with open(log, "w", encoding="utf-8") as f:
                f.write(traceback.format_exc())
        raise
