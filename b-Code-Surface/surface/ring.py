"""右键圆环弹出时，在圆环外侧给出 5 个可变的指令候选，拖过去松开即执行。

Solid Edge 的径向菜单是它进程里的 #32770 弹出窗口，直径 = 2×(内半径 + 2×环宽)，按住右键
并移动鼠标、过了注册表 Time Out 毫秒才出现，松开就消失。这里用 WinEvent 钩子盯它显示/隐藏，
用低级鼠标钩子只看不拦：右键松开时光标在哪个候选上就执行哪个，SE 自己的圆环照常取消。
候选不用模型：RULES 给冷启动先验，监听日志里“同环境、同类选择之后执行过”的次数往上加。
钩子回调只记状态，界面和 COM 调用都在 Tk 的轮询里做，避免在 PeekMessage 里重入 Tcl。
"""

import argparse
import ctypes
import json
import math
import signal
import sys
import time
import tkinter as tk
import winreg
from collections import Counter, defaultdict
from ctypes import wintypes
from datetime import datetime
from pathlib import Path

import pythoncom
import win32api
import win32con
import win32gui
import win32process
import win32com.client
from win32com.client import gencache

from surface.listen import FRAMEWORK_TYPELIB, ApplicationHandler, Recorder, connect
from surface.observe import IMPLICIT, SELECT_TOOL, load_type_names

DATA = Path(__file__).resolve().parents[1] / "data"
RADIAL_KEY = r"Software\Siemens\Solid Edge\Version 220\UI\RadialMenu Options"
SLOTS = 5
RULE_PRIOR = 2.0
POLL_MS = 10

# 圆环自带视图类与撤消，日志里出现再多也不当候选。
SKIP = {0, SELECT_TOOL, 32821, 57643}

# 冷启动规则：环境 → 选择类别 → 指令 Id（按优先级）。Id 都在导出表或 IMPLICIT 里。
RULES = {
    "DMPart": {
        "无选择": [10295, 10296, 10307, 10879, 10913],
        "平面": [10311, 10862, 10863, 10295, 40212],
        "圆柱面": [10864, 10311, 10867, 10862, 40212],
        "曲面": [10311, 10862, 10867, 10868, 40212],
        "多面": [10868, 10863, 10865, 10864, 10871],
        "边": [10879, 10673, 45202, 10674, 40212],
        "孔": [10872, 10864, 10311, 10307, 40212],
        "草图元素": [10295, 10296, 40212, 10447, 10930],
    },
}

TYPE_NAMES = {}


def kind(selection):
    """选择集 → 候选表用的类别。selection 形状同 listen 的 selection 事件。"""
    if not selection or not selection.get("count"):
        return "无选择"
    items = selection.get("items") or [{"type": t} for t in selection.get("types", [])]
    names = {TYPE_NAMES.get(item.get("type")) for item in items}
    if names == {"Face"}:
        if selection["count"] > 1:
            return "多面"
        geom = TYPE_NAMES.get(items[0].get("geom"))
        return {"Plane": "平面", "Cylinder": "圆柱面"}.get(geom, "曲面")
    if names == {"Edge"}:
        return "边"
    if "HoleFeatureObject" in names:
        return "孔"
    if all(name and name.endswith("2d") for name in names):
        return "草图元素"
    return "其他"


def load_history(paths):
    """监听日志 → {(环境, 类别): Counter(指令 Id)}，计的是选择之后紧接着执行的命令。"""
    counts = defaultdict(Counter)
    last_selection = None
    for path in paths:
        for line in path.read_text(encoding="utf-8").splitlines():
            if not line.strip():
                continue
            event = json.loads(line)
            if event["event"] == "selection":
                last_selection = event
            elif event["event"] == "before_command" and event["id"] not in SKIP:
                counts[(event["env"], kind(last_selection))][event["id"]] += 1
    return counts


def load_captions(path):
    surface = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {"commands": []}
    captions = {(r["env"], r["id"]): r["caption"] for r in surface["commands"]}
    return lambda env, command_id: captions.get((env, command_id)) or IMPLICIT.get(command_id, "").split("（")[0]


def rank(env, category, history, caption):
    """得分 = 规则先验 + 该类选择后的使用次数。规则第 1 条先验 RULE_PRIOR，往后逐条递减，
    所以一条命令要在同类选择后用过两三次才挤掉规则候选；单次误点不会改变排序。
    该类不足 SLOTS 条时，用同环境“无选择”的规则和全环境历史垫底。"""
    rules = RULES.get(env, {})
    score = Counter()
    for depth, ids in enumerate((rules.get(category, []), rules.get("无选择", []))):
        for position, command_id in enumerate(ids):
            score[command_id] = max(score[command_id], RULE_PRIOR - 0.3 * position - 2 * depth)
    score.update(history.get((env, category), Counter()))
    for (e, _), counts in history.items():
        if e == env:
            for command_id, n in counts.items():
                score[command_id] += 0.001 * n
    ordered = sorted(score, key=lambda i: -score[i])
    return [i for i in ordered if i not in SKIP and caption(env, i)][:SLOTS]


def radial_options():
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RADIAL_KEY) as key:
        return {name: winreg.QueryValueEx(key, name)[0] for name in ("Inner Radius", "Ring Width", "Time Out")}


def set_radial_delay(ms):
    """改 Time Out 即时生效，不用重启 SE。实测出现时刻 ≈ 230ms + Time Out。"""
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RADIAL_KEY, 0, winreg.KEY_SET_VALUE) as key:
        winreg.SetValueEx(key, "Time Out", 0, winreg.REG_DWORD, ms)


class Tracker(Recorder):
    """借 listen 的事件挂接，只缓存最近一次选择集；圆环弹出时 SE 在模态循环里，不现查 COM。"""

    def __init__(self, framework, app):
        super().__init__(framework, app, None, {}, False)
        self.last_selection = None
        self.env = self.environment()

    def write(self, event, **fields):
        if event == "selection":
            self.last_selection = fields
        else:
            self.env = self.environment()


# ---- Win32 钩子：回调里只记状态 ----

user32 = ctypes.WinDLL("user32", use_last_error=True)
LRESULT = ctypes.c_ssize_t
HOOKPROC = ctypes.WINFUNCTYPE(LRESULT, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM)
WINEVENTPROC = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD, wintypes.HWND,
                                  wintypes.LONG, wintypes.LONG, wintypes.DWORD, wintypes.DWORD)
user32.SetWindowsHookExW.argtypes = (ctypes.c_int, HOOKPROC, wintypes.HINSTANCE, wintypes.DWORD)
user32.SetWindowsHookExW.restype = wintypes.HHOOK
user32.CallNextHookEx.argtypes = (wintypes.HHOOK, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM)
user32.CallNextHookEx.restype = LRESULT
user32.SetWinEventHook.argtypes = (wintypes.DWORD, wintypes.DWORD, wintypes.HMODULE, WINEVENTPROC,
                                   wintypes.DWORD, wintypes.DWORD, wintypes.DWORD)
user32.SetWinEventHook.restype = wintypes.HANDLE

WH_MOUSE_LL = 14
WM_RBUTTONUP = 0x0205
EVENT_OBJECT_SHOW, EVENT_OBJECT_HIDE = 0x8002, 0x8003


class MSLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [("pt", wintypes.POINT), ("mouseData", wintypes.DWORD), ("flags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class Hooks:
    """圆环显示/隐藏与右键松开（带松开时的位置），按到达顺序排进 events。悬停位置不靠钩子：
    SetCursorPos 等注入的移动不经过低级钩子，轮询时直接读 GetCursorPos。"""

    def __init__(self, pid, diameter):
        self.diameter = diameter
        self.events = []
        self._mouse = HOOKPROC(self._on_mouse)
        self._winevent = WINEVENTPROC(self._on_winevent)
        self.mouse_hook = user32.SetWindowsHookExW(WH_MOUSE_LL, self._mouse, None, 0)
        self.event_hook = user32.SetWinEventHook(EVENT_OBJECT_SHOW, EVENT_OBJECT_HIDE, None,
                                                 self._winevent, pid, 0, 0)
        if not self.mouse_hook or not self.event_hook:
            raise OSError(ctypes.get_last_error(), "挂钩子失败")
        self.ring = None

    def _on_mouse(self, code, wparam, lparam):
        if code >= 0:
            if wparam == WM_RBUTTONUP:
                point = ctypes.cast(lparam, ctypes.POINTER(MSLLHOOKSTRUCT)).contents.pt
                self.events.append(("up", (point.x, point.y)))
        return user32.CallNextHookEx(None, code, wparam, lparam)

    def _on_winevent(self, hook, event, hwnd, id_object, id_child, thread, at):
        if id_object != 0 or not hwnd:
            return
        if event == EVENT_OBJECT_SHOW and win32gui.GetClassName(hwnd) == "#32770":
            left, top, right, bottom = win32gui.GetWindowRect(hwnd)
            if abs(right - left - self.diameter) <= 4:
                self.ring = hwnd
                self.events.append(("show", ((left + right) // 2, (top + bottom) // 2)))
        elif event == EVENT_OBJECT_HIDE and hwnd == self.ring:
            self.events.append(("hide", None))


# ---- 浮层：圆环外侧一段弧上的 5 块候选 ----

KEY = "#ff00fe"
TILE_FILL, TILE_LINE, TILE_TEXT = "#f2f1ee", "#c9c6be", "#38352f"
HOVER_FILL, HOVER_TEXT = "#38352f", "#fbfaf7"
TILE_W, TILE_H, GAP = 128, 30, 72
ANGLES = (-60, -30, 0, 30, 60)


class Overlay:
    def __init__(self, root, ring_radius):
        self.root = root
        self.radius = ring_radius + GAP
        self.half = self.radius + TILE_W
        size = 2 * self.half
        root.overrideredirect(True)
        root.attributes("-topmost", True, "-transparentcolor", KEY)
        root.geometry(f"{size}x{size}+-20000+-20000")
        self.canvas = tk.Canvas(root, width=size, height=size, bg=KEY, highlightthickness=0)
        self.canvas.pack()
        root.update_idletasks()
        hwnd = int(root.wm_frame(), 16)
        style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
        win32gui.SetWindowLong(hwnd, win32con.GWL_EXSTYLE, style | win32con.WS_EX_TRANSPARENT
                               | win32con.WS_EX_NOACTIVATE | win32con.WS_EX_TOOLWINDOW | win32con.WS_EX_LAYERED)
        self.tiles = []

    def layout(self, center, labels):
        """候选默认排在圆环右侧，贴近屏幕右缘就翻到左侧。返回每块的屏幕矩形。"""
        cx, cy = center
        monitor = win32api.GetMonitorInfo(win32api.MonitorFromPoint(center, win32con.MONITOR_DEFAULTTONEAREST))
        flip = cx + self.radius + TILE_W > monitor["Work"][2]
        rects = []
        for angle in ANGLES[:len(labels)]:
            a = math.radians(180 - angle if flip else angle)
            x, y = cx + self.radius * math.cos(a), cy + self.radius * math.sin(a)
            left = x - TILE_W if flip else x - TILE_H / 2
            rects.append((int(left), int(y - TILE_H / 2), int(left + TILE_W), int(y + TILE_H / 2)))
        return rects

    def show(self, center, labels):
        self.center = center
        self.labels = labels
        self.tiles = self.layout(center, labels)
        self.root.geometry(f"+{center[0] - self.half}+{center[1] - self.half}")
        self.draw(None)

    def hide(self):
        self.tiles = []
        self.canvas.delete("all")
        self.root.geometry("+-20000+-20000")

    def hit(self, point):
        for index, (left, top, right, bottom) in enumerate(self.tiles):
            if left - 6 <= point[0] <= right + 6 and top - 6 <= point[1] <= bottom + 6:
                return index
        return None

    def draw(self, hovered):
        self.hovered = hovered
        self.canvas.delete("all")
        ox, oy = self.center[0] - self.half, self.center[1] - self.half
        for index, ((left, top, right, bottom), label) in enumerate(zip(self.tiles, self.labels)):
            on = index == hovered
            rounded(self.canvas, left - ox, top - oy, right - ox, bottom - oy, TILE_H // 2,
                    fill=HOVER_FILL if on else TILE_FILL, outline=TILE_LINE)
            self.canvas.create_text((left + right) / 2 - ox, (top + bottom) / 2 - oy, text=label,
                                    fill=HOVER_TEXT if on else TILE_TEXT, font=("Microsoft YaHei UI", -14))


def rounded(canvas, x1, y1, x2, y2, r, **style):
    """圆角矩形：四个角各取 8 段圆弧点连成多边形（Tk 画布在 Windows 上没有圆角矩形）。"""
    points = []
    for cx, cy, start in ((x2 - r, y1 + r, -90), (x2 - r, y2 - r, 0), (x1 + r, y2 - r, 90), (x1 + r, y1 + r, 180)):
        for step in range(9):
            a = math.radians(start + step * 90 / 8)
            points += [cx + r * math.cos(a), cy + r * math.sin(a)]
    canvas.create_polygon(points, **style)


class Ring:
    """一次圆环弹出 = 一次会话：show 开始，右键松开或圆环消失后收尾、记一行日志。"""

    def __init__(self, root, app, tracker, hooks, overlay, history, caption, log):
        self.root, self.app, self.tracker, self.hooks, self.overlay = root, app, tracker, hooks, overlay
        self.history, self.caption, self.log = history, caption, log
        self.session = None

    def poll(self):
        pythoncom.PumpWaitingMessages()
        events, self.hooks.events = self.hooks.events, []
        for name, value in events:
            if name == "show":
                self.open(value)
            elif name == "up" and self.session:
                self.close(self.overlay.hit(value))
            elif name == "hide" and self.session:
                # 松开比圆环隐藏先到；没有松开（如按了 Esc）就当忽略
                self.root.after(150, lambda s=self.session: self.session is s and self.close(None))
        if self.session and self.overlay.tiles:
            hovered = self.overlay.hit(win32api.GetCursorPos())
            if hovered != self.overlay.hovered:
                self.overlay.draw(hovered)
        self.root.after(POLL_MS, self.poll)

    def open(self, center):
        env = self.tracker.env
        category = kind(self.tracker.last_selection)
        candidates = rank(env, category, self.history, self.caption)
        self.session = {"t": round(time.time(), 3), "env": env, "kind": category,
                        "selection": self.tracker.last_selection, "candidates": candidates}
        self.overlay.show(center, [self.caption(env, i) for i in candidates])

    def close(self, index):
        session, self.session = self.session, None
        self.overlay.hide()
        chosen = session["candidates"][index] if index is not None else None
        self.log.write(json.dumps({**session, "chosen": chosen}, ensure_ascii=False) + "\n")
        self.log.flush()
        if chosen is not None:
            print(f"{session['kind']} → {chosen} {self.caption(session['env'], chosen)}", flush=True)
            self.root.after(30, lambda: self.run(chosen))

    def run(self, command_id):
        try:
            self.app.StartCommand(command_id)
        except pythoncom.com_error as error:
            print(f"StartCommand({command_id}) 失败: {error}", flush=True)


def solid_edge_pid(app):
    return win32process.GetWindowThreadProcessId(app.hWnd)[1]


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--delay", type=int, help="顺带把圆环 Time Out 改成这么多毫秒（SE 缺省 400）")
    args = parser.parse_args(argv)

    ctypes.windll.shcore.SetProcessDpiAwareness(2)
    if args.delay is not None:
        set_radial_delay(args.delay)
    options = radial_options()
    ring_radius = options["Inner Radius"] + 2 * options["Ring Width"]

    TYPE_NAMES.update(load_type_names())
    caption = load_captions(DATA / "commands.json")
    history = load_history(sorted(DATA.glob("events-*.jsonl")))

    framework = gencache.EnsureModule(*FRAMEWORK_TYPELIB)
    app = win32com.client.GetActiveObject("SolidEdge.Application")
    tracker = Tracker(framework, app)
    app_sink = connect(app.ApplicationEvents, framework.DISEApplicationEvents, ApplicationHandler, recorder=tracker)
    tracker.attach_document()

    root = tk.Tk()
    overlay = Overlay(root, ring_radius)
    hooks = Hooks(solid_edge_pid(app), 2 * ring_radius)
    log_path = DATA / f"ring-{datetime.now():%Y%m%d}.jsonl"
    with log_path.open("a", encoding="utf-8") as log:
        ring = Ring(root, app, tracker, hooks, overlay, history, caption, log)
        print(f"圆环 Time Out {options['Time Out']}ms；按住右键拖到外侧候选上松开即执行  (Ctrl+C 结束)", flush=True)
        root.after(POLL_MS, ring.poll)
        signal.signal(signal.SIGINT, lambda *_: root.quit())
        try:
            root.mainloop()
        except KeyboardInterrupt:
            pass
    del app_sink
    return 0


if __name__ == "__main__":
    sys.exit(main())
