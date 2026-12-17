import tkinter as tk
from tkinter import messagebox
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT
import os
import sys
import re
import time
import random
import threading
import queue
import shutil
import json
import subprocess
from PIL import Image, ImageDraw, ImageGrab
try:
    from PIL import ImageTk
except Exception:
    ImageTk = None
from datetime import datetime
from pathlib import Path
from pynput import mouse, keyboard
import win32gui
import win32ui
import win32con
import ctypes

if sys.platform == "win32":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        pass

BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
os.chdir(BASE_DIR)

OUTPUT_ROOT = os.path.join(BASE_DIR, "输出")
# 每次录制会新建一个独立目录，截图/录像/Word 全部放在同一个文件夹里
SESSION_DIR = OUTPUT_ROOT
SAVE_FOLDER = OUTPUT_ROOT
VIDEO_FOLDER = OUTPUT_ROOT
ERROR_LOG = os.path.join(BASE_DIR, "recorder_error.log")

# 选区尺寸记忆：固定尺寸模式靠它保证每次截图大小一致
SIZE_CFG = os.path.join(BASE_DIR, "选区尺寸.json")


def load_sel_size():
    """返回 (宽, 高, 上次X, 上次Y)；没记录或文件损坏返回 None"""
    try:
        with open(SIZE_CFG, "r", encoding="utf-8") as f:
            d = json.load(f)
        w, h = int(d.get("w", 0)), int(d.get("h", 0))
        x, y = int(d.get("x", 0)), int(d.get("y", 0))
        if w >= 15 and h >= 15:
            return (w, h, x, y)
    except Exception:
        pass
    return None


def save_sel_size(w, h, x=0, y=0):
    try:
        with open(SIZE_CFG, "w", encoding="utf-8") as f:
            f.write(json.dumps({"w": int(w), "h": int(h), "x": int(x), "y": int(y)}))
    except Exception as e:
        try:
            log_error("保存选区尺寸失败：%r" % e)
        except Exception:
            pass

# ---------------- 点击对象识别（控件名 / 本地 OCR 兜底） ----------------
_OCR_ENGINE = None


def _get_ocr_engine():
    """懒加载 Windows 自带 OCR（中文）"""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        try:
            from winsdk.windows.media.ocr import OcrEngine
            from winsdk.windows.globalization import Language
            try:
                _OCR_ENGINE = OcrEngine.try_create_from_language(Language("zh-Hans-CN"))
            except Exception:
                _OCR_ENGINE = None
            if _OCR_ENGINE is None:
                _OCR_ENGINE = OcrEngine.try_create_from_user_profile_languages()
        except Exception:
            _OCR_ENGINE = False
    return _OCR_ENGINE or None


def ocr_image_text(pil_img):
    """对小块截图做本地 OCR，返回识别出的文字"""
    try:
        import asyncio
        import io
        from winsdk.windows.graphics.imaging import BitmapDecoder
        from winsdk.windows.storage.streams import DataWriter, InMemoryRandomAccessStream

        engine = _get_ocr_engine()
        if engine is None:
            return ""
        buf = io.BytesIO()
        pil_img.convert("RGB").save(buf, format="PNG")
        data = buf.getvalue()

        async def run():
            stream = InMemoryRandomAccessStream()
            w = DataWriter(stream.get_output_stream_at(0))
            w.write_bytes(data)
            await w.store_async()
            await w.flush_async()
            stream.seek(0)
            dec = await BitmapDecoder.create_async(stream)
            bmp = await dec.get_software_bitmap_async()
            res = await engine.recognize_async(bmp)
            return [l.text for l in res.lines if l.text and l.text.strip()]

        return "".join(asyncio.run(run()))
    except Exception as e:
        log_error("OCR 识别失败：%r" % e)
        return ""


def clean_click_text(t):
    """把 OCR/控件名清理成适合写进文档的短标签"""
    if not t:
        return ""
    t = re.sub(r"[\s\u3000]+", "", t)           # 中文被识别成“新 建 任 务”，去掉空格
    t = re.sub(r"^[^A-Za-z\u4e00-\u9fa5]+", "", t)   # 去掉开头的图标/数字/符号
    t = re.sub(r"[|丨。，,．.·•|]+$", "", t)
    return t[:24]


# docx 底层是 XML，写入前必须把这些字符清掉：
# NUL、C0 控制符（含 \x0b 垂直制表、\x0c 换页）、DEL、C1 控制符、孤立代理项、零宽字符
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u200b-\u200f\u202a-\u202e\ufeff\ud800-\udfff]")


def xml_safe(s):
    """把任意字符串变成 docx 能接受的文本：去非法控制符、换行转空格、限长"""
    if s is None:
        return ""
    try:
        s = str(s)
    except Exception:
        return ""
    s = _XML_BAD.sub("", s)
    s = s.replace("\r\n", " ").replace("\n", " ").replace("\r", " ").replace("\t", " ")
    return s.strip()



def new_session_dir():
    """每场录制一个独立目录：输出/录制_年月日_时分秒/"""
    global SESSION_DIR, SAVE_FOLDER, VIDEO_FOLDER
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = os.path.join(OUTPUT_ROOT, "录制_" + stamp)
    i = 1
    while os.path.exists(path):
        path = os.path.join(OUTPUT_ROOT, "录制_%s_%d" % (stamp, i))
        i += 1
    os.makedirs(path, exist_ok=True)
    SESSION_DIR = path
    SAVE_FOLDER = path
    VIDEO_FOLDER = path
    return path


os.makedirs(OUTPUT_ROOT, exist_ok=True)


def log_error(msg):
    try:
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


class LocalTextGen:
    template_list = [
        "根据界面指引点击功能按钮，跳转至对应页面。",
        "找到目标选项，点击确认完成该步操作。",
        "修改参数设置，确认配置内容。",
        "打开菜单，展开更多可选功能。",
        "点击保存，使当前设置生效。",
        "在输入框填写需要的信息。",
        "选中文件或路径，加载资源。",
        "切换界面，准备后续操作。",
        "勾选或取消选项，调整功能状态。",
        "完成初始化，进入软件主界面。"
    ]

    @staticmethod
    def get_default():
        return random.choice(LocalTextGen.template_list)


def is_ctrl_pressed():
    return ctypes.windll.user32.GetAsyncKeyState(win32con.VK_CONTROL) & 0x8000 != 0


def capture_active_window():
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd or win32gui.IsIconic(hwnd):
        return None
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    w = right - left
    h = bottom - top
    if w <= 0 or h <= 0:
        return None
    # 只取“客户区”（不含标题栏和边框）：截图干净，坐标也能和屏幕点击点一一对上
    try:
        cw, ch = win32gui.GetClientRect(hwnd)[2:]
        cx0, cy0 = win32gui.ClientToScreen(hwnd, (0, 0))
    except Exception:
        cw, ch, cx0, cy0 = w, h, left, top
    if cw <= 0 or ch <= 0:
        cw, ch, cx0, cy0 = w, h, left, top
    capture_active_window.last_rect = (cx0, cy0)
    # 优先直接抓屏：像素和屏幕严格对齐；窗口被挡住时抓不到内容，再退回 PrintWindow
    try:
        shot = ImageGrab.grab(bbox=(cx0, cy0, cx0 + cw, cy0 + ch))
        g2 = shot.convert("L")
        lo2, hi2 = g2.getextrema()
        if hi2 - lo2 >= 8:
            return shot
    except Exception:
        pass
    hdc = dcObj = cDC = bmp = None
    try:
        hdc = win32gui.GetWindowDC(hwnd)
        dcObj = win32ui.CreateDCFromHandle(hdc)
        cDC = dcObj.CreateCompatibleDC()
        bmp = win32ui.CreateBitmap()
        bmp.CreateCompatibleBitmap(dcObj, w, h)
        cDC.SelectObject(bmp)
        ok = ctypes.windll.user32.PrintWindow(hwnd, cDC.GetSafeHdc(), 3)
        if ok == 0:
            cDC.BitBlt((0, 0), (w, h), dcObj, (0, 0), win32con.SRCCOPY)
        info = bmp.GetInfo()
        bits = bmp.GetBitmapBits(True)
        img = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bits, "raw", "BGRX", 0, 1)
        # PrintWindow 是把客户区内容贴在位图左上角的，裁掉右侧/下方的黑边
        if cw <= img.width and ch <= img.height:
            img = img.crop((0, 0, cw, ch))
        # 纯色/近纯色（黑屏、白屏）判定：按亮度看灰度范围，避免误杀正常彩色截图
        gray = img.convert("L")
        lo, hi = gray.getextrema()
        if hi - lo < 8:
            return None
        return img
    except Exception:
        return None
    finally:
        try:
            if bmp:
                bmp.DeleteObject()
            if cDC:
                cDC.DeleteDC()
            if dcObj:
                dcObj.DeleteDC()
            if hdc:
                win32gui.ReleaseDC(hwnd, hdc)
        except Exception:
            pass


def mark_click(img, cx, cy, radius=24):
    """在截图里把“点在哪”圈出来。
    用琥珀色（#FFC400）+ 白色垫底：白底、深底、红按钮上都看得见；
    纯红圈在红色按钮上会糊掉，所以不用红。坐标为图片内像素坐标。"""
    if img is None:
        return None
    try:
        base = img.convert("RGB")
        x, y = int(round(cx)), int(round(cy))
        r = radius
        if x < -r or y < -r or x > base.width + r or y > base.height + r:
            return base          # 点根本不在这一块画面里，别乱画
        amber = (255, 196, 0, 255)
        layer = Image.new("RGBA", base.size, (0, 0, 0, 0))
        d = ImageDraw.Draw(layer)
        # 白色描边垫底，保证在浅色背景上也有轮廓
        d.ellipse((x - r, y - r, x + r, y + r), outline=(255, 255, 255, 245), width=11)
        d.ellipse((x - r, y - r, x + r, y + r), outline=amber, width=7)
        # 四向短线，指向更明确
        for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            d.line((x + dx * (r + 4), y + dy * (r + 4),
                    x + dx * (r + 13), y + dy * (r + 13)),
                   fill=(255, 255, 255, 235), width=7)
            d.line((x + dx * (r + 4), y + dy * (r + 4),
                    x + dx * (r + 13), y + dy * (r + 13)), fill=amber, width=3)
        # 中心点
        d.ellipse((x - 6, y - 6, x + 6, y + 6), fill=(255, 255, 255, 255))
        d.ellipse((x - 4, y - 4, x + 4, y + 4), fill=amber)
        return Image.alpha_composite(base.convert("RGBA"), layer).convert("RGB")
    except Exception as e:
        log_error("点击标注失败：%r" % e)
        return img


class ShortcutWatcher:
    """只监听组合键（Ctrl/Alt/Win + 其他键），普通打字一律不采集"""

    MODS = {"Ctrl", "Alt", "Shift", "Win"}

    def __init__(self, on_shortcut, on_stop_key=None, on_finish_key=None, on_esc_key=None,
                 on_note_key=None):
        self.on_shortcut = on_shortcut
        self.on_stop_key = on_stop_key
        self.on_finish_key = on_finish_key
        self.on_esc_key = on_esc_key
        self.on_note_key = on_note_key
        self.down = set()
        self.listener = None
        self._last = (None, 0.0)

    def start(self):
        self.listener = keyboard.Listener(on_press=self._press, on_release=self._release)
        self.listener.start()

    def stop(self):
        if self.listener:
            try:
                self.listener.stop()
            except Exception:
                pass
            self.listener = None
        self.down.clear()

    @staticmethod
    def _name(key):
        if isinstance(key, keyboard.KeyCode):
            ch = getattr(key, "char", None)
            return ch.upper() if ch else None
        raw = str(key).split(".")[-1]
        m = {
            "ctrl_l": "Ctrl", "ctrl_r": "Ctrl",
            "alt_l": "Alt", "alt_r": "Alt", "alt_gr": "Alt",
            "shift": "Shift", "shift_l": "Shift", "shift_r": "Shift",
            "cmd": "Win", "cmd_l": "Win", "cmd_r": "Win",
            "enter": "Enter", "tab": "Tab", "esc": "Esc", "space": "Space",
            "backspace": "Backspace", "delete": "Delete", "insert": "Insert",
            "home": "Home", "end": "End", "page_up": "PageUp", "page_down": "PageDown",
            "up": "Up", "down": "Down", "left": "Left", "right": "Right",
            "print_screen": "PrintScreen", "caps_lock": "CapsLock", "menu": "Menu"
        }
        if raw in m:
            return m[raw]
        if raw.startswith("f") and raw[1:].isdigit():
            return raw.upper()
        return None

    def _press(self, key):
        name = self._name(key)
        if not name:
            return
        if name == "F9" and self.on_stop_key:
            try:
                self.on_stop_key()
            except Exception:
                pass
            return
        if name == "F10" and self.on_finish_key:
            try:
                self.on_finish_key()
            except Exception:
                pass
            return
        if name == "F8" and self.on_note_key:
            try:
                self.on_note_key()
            except Exception:
                pass
            return
        if name == "Esc" and self.on_esc_key:
            try:
                self.on_esc_key()
            except Exception:
                pass
        if name in self.MODS:
            self.down.add(name)
            return
        if name in self.down:
            return  # 长按自动重复，只记一次
        self.down.add(name)
        mods = [m for m in ("Ctrl", "Alt", "Shift", "Win") if m in self.down]
        # 必须有 Ctrl/Alt/Win 才算快捷键；只有 Shift 是普通大写输入，不算
        if not any(m in ("Ctrl", "Alt", "Win") for m in mods):
            return
        if not self.on_shortcut:
            return
        combo = "+".join(mods + [name])
        now = time.time()
        if combo == self._last[0] and now - self._last[1] < 0.3:
            return
        self._last = (combo, now)
        try:
            self.on_shortcut(combo)
        except Exception:
            pass

    def _release(self, key):
        name = self._name(key)
        if name:
            self.down.discard(name)


class RegionSelector:
    """全屏框选遮罩。

    - 常用比例：自由 / 16:9 / 4:3 / 1:1 / 9:16 / 3:4 / 21:9
    - 自由缩放：拖选框的边或角即可改大小（此时不勾“固定尺寸”）
    - 移动位置：框内按住拖动
    - 固定尺寸：勾上后尺寸被记住（存 选区尺寸.json），之后每次框选同尺寸，只能移动
    - 回车 / 双击框内 / 点“确定”提交，Esc / 点“取消”放弃
    """

    RATIOS = [("自由", 0.0), ("16:9", 16 / 9), ("4:3", 4 / 3), ("1:1", 1.0),
              ("9:16", 9 / 16), ("3:4", 3 / 4), ("21:9", 21 / 9)]
    HIT = 7          # 边缘感应范围
    CURSORS = {"n": "sb_v_double_arrow", "s": "sb_v_double_arrow",
               "e": "sb_h_double_arrow", "w": "sb_h_double_arrow",
               "nw": "size_nw_se", "se": "size_nw_se",
               "ne": "size_ne_sw", "sw": "size_ne_sw"}

    def __init__(self):
        self.root = tk.Toplevel()
        self.root.withdraw()
        self.root.attributes("-fullscreen", True)
        self.root.attributes("-alpha", 0.3)
        self.root.attributes("-topmost", True)
        self.root.overrideredirect(True)
        self.canvas = tk.Canvas(self.root, bg="gray", cursor="cross", highlightthickness=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)

        self.sw = self.root.winfo_screenwidth()
        self.sh = self.root.winfo_screenheight()

        self.start_x = None
        self.start_y = None
        self.rect = None
        self.lbl = None
        self.lbl_bg = None
        self.handles = []
        self.sel = None
        self.bbox = None
        self.mode = None           # None / "new" / "move" / "resize"
        self.handle = None
        self.box0 = None
        self.ratio = 0.0
        self.ratio_name = "自由"
        self._move_off = (0, 0)
        self._last_click = 0.0
        self._tb_off = (0, 0)
        self._bwins = []          # 选区外围的实红边框（不透明，跟手移动）
        self._bwin = None

        saved = load_sel_size()
        self.fixed = (saved[0], saved[1]) if saved else None
        self.lock_var = tk.BooleanVar(value=bool(saved))
        self._last_pos = (saved[2], saved[3]) if saved else None

        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.canvas.bind("<Motion>", self.on_motion)
        self.root.bind("<Escape>", self.cancel)
        self.root.bind("<Return>", lambda e: self._accept())
        self.root.bind("<KP_Enter>", lambda e: self._accept())
        self.root.bind_all("<Escape>", self.cancel)

        self.root.deiconify()
        self.root.lift()
        try:
            self.root.focus_force()
        except Exception:
            pass

        self._build_toolbar()
        self._draw_hint()
        self._place_initial()

        self._born = time.time()
        self.root.after(1000, self._watchdog)

    # ---------- 初始框 ----------
    def _place_initial(self):
        if not self.fixed or not self.lock_var.get():
            return
        w, h = self.fixed
        if self._last_pos:
            x = max(0, min(self.sw - w, self._last_pos[0]))
            y = max(0, min(self.sh - h, self._last_pos[1]))
        else:
            x = max(0, (self.sw - w) // 2)
            y = max(0, (self.sh - h) // 2)
        self.sel = (x, y, x + w, y + h)
        self._paint(self.sel)
        self.canvas.delete("hint")
        self.canvas.create_text(self.sw // 2, 74, text="拖动框内移动位置 · 回车确认",
                                fill="#ffffff", font=("Microsoft YaHei", 14, "bold"), tags="hint")

    # ---------- 工具条 ----------
    def _build_toolbar(self):
        t = tk.Toplevel(self.root)
        t.overrideredirect(True)
        t.attributes("-topmost", True)
        t.configure(bg="#1f1f1f")
        wrap = tk.Frame(t, bg="#1f1f1f", padx=10, pady=6)
        wrap.pack()

        tk.Label(wrap, text="比例", fg="#9a9a9a", bg="#1f1f1f",
                 font=("Microsoft YaHei", 9)).pack(side="left", padx=(0, 6))
        self._btns = {}
        for name, r in self.RATIOS:
            b = tk.Button(wrap, text=name, command=lambda n=name, rr=r: self._set_ratio(n, rr),
                          bg="#333333", fg="#e8e8e8", activebackground="#c62828",
                          activeforeground="#ffffff", relief="flat", bd=0,
                          padx=9, pady=3, cursor="hand2", font=("Microsoft YaHei", 9))
            b.pack(side="left", padx=2)
            self._btns[name] = b

        tk.Frame(wrap, bg="#3d3d3d", width=1).pack(side="left", fill="y", padx=8)

        self.lock_chk = tk.Checkbutton(
            wrap, text="固定尺寸", variable=self.lock_var, command=self._toggle_lock,
            bg="#1f1f1f", fg="#7CFC9E", activebackground="#1f1f1f", activeforeground="#7CFC9E",
            selectcolor="#1f1f1f", bd=0, highlightthickness=0, cursor="hand2",
            font=("Microsoft YaHei", 9, "bold"))
        self.lock_chk.pack(side="left", padx=(0, 8))

        self.w_var = tk.StringVar()
        self.h_var = tk.StringVar()
        for var, label in ((self.w_var, "宽"), (self.h_var, "高")):
            tk.Label(wrap, text=label, fg="#9a9a9a", bg="#1f1f1f",
                     font=("Microsoft YaHei", 9)).pack(side="left")
            e = tk.Entry(wrap, textvariable=var, width=5, bg="#2b2b2b", fg="#ffffff",
                         insertbackground="#ffffff", relief="flat", justify="center",
                         font=("Microsoft YaHei", 9))
            e.pack(side="left", padx=(2, 8))
            e.bind("<Return>", lambda ev: self._apply_wh())
        tk.Button(wrap, text="应用", command=self._apply_wh, bg="#3a3a3a", fg="#dddddd",
                  activebackground="#4a4a4a", activeforeground="#ffffff", relief="flat",
                  bd=0, padx=10, pady=3, cursor="hand2",
                  font=("Microsoft YaHei", 9)).pack(side="left", padx=(0, 8))

        tk.Frame(wrap, bg="#3d3d3d", width=1).pack(side="left", fill="y", padx=4)

        hint = tk.Label(wrap, text="框内拖动移动 · 拖边角改大小 · 回车确认",
                        fg="#7fb8d8", bg="#1f1f1f", font=("Microsoft YaHei", 9))
        hint.pack(side="left", padx=(8, 10))

        ok = tk.Button(wrap, text="确定", command=self._accept, bg="#c62828", fg="#ffffff",
                       activebackground="#e53935", activeforeground="#ffffff", relief="flat",
                       bd=0, padx=14, pady=3, cursor="hand2",
                       font=("Microsoft YaHei", 9, "bold"))
        ok.pack(side="left", padx=(0, 4))
        no = tk.Button(wrap, text="取消", command=self.cancel, bg="#3a3a3a", fg="#dddddd",
                       activebackground="#4a4a4a", activeforeground="#ffffff", relief="flat",
                       bd=0, padx=14, pady=3, cursor="hand2", font=("Microsoft YaHei", 9))
        no.pack(side="left")

        t.update_idletasks()
        w = t.winfo_reqwidth()
        t.geometry("%dx%d+%d+%d" % (w, t.winfo_reqheight(), max(0, (self.sw - w) // 2), 14))
        t.deiconify()
        t.lift()
        self.toolbar = t

        def tb_press(e):
            self._tb_off = (e.x_root - t.winfo_x(), e.y_root - t.winfo_y())

        def tb_drag(e):
            t.geometry("+%d+%d" % (e.x_root - self._tb_off[0], e.y_root - self._tb_off[1]))

        for wdg in (t, wrap, hint):
            wdg.bind("<ButtonPress-1>", tb_press)
            wdg.bind("<B1-Motion>", tb_drag)

        self._refresh_btns()
        self._sync_entries()

    def _refresh_btns(self):
        for name, b in self._btns.items():
            if name == self.ratio_name:
                b.configure(bg="#c62828", fg="#ffffff")
            else:
                b.configure(bg="#333333", fg="#e8e8e8")

    def _sync_entries(self):
        if self.sel:
            self.w_var.set(str(int(self.sel[2] - self.sel[0])))
            self.h_var.set(str(int(self.sel[3] - self.sel[1])))
        elif self.fixed:
            self.w_var.set(str(int(self.fixed[0])))
            self.h_var.set(str(int(self.fixed[1])))

    def _set_ratio(self, name, ratio):
        self.ratio_name = name
        self.ratio = ratio
        self._refresh_btns()
        if not ratio:
            self._sync_entries()
            if self.sel:
                self._paint(self.sel)
            return
        if self.sel:
            w = self.sel[2] - self.sel[0]
        elif self.fixed:
            w = self.fixed[0]
        else:
            w = min(self.sw, 960)
        h = int(round(w / ratio))
        if h > self.sh:
            h = self.sh
            w = int(round(h * ratio))
        x = self.sel[0] if self.sel else max(0, (self.sw - w) // 2)
        y = self.sel[1] if self.sel else max(0, (self.sh - h) // 2)
        self.sel = self._box_at(x, y, w, h)
        self._paint(self.sel)
        self._sync_entries()

    def _toggle_lock(self):
        if self.lock_var.get():
            if self.sel:
                self.fixed = (self.sel[2] - self.sel[0], self.sel[3] - self.sel[1])
            elif self.fixed:
                self.sel = self._box_at(max(0, (self.sw - self.fixed[0]) // 2),
                                        max(0, (self.sh - self.fixed[1]) // 2),
                                        self.fixed[0], self.fixed[1])
            else:
                self.lock_var.set(False)
                messagebox.showinfo("提示", "先拖一个框出来，再勾“固定尺寸”。", parent=self.root)
                return
        if self.sel:
            self._paint(self.sel)

    def _apply_wh(self):
        try:
            w = int(float(self.w_var.get().strip()))
            h = int(float(self.h_var.get().strip()))
        except Exception:
            messagebox.showwarning("提示", "宽高要填数字。", parent=self.root)
            return
        w = max(15, min(self.sw, w))
        h = max(15, min(self.sh, h))
        self.fixed = (w, h)
        self.lock_var.set(True)
        x = self.sel[0] if self.sel else max(0, (self.sw - w) // 2)
        y = self.sel[1] if self.sel else max(0, (self.sh - h) // 2)
        self.sel = self._box_at(x, y, w, h)
        self._match_ratio_name()
        self.canvas.delete("hint")
        self._paint(self.sel)
        self._sync_entries()

    def _match_ratio_name(self):
        """宽高正好符合某个预设时，把比例按钮高亮上"""
        self.ratio = 0.0
        self.ratio_name = "自由"
        if not self.sel:
            self._refresh_btns()
            return
        w = self.sel[2] - self.sel[0]
        h = max(1, self.sel[3] - self.sel[1])
        r = w / h
        for name, rr in self.RATIOS:
            if rr and abs(r - rr) < 0.02:
                self.ratio, self.ratio_name = rr, name
                break
        self._refresh_btns()

    def _draw_hint(self):
        cx, cy = self.sw // 2, self.sh // 2
        self.canvas.create_text(cx, cy - 34, text="拖动鼠标框选要截取的区域",
                                fill="#ffffff", font=("Microsoft YaHei", 22, "bold"), tags="hint")
        self.canvas.create_text(cx, cy + 6,
                                text="拖边角可自由改大小 · 勾“固定尺寸”后每次截图大小一致",
                                fill="#d8d8d8", font=("Microsoft YaHei", 12), tags="hint")

    # ---------- 几何 ----------
    def _fit_ratio(self, x1, y1, x2, y2):
        if not self.ratio:
            return max(0, min(self.sw, x2)), max(0, min(self.sh, y2))
        dx = 1 if x2 >= x1 else -1
        dy = 1 if y2 >= y1 else -1
        w = abs(x2 - x1)
        h = abs(y2 - y1)
        if w / self.ratio >= h:
            h = w / self.ratio
        else:
            w = h * self.ratio
        max_w = (self.sw - x1) if dx > 0 else x1
        max_h = (self.sh - y1) if dy > 0 else y1
        if w > max_w:
            w = max_w
            h = w / self.ratio
        if h > max_h:
            h = max_h
            w = h * self.ratio
        return int(x1 + dx * w), int(y1 + dy * h)

    def _norm(self, x1, y1, x2, y2):
        return min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2)

    def _box_at(self, x, y, w, h):
        w = max(15, min(self.sw, int(w)))
        h = max(15, min(self.sh, int(h)))
        x = max(0, min(self.sw - w, int(x)))
        y = max(0, min(self.sh - h, int(y)))
        return (x, y, x + w, y + h)

    def _clamp_box(self, box):
        x1, y1, x2, y2 = [int(v) for v in box]
        w, h = max(15, x2 - x1), max(15, y2 - y1)
        if w > self.sw:
            w = self.sw
        if h > self.sh:
            h = self.sh
        x1 = max(0, min(self.sw - w, x1))
        y1 = max(0, min(self.sh - h, y1))
        return (x1, y1, x1 + w, y1 + h)

    def _handle_at(self, x, y):
        """判断光标是否落在选框的边/角上，返回 n/s/e/w/nw/ne/sw/se"""
        if not self.sel or self.lock_var.get():
            return None
        x1, y1, x2, y2 = self.sel
        t = self.HIT
        if not (x1 - t <= x <= x2 + t and y1 - t <= y <= y2 + t):
            return None
        near_l, near_r = abs(x - x1) <= t, abs(x - x2) <= t
        near_t, near_b = abs(y - y1) <= t, abs(y - y2) <= t
        v = "n" if near_t else ("s" if near_b else "")
        hz = "w" if near_l else ("e" if near_r else "")
        if v and hz:
            return v + hz
        if v:
            return v
        if hz:
            return hz
        return None

    def _resize_to(self, handle, mx, my):
        x1, y1, x2, y2 = self.box0
        cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
        w0, h0 = x2 - x1, y2 - y1
        if handle in ("nw", "ne", "sw", "se"):
            ax = x1 if "e" in handle else x2          # 锚点：对角
            ay = y1 if "s" in handle else y2
            w, h = abs(mx - ax), abs(my - ay)
            if self.ratio:
                if w / self.ratio >= h:
                    h = w / self.ratio
                else:
                    w = h * self.ratio
            w, h = max(15, w), max(15, h)
            nx1, nx2 = (ax, ax + w) if "e" in handle else (ax - w, ax)
            ny1, ny2 = (ay, ay + h) if "s" in handle else (ay - h, ay)
            return self._clamp_box((nx1, ny1, nx2, ny2))
        if handle in ("e", "w"):
            w = abs(mx - (x1 if handle == "e" else x2))
            h = w / self.ratio if self.ratio else h0
            w, h = max(15, w), max(15, h)
            nx1, nx2 = (x1, x1 + w) if handle == "e" else (x2 - w, x2)
            ny1, ny2 = cy - h / 2, cy + h / 2
            return self._clamp_box((nx1, ny1, nx2, ny2))
        h = abs(my - (y1 if handle == "s" else y2))
        w = h * self.ratio if self.ratio else w0
        h, w = max(15, h), max(15, w)
        ny1, ny2 = (y1, y1 + h) if handle == "s" else (y2 - h, y2)
        nx1, nx2 = cx - w / 2, cx + w / 2
        return self._clamp_box((nx1, ny1, nx2, ny2))

    # ---------- 绘制 ----------
    def _paint(self, box):
        if not box:
            return
        x1, y1, x2, y2 = box
        if self.rect is None:
            self.rect = self.canvas.create_rectangle(x1, y1, x2, y2, outline="#ff2222",
                                                     width=3, tags="sel")
        else:
            self.canvas.coords(self.rect, x1, y1, x2, y2)

        txt = "%d × %d" % (x2 - x1, y2 - y1)
        if self.ratio:
            txt += "   %s" % self.ratio_name
        if self.lock_var.get():
            txt += "   已固定"
        if self.lbl is None:
            self.lbl_bg = self.canvas.create_rectangle(0, 0, 0, 0, fill="#000000",
                                                       outline="", tags="sel")
            self.lbl = self.canvas.create_text(0, 0, text=txt, fill="#ffffff",
                                               font=("Microsoft YaHei", 10, "bold"), tags="sel")
        else:
            self.canvas.itemconfigure(self.lbl, text=txt)
        tw = max(84, len(txt) * 8)
        lx = x1 + 2
        ly = y1 - 20 if y1 > 26 else y1 + 4
        self.canvas.coords(self.lbl_bg, lx, ly, lx + tw, ly + 18)
        self.canvas.coords(self.lbl, lx + tw / 2, ly + 9)
        self._draw_handles(box)
        self._update_border(box)
        self.canvas.tag_raise("sel")

    # ---------- 选区外围的实红边框 ----------
    def _ensure_border(self):
        """一个透明底窗口，只画一圈实红边框。
        遮罩整体是半透明的，光在画布上画红框会变成淡粉色，几乎看不清；
        这个窗口把背景色设成透明色（同时鼠标穿透），只留下 4px 的红边。"""
        if getattr(self, "_bwin", None) is not None:
            return
        try:
            w = tk.Toplevel(self.root)
            w.overrideredirect(True)
            w.attributes("-topmost", True)
            key = "#0b0b0b"
            try:
                w.attributes("-transparentcolor", key)
            except Exception:
                pass
            w.configure(bg=key)
            c = tk.Canvas(w, bg=key, highlightthickness=0, bd=0)
            c.pack(fill=tk.BOTH, expand=True)
            self._bwin = w
            self._bcanvas = c
            self._brect = c.create_rectangle(0, 0, 1, 1, outline="#ff1e1e", width=4)
            self._bhandles = [c.create_rectangle(0, 0, 1, 1, fill="#ffffff",
                                                 outline="#ff1e1e", width=1)
                              for _ in range(8)]
            w.geometry("1x1+-200+-200")
            w.deiconify()
            self._click_through_win(w)
        except Exception:
            self._bwin = None

    @staticmethod
    def _click_through_win(win):
        """整窗鼠标穿透：边框压在选区外沿，不穿透的话贴边拖拽会被它吞掉"""
        try:
            user32 = ctypes.windll.user32
            hwnd = user32.GetAncestor(win.winfo_id(), 2) or win.winfo_id()
            style = user32.GetWindowLongW(hwnd, -20)
            user32.SetWindowLongW(hwnd, -20,
                                  style | 0x00000020 | 0x08000000 | 0x00000080)
        except Exception:
            pass

    def _update_border(self, box):
        if not box:
            self._hide_border()
            return
        self._ensure_border()
        if getattr(self, "_bwin", None) is None:
            return
        x1, y1, x2, y2 = box
        t = 4
        ax, ay = int(x1 - t), int(y1 - t)
        w, h = int((x2 - x1) + 2 * t), int((y2 - y1) + 2 * t)
        if w < 4 or h < 4:
            self._hide_border()
            return
        try:
            self._bwin.geometry("%dx%d+%d+%d" % (w, h, ax, ay))
            self._bcanvas.config(width=w, height=h)
            self._bcanvas.coords(self._brect, 1, 1, w - 1, h - 1)
            # 手柄也画在这一层，白底实红边才不会发虚
            show = (not self.lock_var.get())
            pts = [(0, 0), (w / 2, 0), (w, 0), (0, h / 2),
                   (w, h / 2), (0, h), (w / 2, h), (w, h)]
            for item, (px, py) in zip(self._bhandles, pts):
                if show:
                    r = 3
                    self._bcanvas.coords(item, px - r, py - r, px + r, py + r)
                else:
                    self._bcanvas.coords(item, 0, 0, 0, 0)
            self._bwin.lift()
            # Tk 每次改几何都会重设扩展样式，穿透位必须每次补回来
            self._click_through_win(self._bwin)
        except Exception:
            pass

    def _hide_border(self):
        if getattr(self, "_bwin", None) is not None:
            try:
                self._bwin.geometry("1x1+-200+-200")
            except Exception:
                pass

    def _destroy_border(self):
        if getattr(self, "_bwin", None) is not None:
            try:
                self._bwin.destroy()
            except Exception:
                pass
        self._bwin = None
        self._bcanvas = None

    def _draw_handles(self, box):
        """四角四边的小方块，用来拖动改大小；固定尺寸时不显示（避免误改）"""
        for h in self.handles:
            self.canvas.delete(h)
        self.handles = []
        if self.lock_var.get():
            return
        x1, y1, x2, y2 = box
        if x2 - x1 < 24 or y2 - y1 < 24:
            return
        cx, cy = (x1 + x2) / 2, (y1 + y2) / 2
        s = 4
        pts = [(x1, y1), (cx, y1), (x2, y1), (x2, cy), (x2, y2), (cx, y2), (x1, y2), (x1, cy)]
        for (px, py) in pts:
            self.handles.append(self.canvas.create_rectangle(
                px - s, py - s, px + s, py + s, fill="#ffffff", outline="#ff2222",
                width=1, tags="sel"))

    def _clear_sel(self):
        self.canvas.delete("sel")
        self.rect = self.lbl = self.lbl_bg = None
        self.handles = []
        self.sel = None
        self._hide_border()

    # ---------- 鼠标 ----------
    def on_motion(self, event):
        if self.mode:
            return
        h = self._handle_at(event.x, event.y)
        want = self.CURSORS.get(h, "fleur" if self._inside(event.x, event.y) else "cross")
        try:
            self.canvas.config(cursor=want)
        except Exception:
            pass

    def _inside(self, x, y):
        if not self.sel:
            return False
        x1, y1, x2, y2 = self.sel
        return x1 <= x <= x2 and y1 <= y <= y2

    def on_press(self, event):
        x, y = event.x, event.y
        h = self._handle_at(x, y)
        if h:                                        # 拖边角＝改大小
            self.mode = "resize"
            self.handle = h
            self.box0 = self.sel
            self._last_click = 0.0
            self.canvas.delete("hint")
            self._paint(self.sel)
            return
        if self.sel:
            x1, y1, x2, y2 = self.sel
            inside = x1 <= x <= x2 and y1 <= y <= y2
            now = time.time()
            if inside and now - self._last_click < 0.35:     # 双击框内＝确认
                self._accept()
                return
            self._last_click = now
            if inside:                                       # 框内按住＝移动
                self.mode = "move"
                self._move_off = (x - x1, y - y1)
                self.canvas.config(cursor="fleur")
                self.canvas.delete("hint")
                return
        if self.lock_var.get() and self.fixed:      # 固定尺寸：框外按下只是换位置
            self.mode = "move"
            self._move_off = (0, 0)
            self.sel = self._box_at(x, y, self.fixed[0], self.fixed[1])
            self.canvas.config(cursor="fleur")
            self.canvas.delete("hint")
            self._paint(self.sel)
            return
        self.mode = "new"                            # 自由框选
        self.start_x, self.start_y = x, y
        self._clear_sel()
        self.canvas.delete("hint")
        self._paint((x, y, x + 1, y + 1))

    def on_drag(self, event):
        if self.mode == "resize" and self.sel:
            self.sel = self._resize_to(self.handle, event.x, event.y)
            self._paint(self.sel)
            self._sync_entries()
        elif self.mode == "move" and self.sel:
            w = self.sel[2] - self.sel[0]
            h = self.sel[3] - self.sel[1]
            self.sel = self._box_at(event.x - self._move_off[0], event.y - self._move_off[1], w, h)
            self._paint(self.sel)
        elif self.mode == "new" and self.start_x is not None:
            ex, ey = self._fit_ratio(self.start_x, self.start_y, event.x, event.y)
            self._paint(self._norm(self.start_x, self.start_y, ex, ey))

    def on_release(self, event):
        if self.mode == "resize":
            self.mode = None
            self.handle = None
            self._sync_entries()
            self.canvas.config(cursor="cross")
            return
        if self.mode == "move":
            self.mode = None
            self.canvas.config(cursor="cross")
            self._sync_entries()
            return
        if self.mode != "new" or self.start_x is None:
            return
        ex, ey = self._fit_ratio(self.start_x, self.start_y, event.x, event.y)
        box = self._norm(self.start_x, self.start_y, ex, ey)
        self.start_x = self.start_y = None
        self.mode = None
        w = box[2] - box[0]
        h = box[3] - box[1]
        if w < 15 or h < 15:
            self._clear_sel()
            self.canvas.create_text(box[0], box[1], text="框太小了，重新拖一个",
                                    fill="#ffcc00", font=("Microsoft YaHei", 11), tags="hint")
            return
        self.sel = box
        if self.lock_var.get():
            self.fixed = (w, h)
        self._paint(self.sel)
        self._sync_entries()

    # ---------- 结束 ----------
    def _accept(self, event=None):
        if self.sel:
            self.bbox = tuple(int(v) for v in self.sel)
            w = self.bbox[2] - self.bbox[0]
            h = self.bbox[3] - self.bbox[1]
            save_sel_size(w, h, self.bbox[0], self.bbox[1])
        else:
            self.bbox = None
        self._close()

    def cancel(self, event=None):
        self.bbox = None
        self._close()

    def _close(self):
        try:
            self.root.unbind_all("<Escape>")
        except Exception:
            pass
        self._destroy_border()
        for w in (getattr(self, "toolbar", None), self.root):
            try:
                if w is not None:
                    w.destroy()
            except Exception:
                pass

    def _watchdog(self):
        try:
            if not self.root.winfo_exists():
                return
        except Exception:
            return
        if self.start_x is not None or self.sel or time.time() - self._born < 25:
            try:
                self.root.after(1000, self._watchdog)
            except Exception:
                pass
            return
        self.cancel()

    def get_bbox(self):
        try:
            self.root.wait_window()
        except Exception:
            pass
        return self.bbox

    def get_image(self):
        bbox = self.get_bbox()
        if bbox is None:
            return None
        try:
            return ImageGrab.grab(bbox=bbox)
        except Exception:
            return None


class ClipRecorder:
    """区域视频片段录制器：视频帧 + 麦克风音频，结束自动合成 mp4"""

    def __init__(self, bbox, fps=10, with_audio=True, audio_source="mic"):
        self.bbox = bbox
        self.fps = max(4, int(fps))
        self.with_audio = with_audio
        self.audio_source = audio_source if with_audio else "none"
        self.audio_error = None
        self.audio_source_used = ""
        self.tracks = []
        self._pa = None
        self.audio_thread = None
        self.audio_threads = []
        self.running = False
        self.thread = None
        self.audio_chunks = []
        self.audio_rate = 44100
        self.start_time = 0.0
        self.duration = 0.0
        self.frames_written = 0
        self.tmp_video = None
        self.keyframe = None
        self.error = None

    def start(self, tag):
        x1, y1, x2, y2 = self.bbox
        w = (x2 - x1) // 2 * 2
        h = (y2 - y1) // 2 * 2
        if w < 16 or h < 16:
            self.error = "录制区域太小"
            return False
        self.tmp_video = os.path.join(VIDEO_FOLDER, "clip_%s_tmp.mp4" % tag)
        self.start_time = time.time()
        self.running = True
        self.thread = threading.Thread(target=self._video_loop, args=(w, h), daemon=True)
        self.thread.start()
        if self.with_audio:
            self._start_audio()
        return True

    def _video_loop(self, w, h):
        import cv2
        import numpy as np
        writer = None
        try:
            writer = cv2.VideoWriter(self.tmp_video, cv2.VideoWriter_fourcc(*"mp4v"), self.fps, (w, h))
            if not writer.isOpened():
                # 个别环境不支持 mp4v，退到 avc1 再试一次
                writer = cv2.VideoWriter(self.tmp_video, cv2.VideoWriter_fourcc(*"avc1"), self.fps, (w, h))
            if not writer.isOpened():
                self.error = "视频写入器初始化失败（当前环境缺少 mp4 编码器）"
                return
            interval = 1.0 / self.fps
            first = True
            x1, y1, x2, y2 = self.bbox
            while self.running:
                t0 = time.time()
                frame = ImageGrab.grab(bbox=(x1, y1, x1 + w, y1 + h))
                if first:
                    self.keyframe = frame.copy()
                    first = False
                writer.write(np.array(frame)[:, :, ::-1])
                self.frames_written += 1
                rest = interval - (time.time() - t0)
                if rest > 0:
                    time.sleep(rest)
        except Exception as e:
            self.error = "录制异常：%r" % e
        finally:
            try:
                if writer is not None:
                    writer.release()
            except Exception:
                pass

    def _start_audio(self):
        """按选定来源录音：mic=麦克风，system=电脑正在播放的声音，both=两路都录"""
        import pyaudiowpatch as pa
        import numpy as np
        self._pa = None
        self.tracks = []
        try:
            p = pa.PyAudio()
            self._pa = p
            devices = []
            if self.audio_source in ("mic", "both"):
                try:
                    devices.append(("麦克风", p.get_default_input_device_info()))
                except Exception as e:
                    log_error("麦克风不可用：%r" % e)
            if self.audio_source in ("system", "both"):
                try:
                    devices.append(("电脑声音", p.get_default_wasapi_loopback()))
                except Exception as e:
                    log_error("录制电脑声音不可用：%r" % e)

            if not devices:
                self.with_audio = False
                self.audio_error = "没有找到可用的录音设备（麦克风或扬声器）"
                return

            for label, info in devices:
                ch = max(1, min(2, int(info.get("maxInputChannels") or 1)))
                rate = int(info.get("defaultSampleRate") or 44100)
                st = p.open(format=pa.paFloat32, channels=ch, rate=rate, input=True,
                            frames_per_buffer=1024, input_device_index=info["index"])
                self.tracks.append({"label": label, "stream": st, "channels": ch,
                                    "rate": rate, "chunks": []})
            self.audio_source_used = "、".join(t["label"] for t in self.tracks)

            # 每路设备一个独立线程：
            # 环回设备在没人放声音时 read() 会一直阻塞，
            # 如果两路共用一个线程，麦克风会被它一起拖住，导致“两者都录”反而什么都没录到
            def make_loop(t):
                def loop():
                    while self.running:
                        st = t.get("stream")
                        if st is None:
                            break
                        try:
                            raw = st.read(1024, exception_on_overflow=False)
                        except Exception:
                            break
                        try:
                            if not raw:
                                continue
                            arr = np.frombuffer(raw, dtype="float32")
                            if t["channels"] > 1 and arr.size % t["channels"] == 0:
                                arr = arr.reshape(-1, t["channels"]).mean(axis=1)
                            t["chunks"].append(arr.copy())
                        except Exception as e:
                            log_error("音频解析失败(%s)：%r" % (t["label"], e))
                return loop

            self.audio_threads = []
            for t in self.tracks:
                th = threading.Thread(target=make_loop(t), daemon=True)
                th.start()
                self.audio_threads.append(th)
            self.audio_thread = self.audio_threads[0] if self.audio_threads else None
        except Exception as e:
            self.with_audio = False
            self.audio_error = "打开录音设备失败：%r" % e
            log_error("打开录音设备失败：%r" % e)

    def _stop_audio(self):
        # 停止顺序很关键（顺序错会直接崩进程）：
        # 1) 先 stop_stream()，让阻塞在 read() 里的录音线程立刻返回
        # 2) 再 join 线程，确认它已退出
        # 3) 最后 close() + terminate()
        # 环回设备在没有声音播放时 read() 会一直阻塞，所以不能先 join
        tracks = getattr(self, "tracks", []) or []
        for t in tracks:
            st = t.get("stream")
            if st is None:
                continue
            try:
                if st.is_active():
                    st.stop_stream()
            except Exception:
                pass
        ths = getattr(self, "audio_threads", None) or []
        if not ths and getattr(self, "audio_thread", None) is not None:
            ths = [self.audio_thread]
        self.audio_threads = []
        self.audio_thread = None
        for th in ths:
            try:
                th.join(timeout=2.0)
            except Exception:
                pass
        for t in tracks:
            st = t.get("stream")
            if st is None:
                continue
            try:
                st.close()
            except Exception:
                pass
            t["stream"] = None
        if getattr(self, "_pa", None) is not None:
            try:
                self._pa.terminate()
            except Exception:
                pass
            self._pa = None

    @staticmethod
    def _find_ffmpeg():
        try:
            import imageio_ffmpeg
            return imageio_ffmpeg.get_ffmpeg_exe()
        except Exception:
            pass
        return shutil.which("ffmpeg")

    def stop(self):
        self.running = False
        if self.thread:
            self.thread.join(timeout=3)
        self._stop_audio()
        self.duration = max(0.1, time.time() - self.start_time)

        video_path = None
        wav_paths = []
        # 每路音轨各自落盘（麦克风 / 电脑声音），由 ffmpeg 混音进 mp4
        if getattr(self, "tracks", None):
            try:
                import numpy as np
                import wave
                for t in self.tracks:
                    chunks = t.get("chunks") or []
                    # 用“总样本数”判断，而不是列表是否为空：
                    # 环回静音时可能返回一串空数组，列表非空但其实一个采样都没有
                    total = sum(len(c) for c in chunks)
                    if total < max(1024, int(t.get("rate", 44100) * 0.2)):
                        continue
                    data = np.concatenate(chunks, axis=0)
                    if data.ndim > 1:
                        data = data[:, 0]
                    data = (np.clip(data, -1.0, 1.0) * 32767.0).astype("<i2")
                    wp = os.path.join(VIDEO_FOLDER, "clip_%s_%s.wav" % (
                        datetime.now().strftime("%Y%m%d_%H%M%S_%f"), t["label"]))
                    with wave.open(wp, "wb") as f:
                        f.setnchannels(1)
                        f.setsampwidth(2)
                        f.setframerate(t["rate"])
                        f.writeframes(data.tobytes())
                    wav_paths.append(wp)
            except Exception as e:
                log_error("音频写盘失败：%r" % e)
                wav_paths = []
            # 环回设备在“完全没声音播放”时读不到任何数据，这里明确告诉用户，
            # 免得导出后以为录音坏了
            if self.with_audio and not self.audio_error:
                empty = []
                for t in self.tracks:
                    total = sum(len(c) for c in (t.get("chunks") or []))
                    if total < max(1024, int(t.get("rate", 44100) * 0.2)):
                        empty.append(t.get("label") or "录音")
                if empty:
                    self.audio_error = ("、".join(empty) +
                                        " 这一段没有采到声音（录制时可能没有声音在播放）")
        self.audio_chunks = []

        # 视频落盘
        if self.tmp_video and os.path.isfile(self.tmp_video) and self.frames_written > 0:
            video_path = self._finalize_video(self.tmp_video, wav_paths)
            # ffmpeg 已把 wav 混进 mp4 时，文件会被删掉
            wav_paths = [p for p in wav_paths if os.path.isfile(p)]
        audio_path = wav_paths[0] if wav_paths else None

        keyframe_path = None
        if self.keyframe is not None:
            try:
                keyframe_path = os.path.join(VIDEO_FOLDER, "clip_%s_key.png" % datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
                self.keyframe.save(keyframe_path)
            except Exception as e:
                log_error("首帧保存失败：%r" % e)

        return {
            "video": video_path,
            "audio": audio_path,
            "keyframe": keyframe_path,
            "duration": round(self.duration, 1),
            "audio_source": self.audio_source_used,
            "audio_error": self.audio_error
        }

    def _finalize_video(self, tmp_mp4, audio_paths):
        """输入临时 mp4（可能无音轨）+ 若干条 wav，输出最终 mp4"""
        audio_paths = [p for p in (audio_paths or []) if p and os.path.isfile(p)]
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        final_mp4 = os.path.join(VIDEO_FOLDER, "clip_%s.mp4" % stamp)
        ffmpeg = self._find_ffmpeg()
        if not ffmpeg:
            # 没有 ffmpeg：直接改名，画面可用；声音单独存 wav
            try:
                os.replace(tmp_mp4, final_mp4)
            except Exception as e:
                log_error("mp4 改名失败：%r" % e)
                return tmp_mp4
            return final_mp4

        cmd = [ffmpeg, "-y", "-i", tmp_mp4]
        for ap in audio_paths:
            cmd += ["-i", ap]
        cmd += ["-c:v", "libx264", "-pix_fmt", "yuv420p", "-preset", "veryfast"]
        if len(audio_paths) == 1:
            cmd += ["-c:a", "aac", "-ar", "44100", "-ac", "1", "-shortest"]
        elif len(audio_paths) > 1:
            # 多路（麦克风 + 电脑声音）混音
            ins = "".join("[%d:a]" % (i + 1) for i in range(len(audio_paths)))
            filt = "%samix=inputs=%d:duration=longest:normalize=0[a]" % (ins, len(audio_paths))
            cmd += ["-filter_complex", filt, "-map", "0:v", "-map", "[a]",
                    "-c:a", "aac", "-ar", "44100", "-ac", "1", "-shortest"]
        cmd += [final_mp4]
        try:
            r = subprocess.run(cmd, capture_output=True, timeout=180)
            if r.returncode == 0 and os.path.isfile(final_mp4):
                for tmp in [tmp_mp4] + audio_paths:
                    try:
                        os.remove(tmp)
                    except Exception:
                        pass
                return final_mp4
            log_error("ffmpeg 合成失败：%s" % (r.stderr[-300:] if r.stderr else ""))
        except Exception as e:
            log_error("ffmpeg 调用异常：%r" % e)
        # 合成失败也要保证有 mp4：保留原始画面文件
        try:
            os.replace(tmp_mp4, final_mp4)
        except Exception:
            pass
        return final_mp4 if os.path.isfile(final_mp4) else tmp_mp4


class RegionActionDialog(tk.Toplevel):
    """框选区域后：选截图 / 录一段视频"""

    def __init__(self, master, bbox):
        tk.Toplevel.__init__(self, master)
        self.result = None
        self.title("选择操作")
        self.attributes("-topmost", True)
        self.resizable(False, False)
        w, h = 300, 132
        x1, y1, x2, y2 = bbox
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        px = min(max(0, x2 - w), max(0, sw - w))
        py = y2 + 10 if y2 + h + 20 < sh else max(0, y1 - h - 10)
        self.geometry("%dx%d+%d+%d" % (w, h, px, py))

        tk.Label(self, text="这块区域要做什么？", font=("微软雅黑", 10, "bold")).pack(pady=(10, 6))
        row = tk.Frame(self)
        row.pack()
        tk.Button(row, text="截一张图", width=9, command=lambda: self.choose("shot")).pack(side="left", padx=4)
        tk.Button(row, text="录一段视频", width=9, command=lambda: self.choose("video")).pack(side="left", padx=4)
        tk.Button(self, text="取消", width=8, command=lambda: self.choose(None)).pack(pady=8)

        try:
            # 不要设 transient：主窗口最小化时会被连带隐藏，导致“选了区域却什么都没弹出来”
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
            self.focus_force()
        except Exception:
            pass
        self.bind("<Escape>", lambda e: self.choose(None))
        # 60 秒不做选择自动取消，避免卡住流程
        self.after(60000, lambda: self.choose(None) if self.result is None else None)

    def choose(self, val):
        self.result = val
        try:
            self.destroy()
        except Exception:
            pass

    def ask(self):
        try:
            self.wait_window()
        except Exception:
            pass
        return self.result


class ClipControl(tk.Toplevel):
    """录制中的悬浮控制条：显示计时 + 停止按钮"""

    def __init__(self, master, bbox, on_stop, max_seconds=180):
        tk.Toplevel.__init__(self, master)
        self.on_stop = on_stop
        self.start = time.time()
        self.max_seconds = max_seconds
        self.finished = False
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.attributes("-alpha", 0.94)
        self.configure(bg="#1b1b1b")

        self.lbl = tk.Label(self, text="● 录制中 0.0s / %ds" % max_seconds, fg="#ff5555", bg="#1b1b1b",
                            font=("微软雅黑", 9, "bold"), cursor="fleur")
        self.lbl.pack(side="left", padx=(8, 4), pady=6)
        self.btn = tk.Button(self, text="停止 F9", command=self.finish, bg="#dc3545", fg="white",
                             font=("微软雅黑", 9), width=7, relief="flat", cursor="hand2")
        self.btn.pack(side="left", padx=(0, 8), pady=6)

        # 整条悬浮框可用鼠标拖动，挡住内容时随手挪开
        self._drag = None
        self.configure(cursor="fleur")
        for w in (self, self.lbl):
            w.bind("<ButtonPress-1>", self._drag_start)
            w.bind("<B1-Motion>", self._drag_move)

        self._place_away(bbox)
        self.protocol("WM_DELETE_WINDOW", self.finish)
        # 主窗口最小化时子窗口可能被连带隐藏，这里强制拉起来
        try:
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
        except Exception:
            pass
        self._tick()

    def _drag_start(self, event):
        self._drag = (event.x_root - self.winfo_x(), event.y_root - self.winfo_y())

    def _drag_move(self, event):
        if not self._drag:
            return
        dx, dy = self._drag
        self.geometry("+%d+%d" % (event.x_root - dx, event.y_root - dy))

    def _place_away(self, bbox):
        # 按实际内容算宽度，避免“停止 F9”按钮被裁掉
        self.update_idletasks()
        w = max(190, self.winfo_reqwidth() + 4)
        h = max(32, self.winfo_reqheight())
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x1, y1, x2, y2 = bbox
        corners = [(sw - w - 16, sh - h - 56), (16, sh - h - 56), (sw - w - 16, 16), (16, 16)]
        for cx, cy in corners:
            if not (cx < x2 and cx + w > x1 and cy < y2 and cy + h > y1):
                self.geometry("%dx%d+%d+%d" % (w, h, cx, cy))
                return
        self.geometry("%dx%d+%d+%d" % (w, h, 16, sh - h - 56))

    def _tick(self):
        if self.finished:
            return
        el = time.time() - self.start
        self.lbl.config(text="● 录制中 %.1fs / %ds" % (el, self.max_seconds))
        if el >= self.max_seconds:
            self.finish()
            return
        self.after(200, self._tick)

    def finish(self):
        if self.finished:
            return
        self.finished = True
        try:
            self.destroy()
        except Exception:
            pass
        if self.on_stop:
            self.on_stop()


class NotePopup(tk.Toplevel):
    """随手备注小窗：贴在鼠标旁边，像给这一步贴了张便利贴。

    为什么做成非模态：录制时真正要紧的是把操作做对，不能每一步都被对话框拦住。
    这个窗不抢流程——写就写，不写点别处就自动收起，字不会丢。

    Enter 保存并收起 · Shift+Enter 换行 · Esc 跳过（不改动原内容）
    """

    def __init__(self, master, title, initial="", on_done=None,
                 hint="Enter 保存 · Shift+Enter 换行 · Esc 跳过"):
        tk.Toplevel.__init__(self, master)
        self.on_done = on_done
        self.finished = False
        self.saved_text = None
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg="#1377EB")

        wrap = tk.Frame(self, bg="#ffffff")
        wrap.pack(fill="both", expand=True, padx=1, pady=1)

        head = tk.Frame(wrap, bg="#1377EB")
        head.pack(fill="x")
        tk.Label(head, text=title, fg="white", bg="#1377EB",
                 font=("微软雅黑", 9, "bold")).pack(side="left", padx=8, pady=3)
        tk.Label(head, text=hint, fg="#cfe3ff", bg="#1377EB",
                 font=("微软雅黑", 8)).pack(side="right", padx=8)

        self.text = tk.Text(wrap, height=3, width=44, wrap="word",
                            font=("微软雅黑", 10), relief="flat", bg="#fffdf3",
                            insertbackground="#1377EB", padx=6, pady=4)
        self.text.pack(fill="both", expand=True, padx=6, pady=(4, 2))
        self.text.insert("1.0", initial or "")

        bar = tk.Frame(wrap, bg="#ffffff")
        bar.pack(fill="x", padx=6, pady=(0, 6))
        tk.Label(bar, text="留空 = 用自动解说", fg="#999", bg="#ffffff",
                 font=("微软雅黑", 8)).pack(side="left")
        tk.Button(bar, text="保存 Enter", command=self._save, relief="flat",
                  bg="#1377EB", fg="white", font=("微软雅黑", 9, "bold"),
                  padx=10, pady=1).pack(side="right")
        tk.Button(bar, text="跳过", command=self._cancel, relief="flat",
                  bg="#e9ecef", fg="#333", font=("微软雅黑", 9),
                  padx=8, pady=1).pack(side="right", padx=6)

        self.text.bind("<Return>", self._on_return)
        self.text.bind("<Shift-Return>", lambda e: None)
        self.text.bind("<Escape>", lambda e: self._cancel())
        self.bind("<Escape>", lambda e: self._cancel())
        self.bind("<FocusOut>", self._on_focus_out)

        self._place_near_cursor()
        try:
            self.deiconify()
            self.lift()
            self.text.focus_force()
            self.text.mark_set("insert", "end-1c")
        except Exception:
            pass
        self.after(120, self._keep_focus)

    # ---- 位置：跟着鼠标走，碰到屏幕边缘自动翻到另一侧 ----
    def _place_near_cursor(self):
        try:
            self.update_idletasks()
            w = max(380, self.winfo_reqwidth())
            h = max(90, self.winfo_reqheight())

            class _PT(ctypes.Structure):
                _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

            p = _PT()
            ctypes.windll.user32.GetCursorPos(ctypes.byref(p))
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            x = p.x + 16
            y = p.y + 22
            if x + w > sw - 8:
                x = max(8, p.x - w - 16)
            if y + h > sh - 8:
                y = max(8, p.y - h - 22)
            self.geometry("%dx%d+%d+%d" % (w, h, int(x), int(y)))
        except Exception:
            pass

    def _keep_focus(self):
        if self.finished:
            return
        try:
            if self.focus_get() is None:
                self.text.focus_force()
        except Exception:
            pass

    def _on_return(self, event):
        # Shift+Enter 走默认行为（换行），只有裸 Enter 才是保存
        try:
            if event.state & 0x0001:
                return None
        except Exception:
            pass
        self._save()
        return "break"

    def _on_focus_out(self, event=None):
        if self.finished:
            return
        self.after(180, self._check_focus_gone)

    def _check_focus_gone(self):
        """焦点离开这个小窗就自动保存并收起——用户点了别处，说明已经写完了。
        用焦点反查而不是直接判 FocusOut，避免点到自己的按钮也算“离开”。"""
        if self.finished:
            return
        try:
            f = self.focus_get()
        except Exception:
            f = None
        try:
            inside = f is not None and str(f).startswith(str(self))
        except Exception:
            inside = False
        if inside:
            return
        self._save()

    def _save(self, auto=False):
        if self.finished:
            return
        self.finished = True
        try:
            txt = self.text.get("1.0", "end-1c").strip()
        except Exception:
            txt = ""
        self.saved_text = txt
        try:
            self.destroy()
        except Exception:
            pass
        if self.on_done:
            try:
                self.on_done(txt)
            except Exception as e:
                log_error("备注回调失败：%r" % (e,))

    def _cancel(self):
        if self.finished:
            return
        self.finished = True
        self.saved_text = None
        try:
            self.destroy()
        except Exception:
            pass
        if self.on_done:
            try:
                self.on_done(None)   # None = 保持原样，不动已有的说明
            except Exception as e:
                log_error("备注取消失败：%r" % (e,))


class StepEditor(tk.Toplevel):
    """导出前的步骤清单：逐条补说明、删废步骤、调顺序，确认完再出 Word。

    把“写说明”放在这里而不是每一步都打断，是因为录制时注意力在操作上，
    停下来对着图再写又快又准；误触产生的废步骤也能顺手删掉。
    """

    def __init__(self, master, steps, session_dir, build_fn):
        tk.Toplevel.__init__(self, master)
        self.steps = steps
        self.session_dir = session_dir
        self.build_fn = build_fn
        self.result = None
        self.cur = 0
        self._thumb_ref = None
        self._big = None

        self.title("导出前确认 · 逐条补说明")
        self.geometry("900x600")
        self.minsize(840, 520)
        try:
            self.transient(master)
        except Exception:
            pass
        try:
            self.grab_set()
        except Exception:
            pass

        # 底栏必须最先占位：left/right 都是 fill=both、expand=True，
        # 若先建它们会把整窗吃满，底栏被挤到看不见（导出按钮就等于消失了）
        foot = tk.Frame(self)
        foot.pack(side="bottom", fill="x", padx=12, pady=10)
        tk.Button(foot, text="取消（不导出）", command=self._cancel, width=14).pack(side="right")
        tk.Button(foot, text="导出 Word（Ctrl+Enter）", command=self._export, width=22,
                  bg="#00B42A", fg="white", font=("微软雅黑", 10, "bold")).pack(side="right", padx=8)
        self.status = tk.Label(foot, text="", fg="#666", font=("微软雅黑", 9))
        self.status.pack(side="left")

        left = tk.Frame(self)
        left.pack(side="left", fill="y", padx=(10, 4), pady=10)
        tk.Label(left, text="步骤清单", font=("微软雅黑", 10, "bold")).pack(anchor="w")
        tk.Label(left, text="★ = 已写自定义说明", font=("微软雅黑", 8), fg="#888").pack(anchor="w", pady=(0, 4))
        box = tk.Frame(left)
        box.pack(fill="both", expand=True)
        sb = tk.Scrollbar(box)
        sb.pack(side="right", fill="y")
        self.lst = tk.Listbox(box, width=30, font=("微软雅黑", 10), activestyle="none",
                              exportselection=False, yscrollcommand=sb.set)
        self.lst.pack(side="left", fill="both", expand=True)
        sb.config(command=self.lst.yview)
        self.lst.bind("<<ListboxSelect>>", self._on_pick)

        bar = tk.Frame(left)
        bar.pack(fill="x", pady=(6, 0))
        tk.Button(bar, text="▲", width=3, command=lambda: self._move(-1)).pack(side="left")
        tk.Button(bar, text="▼", width=3, command=lambda: self._move(1)).pack(side="left", padx=3)
        tk.Button(bar, text="删除此步", command=self._delete, fg="#c00").pack(side="left", padx=(6, 0))

        right = tk.Frame(self)
        right.pack(side="left", fill="both", expand=True, padx=(6, 12), pady=10)
        self.thumb = tk.Label(right, text="", bg="#f1f2f4", fg="#999", height=17)
        self.thumb.pack(fill="both", expand=True)
        tk.Label(right, text="这一步的说明（会写进 Word；留空就用自动解说）",
                 font=("微软雅黑", 9)).pack(anchor="w", pady=(8, 2))
        self.txt = tk.Text(right, height=4, wrap="word", font=("微软雅黑", 10))
        self.txt.pack(fill="x")
        self.txt.bind("<Control-Return>", lambda e: (self._export(), "break")[1])
        self.auto_lbl = tk.Label(right, text="", fg="#888", font=("微软雅黑", 8),
                                 justify="left", wraplength=540)
        self.auto_lbl.pack(anchor="w", pady=(3, 0))

        tools = tk.Frame(right)
        tools.pack(fill="x", pady=(4, 0))
        tk.Button(tools, text="恢复自动解说", command=self._reset_note).pack(side="left")
        tk.Button(tools, text="看大图", command=self._show_big).pack(side="left", padx=6)

        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Escape>", lambda e: self._cancel())
        self.bind("<Control-Up>", lambda e: self._move(-1))
        self.bind("<Control-Down>", lambda e: self._move(1))

        self._reload_list(select=0)

    # ---------- 列表 ----------
    def _label(self, i):
        it = self.steps[i]
        txt = (it.get("note") or it.get("desc") or "").replace("\n", " ").strip()
        if len(txt) > 20:
            txt = txt[:20] + "…"
        star = "★ " if it.get("note") else "  "
        return "%2d. %s%s" % (i + 1, star, txt)

    def _reload_list(self, select=0):
        self.lst.delete(0, "end")
        for i in range(len(self.steps)):
            self.lst.insert("end", self._label(i))
        if self.steps:
            self.cur = max(0, min(select, len(self.steps) - 1))
            self.lst.selection_clear(0, "end")
            self.lst.selection_set(self.cur)
            self.lst.see(self.cur)
            self._load(self.cur)
        else:
            self.cur = 0
            self.txt.delete("1.0", "end")
            self.txt.configure(bg="#ffffff")
            try:
                self.thumb.config(image="", text="（已经没有步骤了）")
            except Exception:
                pass
            self._thumb_ref = None
        self._update_status()

    def _update_status(self):
        n = len(self.steps)
        k = sum(1 for s in self.steps if s.get("note"))
        self.status.config(text="共 %d 步 · %d 步写了说明" % (n, k))

    def _load(self, i):
        # cur 必须跟着走：否则外部调用（或选中态和 cur 不同步时）改到的会是别的步骤
        self.cur = i
        it = self.steps[i]
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", it.get("note", ""))
        self.txt.configure(bg="#fffdf3" if it.get("note") else "#ffffff")
        self.auto_lbl.config(text="自动解说：" + (it.get("desc") or "（无）"))
        self._show_thumb(it)
        # 选中态必须跟着走：_commit_current 会 delete/insert 列表行，
        # 那一步会把高亮丢回第一行，出现“正文是第 3 步、高亮在第 1 行”的错位
        try:
            self.lst.selection_clear(0, "end")
            self.lst.selection_set(i)
            self.lst.see(i)
        except Exception:
            pass
        try:
            self.txt.focus_set()
        except Exception:
            pass

    def _commit_current(self):
        if not self.steps or not (0 <= self.cur < len(self.steps)):
            return
        t = self.txt.get("1.0", "end-1c").strip()
        self.steps[self.cur]["note"] = t
        try:
            self.lst.delete(self.cur)
            self.lst.insert(self.cur, self._label(self.cur))
            self.lst.selection_clear(0, "end")
            self.lst.selection_set(self.cur)
        except Exception:
            pass
        self.txt.configure(bg="#fffdf3" if t else "#ffffff")
        self._update_status()

    def _on_pick(self, event=None):
        sel = self.lst.curselection()
        if not sel or not self.steps:
            return
        i = sel[0]
        if i == self.cur:
            return
        self._commit_current()
        self.cur = i
        self._load(i)

    def _reindex(self):
        for n, it in enumerate(self.steps, 1):
            it["step"] = n

    def _move(self, d):
        if not self.steps:
            return
        self._commit_current()
        j = self.cur + d
        if not (0 <= j < len(self.steps)):
            return
        self.steps[self.cur], self.steps[j] = self.steps[j], self.steps[self.cur]
        self._reindex()
        self._reload_list(select=j)

    def _delete(self):
        if not self.steps:
            return
        if not messagebox.askyesno("删除步骤", "删掉第 %d 步？删了就找不回来了。" % (self.cur + 1), parent=self):
            return
        del self.steps[self.cur]
        self._reindex()
        self._reload_list(select=min(self.cur, len(self.steps) - 1))

    def _reset_note(self):
        self.txt.delete("1.0", "end")
        self._commit_current()
        if self.steps:
            self._load(self.cur)

    # ---------- 预览 ----------
    def _show_thumb(self, it):
        path = it.get("img") or it.get("keyframe")
        if not path or not os.path.isfile(path) or ImageTk is None:
            self._thumb_ref = None
            try:
                self.thumb.config(image="", text="（这一步没有图片预览）")
            except Exception:
                pass
            return
        try:
            im = Image.open(path)
            im.thumbnail((540, 330))
            self._thumb_ref = ImageTk.PhotoImage(im)
            self.thumb.config(image=self._thumb_ref, text="")
        except Exception as e:
            self._thumb_ref = None
            try:
                self.thumb.config(image="", text="（预览加载失败）")
            except Exception:
                pass
            log_error("预览加载失败：%r" % (e,))

    def _show_big(self):
        if not self.steps:
            return
        path = self.steps[self.cur].get("img") or self.steps[self.cur].get("keyframe")
        if not path or not os.path.isfile(path) or ImageTk is None:
            messagebox.showinfo("没有图片", "这一步没有可看的图片。", parent=self)
            return
        try:
            if self._big is not None and self._big.winfo_exists():
                self._big.destroy()
            top = tk.Toplevel(self)
            self._big = top
            top.title("第 %d 步 大图" % (self.cur + 1))
            im = Image.open(path)
            sw = self.winfo_screenwidth() * 0.9
            sh = self.winfo_screenheight() * 0.85
            k = min(sw / im.width, sh / im.height, 1.0)
            if k < 1.0:
                im = im.resize((max(1, int(im.width * k)), max(1, int(im.height * k))), Image.LANCZOS)
            ph = ImageTk.PhotoImage(im)
            lbl = tk.Label(top, image=ph)
            lbl.image = ph
            lbl.pack()
            top.bind("<Escape>", lambda e: top.destroy())
        except Exception as e:
            log_error("大图显示失败：%r" % (e,))

    # ---------- 收尾 ----------
    def _export(self):
        if not self.steps:
            messagebox.showwarning("没有步骤", "清单里没有步骤了。", parent=self)
            return
        self._commit_current()
        try:
            self.config(cursor="watch")
            self.update_idletasks()
        except Exception:
            pass
        try:
            out = self.build_fn(self.steps, self.session_dir)
        except Exception as e:
            try:
                self.config(cursor="")
            except Exception:
                pass
            log_error("导出失败：%r" % (e,))
            messagebox.showerror("导出失败", "生成 Word 出错：%s" % e, parent=self)
            return
        self.result = out
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.config(cursor="")
        except Exception:
            pass
        try:
            ans = messagebox.askyesno("导出完成", "已保存：\n%s\n\n现在打开吗？" % out, parent=self)
        except Exception:
            ans = False
        if ans:
            try:
                os.startfile(out)
            except Exception:
                pass
        try:
            self.destroy()
        except Exception:
            pass

    def _cancel(self):
        self.result = None
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass


class SessionBar(tk.Toplevel):
    """整场录制期间常驻的置顶控制条：实时显示步数 + 「停止并导出」按钮。
    这样不按快捷键、也能用鼠标点着停；挡内容时整条可拖动。"""

    def __init__(self, master, on_stop, get_count, on_note=None, get_note_count=None):
        tk.Toplevel.__init__(self, master)
        self.on_stop = on_stop
        self.get_count = get_count
        self.on_note = on_note
        self.get_note_count = get_note_count
        self.finished = False
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.attributes("-alpha", 0.95)
        self.configure(bg="#1b1b1b", cursor="fleur")

        self.lbl = tk.Label(self, text="● 记录中 0 步", fg="#ff5555", bg="#1b1b1b",
                            font=("微软雅黑", 9, "bold"), cursor="fleur")
        self.lbl.pack(side="left", padx=(10, 8), pady=7)

        if on_note is not None:
            tk.Button(self, text="写说明 F8", command=self._click_note,
                      bg="#1377EB", fg="white", font=("微软雅黑", 9, "bold"),
                      relief="flat", cursor="hand2", padx=8).pack(side="left", pady=6)

        self.btn = tk.Button(self, text="停止并导出 F10", command=self._click_stop,
                             bg="#dc3545", fg="white", font=("微软雅黑", 9, "bold"),
                             relief="flat", cursor="hand2", padx=8)
        self.btn.pack(side="left", padx=(6, 10), pady=6)

        self._drag = None
        for w in (self, self.lbl):
            w.bind("<ButtonPress-1>", self._drag_start)
            w.bind("<B1-Motion>", self._drag_move)

        self._place()
        try:
            self.deiconify()
            self.lift()
        except Exception:
            pass
        self.after(300, self._tick)

    def _click_note(self):
        now = time.time()
        if now - getattr(self, "_last_note_click", 0) < 0.4:
            return
        self._last_note_click = now
        if self.on_note:
            try:
                self.on_note()
            except Exception as e:
                log_error("打开备注失败：%r" % (e,))

    def _click_stop(self):
        # 双击防误触
        now = time.time()
        if now - getattr(self, "_last_click", 0) < 0.4:
            return
        self._last_click = now
        if self.on_stop:
            self.on_stop()

    def _drag_start(self, event):
        self._drag = (event.x_root - self.winfo_x(), event.y_root - self.winfo_y())

    def _drag_move(self, event):
        if not self._drag:
            return
        dx, dy = self._drag
        self.geometry("+%d+%d" % (event.x_root - dx, event.y_root - dy))

    def _place(self):
        # 右下角，避开任务栏；宽度按内容算，按钮不会被裁
        self.update_idletasks()
        w = max(180, self.winfo_reqwidth() + 4)
        h = max(30, self.winfo_reqheight())
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry("%dx%d+%d+%d" % (w, h, sw - w - 24, sh - h - 120))

    def _tick(self):
        if self.finished:
            return
        try:
            n = self.get_count() if self.get_count else 0
            m = self.get_note_count() if self.get_note_count else 0
            self.lbl.config(text="● 记录中 %d 步" % n + (" · 说明 %d" % m if m else ""))
        except Exception:
            pass
        self.after(500, self._tick)

    def close(self):
        self.finished = True
        try:
            self.destroy()
        except Exception:
            pass


class RegionFrame:
    """录制过程中在选区外侧画一圈醒目红框，一眼就能看出正在录制。
    边框画在选区内侧之外，不会被录进视频；同时设为鼠标穿透，不挡你操作。"""

    GWL_EXSTYLE = -20
    WS_EX_TRANSPARENT = 0x00000020
    WS_EX_TOOLWINDOW = 0x00000080
    WS_EX_NOACTIVATE = 0x08000000

    def __init__(self, master, bbox, thickness=3, color="#ff2d55"):
        self.wins = []
        x1, y1, x2, y2 = bbox
        t = thickness
        strips = [
            (x1 - t, y1 - t, x2 + t, y1),
            (x1 - t, y2, x2 + t, y2 + t),
            (x1 - t, y1, x1, y2),
            (x2, y1, x2 + t, y2),
        ]
        for ax, ay, bx, by in strips:
            w = max(1, bx - ax)
            h = max(1, by - ay)
            win = tk.Toplevel(master)
            win.overrideredirect(True)
            win.attributes("-topmost", True)
            win.configure(bg=color)
            win.geometry("%dx%d+%d+%d" % (w, h, ax, ay))
            try:
                win.deiconify()
                win.lift()
                self._click_through(win)
            except Exception:
                pass
            self.wins.append(win)

    def _click_through(self, win):
        try:
            hwnd = win.winfo_id()
            root_hwnd = ctypes.windll.user32.GetAncestor(hwnd, 2) or hwnd
            user32 = ctypes.windll.user32
            style = user32.GetWindowLongW(root_hwnd, self.GWL_EXSTYLE)
            user32.SetWindowLongW(root_hwnd, self.GWL_EXSTYLE,
                                  style | self.WS_EX_TRANSPARENT |
                                  self.WS_EX_NOACTIVATE | self.WS_EX_TOOLWINDOW)
        except Exception:
            pass

    def destroy(self):
        for w in self.wins:
            try:
                w.destroy()
            except Exception:
                pass
        self.wins = []


class DualModeRecorder:
    def __init__(self, root):
        self.root = root
        self.root.title("高质量多模式步骤记录器")
        self.root.geometry("720x620")
        self.root.resizable(False, False)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        self.mode = tk.StringVar(value="auto_win")
        self.recording = False
        self.step_data = []
        self.mouse_listener = None
        self.last_capture_time = 0
        self.debounce_ms = 350
        self.busy = False
        self.clip = None
        self.kb = None
        self._finishing = False
        self._modal_sel = None
        self._modal_dlg = None
        self.frame = None
        self.session_bar = None
        self.events = queue.Queue()
        # 备注相关：note_popup 同一时刻只允许一个；pending_note 是“还没截到第一步就先写的话”
        self.note_popup = None
        self.pending_note = ""
        self.last_docx = None
        self.last_session = None

        tk.Label(root, text="高质量多模式步骤记录器", font=("微软雅黑", 15, "bold")).pack(pady=8)

        f1 = tk.Frame(root)
        tk.Radiobutton(f1, text="模式1 全自动-活动窗口", variable=self.mode, value="auto_win").pack(side="left", padx=3)
        tk.Radiobutton(f1, text="模式1 全自动-全屏", variable=self.mode, value="auto_full").pack(side="left", padx=3)
        f1.pack(pady=2)

        f2 = tk.Frame(root)
        tk.Radiobutton(f2, text="模式2 区域截图+自定义解说", variable=self.mode, value="region").pack(side="left", padx=3)
        tk.Radiobutton(f2, text="模式3 区域截图／可选录像", variable=self.mode, value="region_video").pack(side="left", padx=3)
        f2.pack(pady=2)

        self.audio_source = tk.StringVar(value="mic")
        fa = tk.Frame(root)
        tk.Label(fa, text="模式3 录音来源：", font=("微软雅黑", 9)).pack(side="left")
        for txt, val in (("不录音", "none"), ("麦克风", "mic"),
                         ("电脑声音", "system"), ("麦克风+电脑", "both")):
            tk.Radiobutton(fa, text=txt, value=val, variable=self.audio_source,
                           font=("微软雅黑", 9)).pack(side="left", padx=1)
        fa.pack(pady=2)

        self.shortcut_var = tk.BooleanVar(value=True)
        self.chk_shortcut = tk.Checkbutton(root, text="同时记录快捷键（只记组合键，不记录打字内容）", variable=self.shortcut_var)
        self.chk_shortcut.pack(pady=2)

        # 说明是可选动作：想写在任意时刻按 F8；不想写就什么都不用做。
        # 这个开关只管“区域模式截完要不要自动把说明框递到你面前”，关掉就纯按需。
        self.auto_note_var = tk.BooleanVar(value=True)
        self.chk_auto_note = tk.Checkbutton(
            root, text="区域模式截完自动弹说明框（关掉就只按 F8 手动写）",
            variable=self.auto_note_var)
        self.chk_auto_note.pack(pady=2)

        self.tip_label = tk.Label(root, text="模式1：Ctrl+左键跳过某一步\n模式2/3：点击先生效、再弹框选，框选后按 Esc 跳过\n模式3：框选后可截图或录像，录像按 F9 结束\nF8 = 给当前这一步写说明（可写可不写）；F10 = 结束并导出 Word\n停止后还能在清单里逐条补说明、删废步骤，再出 Word", font=("微软雅黑", 9), fg="#444", justify="left", wraplength=700)
        self.tip_label.pack(pady=4)

        self.status_label = tk.Label(root, text="当前状态：未录制，已记录：0 步", font=("微软雅黑", 10), fg="#228822")
        self.status_label.pack(pady=4)

        self.path_label = tk.Label(root, text="输出根目录：" + OUTPUT_ROOT + "（每场录制自动新建子目录）", font=("微软雅黑", 9), wraplength=660, justify="center")
        self.path_label.pack(pady=2)

        self.btn_start = tk.Button(root, text="一键开始录制", command=self.start_rec, width=30, height=2, bg="#00B42A", fg="white", font=("微软雅黑", 11))
        self.btn_start.pack(pady=8)

        self.btn_stop = tk.Button(root, text="结束并导出 Word", command=self.stop_rec, width=30, height=2, bg="#1377EB", fg="white", font=("微软雅黑", 11), state=tk.DISABLED)
        self.btn_stop.pack(pady=4)

        self.btn_edit = tk.Button(root, text="编辑说明并重新导出", command=self.edit_and_export,
                                  width=30, font=("微软雅黑", 10), state=tk.DISABLED)
        self.btn_edit.pack(pady=4)

        self.btn_clear = tk.Button(root, text="清空全部步骤记录", command=self.clear_all, width=30, font=("微软雅黑", 10))
        self.btn_clear.pack(pady=6)

        # 窗口高度按内容自适应：多了一行“说明开关”后固定 620 会把底部按钮切掉
        self.root.update_idletasks()
        need_w = max(760, self.root.winfo_reqwidth())
        need_h = self.root.winfo_reqheight()
        self.root.geometry("%dx%d" % (need_w, need_h))
        self.root.resizable(False, False)

        # 界面线程的事件泵：监听线程只投递，所有界面操作都在这里做
        self.root.after(60, self._pump_events)

    def on_close(self):
        self._closing = True
        self.recording = False
        if self.clip and self.clip.running:
            try:
                self.clip.stop()
            except Exception:
                pass
        self.stop_kb()
        if self.mouse_listener:
            try:
                self.mouse_listener.stop()
            except Exception:
                pass
            self.mouse_listener = None
        self.root.destroy()

    def stop_kb(self):
        if self.kb:
            try:
                self.kb.stop()
            except Exception:
                pass
            self.kb = None

    def start_rec(self):
        if self.recording:
            return
        self.recording = True
        self.step_data.clear()
        self.pending_note = ""
        self.last_capture_time = 0
        self.busy = False
        try:
            self.btn_edit.config(state=tk.DISABLED)
        except Exception:
            pass
        self.btn_start.config(state=tk.DISABLED, bg="#95E8A7")
        self.btn_stop.config(state=tk.NORMAL, text="■ 停止并导出 Word（F10）", bg="#dc3545")
        # 本次录制单独建目录，图片/视频/Word 都放在里面
        session = new_session_dir()
        try:
            self.path_label.config(text="本次输出目录：" + session)
        except Exception:
            pass
        self.status_label.config(text="当前状态：录制中，已记录：0 步（按 F10 或点悬浮条停止）")
        # 点“开始”后主窗口自动最小化，把屏幕让出来
        # 框选遮罩、选择框、悬浮条、红框都是独立 Toplevel 且各自置顶，
        # 不会被主窗口最小化连带隐藏（transient + grab_set 那套已全部移除）
        self.mouse_listener = mouse.Listener(on_click=self.on_mouse_click)
        self.mouse_listener.start()
        rec_sc = self.on_shortcut if self.shortcut_var.get() else None
        self.kb = ShortcutWatcher(rec_sc, on_stop_key=self.hotkey_stop,
                                  on_finish_key=self.hotkey_finish,
                                  on_esc_key=self.hotkey_cancel,
                                  on_note_key=self.hotkey_note)
        self.kb.start()
        # 常驻控制条：不按快捷键也能用鼠标点“停止并导出”
        try:
            if self.session_bar is not None:
                self.session_bar.close()
            self.session_bar = SessionBar(self.root, on_stop=self.stop_rec,
                                          get_count=lambda: len(self.step_data),
                                          on_note=self.open_note,
                                          get_note_count=lambda: sum(1 for s in self.step_data if s.get("note")))
        except Exception:
            self.session_bar = None
        self.root.iconify()
        self._toast("已开始记录 · F8 可给当前步骤写说明 · F10 结束导出")

    def on_mouse_click(self, x, y, button, pressed):
        # 关键：只在“松开”时触发。若在按下瞬间就弹出全屏遮罩，
        # 遮罩会把鼠标松开事件抢走，目标软件只收到按下、收不到松开，
        # 表现为“点了它没反应，按钮不生效，走不到下一步”。
        if not (self.recording and button == mouse.Button.left and not pressed):
            return
        if self.busy:
            return
        if self._ignored_click(x, y):
            # 点任务栏（比如想把窗口调回来）、点本程序自己的按钮，都不该触发截图/框选
            return
        now = time.time() * 1000
        if now - self.last_capture_time < self.debounce_ms:
            return
        try:
            self._last_target_hwnd = win32gui.GetAncestor(
                win32gui.WindowFromPoint((int(x), int(y))), 2)
        except Exception:
            self._last_target_hwnd = None
        self.last_capture_time = now
        self.busy = True
        # 关键：监听线程里绝对不能碰 tkinter，只能往队列里丢事件
        self.events.put(("click", (x, y)))

    def _capture_delayed(self, payload):
        """延迟到目标软件处理完点击之后再抓：避免截到“还没生效”的画面"""
        if not self.recording:
            self.busy = False
            return
        try:
            self.do_capture(*payload)
        except Exception as e:
            log_error("延迟抓取失败：%r" % (e,))
            self.busy = False

    def _pump_events(self):
        """界面线程里的唯一入口：把监听线程投递的事件按顺序执行"""
        try:
            for _ in range(30):
                try:
                    kind, payload = self.events.get_nowait()
                except queue.Empty:
                    break
                try:
                    if kind == "click":
                        # 松开之后稍等一下，让目标软件先把这一下处理完、画面刷新出来，
                        # 再弹遮罩/截图，这样截到的是“操作生效后”的状态
                        if self.recording:
                            self.root.after(160, lambda p=payload: self._capture_delayed(p))
                    elif kind == "stop":
                        self._do_stop()
                    elif kind == "finish":
                        if self.recording:
                            self.stop_rec()
                    elif kind == "cancel":
                        self.emergency_cancel()
                    elif kind == "shortcut":
                        self.add_shortcut(payload)
                    elif kind == "note":
                        if self.recording:
                            self.open_note()
                except Exception as e:
                    log_error("事件处理失败(%s)：%r" % (kind, e))
                    self.busy = False
        finally:
            try:
                if not getattr(self, "_closing", False):
                    self.root.after(60, self._pump_events)
            except Exception:
                pass

    def _do_stop(self):
        if self.clip and self.clip.running:
            ctrl = self.control
            if ctrl is not None:
                ctrl.finish()      # 先关掉悬浮条，再回调 finish_clip
            else:
                self.finish_clip()
        elif self._modal_sel is not None or self._modal_dlg is not None:
            self.emergency_cancel()

    # 下面三个由监听线程调用，只投递事件，不碰界面
    def hotkey_stop(self):
        self.events.put(("stop", None))

    def hotkey_note(self):
        """F8：给“最近一步”补说明，不打断操作"""
        self.events.put(("note", None))

    def hotkey_finish(self):
        """F10：不管窗口在哪，结束整场录制并导出 Word"""
        self.events.put(("finish", None))

    def hotkey_cancel(self):
        """Esc：关掉可能卡住的框选/选择框"""
        self.events.put(("cancel", None))

    def emergency_cancel(self):
        try:
            if self._modal_dlg is not None:
                self._modal_dlg.choose(None)
        except Exception:
            pass
        try:
            if self._modal_sel is not None:
                self._modal_sel.cancel()
        except Exception:
            pass
        self._modal_dlg = None
        self._modal_sel = None
        self.busy = False
        try:
            self.root.deiconify()
            self.root.lift()
        except Exception:
            pass

    def describe_click(self, x, y):
        """搞清楚“用户点的是什么”：
        先用 UI Automation 读控件名（Win32/WPF/UWP/部分浏览器），
        读不到再对点击处小范围截图做本地 OCR（Electron 之类无障碍关掉的应用靠这个）。"""
        info = {"clicked": "", "clicked_from": "", "win_title": ""}
        try:
            hwnd = win32gui.GetAncestor(win32gui.WindowFromPoint((int(x), int(y))), 2)
            info["win_title"] = (win32gui.GetWindowText(hwnd) or "").strip()[:60]
        except Exception:
            pass

        # 1) UI Automation：只认“可点击控件”的名字，
        #    像 Pane/Custom 这种容器名字（例如某些程序返回“桌面1”）不可信，交给 OCR
        try:
            import uiautomation as auto
            clickable = {
                "ButtonControl", "SplitButtonControl", "HyperlinkControl", "MenuItemControl",
                "ListItemControl", "TabItemControl", "TreeItemControl", "CheckBoxControl",
                "RadioButtonControl", "ComboBoxControl", "EditControl", "TextControl",
                "ImageControl", "ToolBarControl", "HeaderItemControl",
            }
            c = auto.ControlFromPoint(int(x), int(y))
            for _ in range(5):
                if c is None:
                    break
                try:
                    ct = c.ControlTypeName
                    nm = clean_click_text(c.Name or "")
                except Exception:
                    ct, nm = "", ""
                if nm and ct in clickable and nm != clean_click_text(info["win_title"]):
                    info["clicked"] = nm
                    info["clicked_from"] = "控件"
                    break
                try:
                    c = c.GetParentControl()
                except Exception:
                    break
        except Exception:
            pass

        # 2) 本地 OCR 兜底：抓点击处一小块
        if not info["clicked"]:
            try:
                bw, bh = 340, 48
                box = (int(x - bw / 2), int(y - bh / 2), int(x + bw / 2), int(y + bh / 2))
                img = ImageGrab.grab(bbox=box)
                img = img.resize((img.width * 2, img.height * 2), Image.LANCZOS)
                t = clean_click_text(ocr_image_text(img))
                if t:
                    info["clicked"] = t
                    info["clicked_from"] = "识别"
            except Exception as e:
                log_error("点击处识别失败：%r" % e)
        # 控件名/窗口标题可能带 NUL 等控制符，先清一遍，避免后面写进 docx 报 XML 错误
        info["clicked"] = xml_safe(info.get("clicked"))
        info["win_title"] = xml_safe(info.get("win_title"))
        return info

    @staticmethod
    def _ignored_click(x, y):
        """点在任务栏 / 本程序自己窗口上的点击不算操作步骤"""
        try:
            hwnd = win32gui.WindowFromPoint((int(x), int(y)))
            if not hwnd:
                return False
            root_hwnd = win32gui.GetAncestor(hwnd, 2) or hwnd  # GA_ROOT
            cls = win32gui.GetClassName(root_hwnd)
            if cls in ("Shell_TrayWnd", "Shell_SecondaryTrayWnd", "TrayNotifyWnd",
                       "NotifyIconOverflowWindow", "TaskListThumbnailWnd",
                       "MSTaskSwWClass", "MSTaskListWClass"):
                return True
            pid = ctypes.c_ulong()
            ctypes.windll.user32.GetWindowThreadProcessId(root_hwnd, ctypes.byref(pid))
            if pid.value == os.getpid():
                return True
        except Exception:
            pass
        return False

    @staticmethod
    def _foreground_is_self():
        try:
            hwnd = win32gui.GetForegroundWindow()
            pid = ctypes.c_ulong()
            ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            return pid.value == os.getpid()
        except Exception:
            return False

    def on_shortcut(self, combo):
        if not self.recording or self.busy:
            return
        self.events.put(("shortcut", combo))

    def add_shortcut(self, combo):
        try:
            img = capture_active_window()
            ts = time.strftime("%Y-%m-%d %H:%M:%S")
            data = {
                "type": "shortcut",
                "time": ts,
                "pos": "",
                "desc": "快捷键：" + combo,
                "mode": "shortcut"
            }
            if img is not None:
                data["img_path"] = img
            self.add_step(data)
        except Exception as e:
            log_error("快捷键记录失败：%r" % e)

    # ---------- 备注：录制中补一句，导出前还能改 ----------
    def open_note(self, target=None):
        """F8 / 控制条按钮：给刚截完的那一步写说明。

        target=None 时挂在最后一步上；还没截到任何图时先存起来，等第一步生成再贴上去。
        已经开着一个备注窗就不再叠第二个，只把它提到前面。
        """
        if getattr(self, "_closing", False):
            return
        if self.note_popup is not None:
            try:
                self.note_popup.lift()
                self.note_popup.text.focus_force()
            except Exception:
                pass
            return
        if target is None:
            target = len(self.step_data)
        if target > 0 and target <= len(self.step_data):
            initial = self.step_data[target - 1].get("note", "")
            title = "说明 · 第 %d 步" % target
        else:
            target = 0
            initial = self.pending_note
            title = "说明 · 写进下一步"
        try:
            pop = NotePopup(self.root, title, initial,
                            on_done=lambda t: self._note_done(target, t))
            self.note_popup = pop
        except Exception as e:
            log_error("备注窗创建失败：%r" % (e,))
            self.note_popup = None

    def _note_done(self, target, text):
        self.note_popup = None
        if text is None:          # Esc / 点“跳过”：保持原样
            return
        if target == 0:
            self.pending_note = text
        elif 1 <= target <= len(self.step_data):
            self.step_data[target - 1]["note"] = text
        self._refresh_counts()
        if text:
            if target:
                self._toast("已写说明 · 第 %d 步" % target, 1600)
            else:
                self._toast("说明已存，会写进下一步", 1600)

    def _auto_note(self):
        """区域模式截完自动递说明框——只有勾了开关才弹；不勾就纯按需 F8。"""
        try:
            if not self.auto_note_var.get():
                return
        except Exception:
            pass
        self.open_note(len(self.step_data))

    def commit_note_popup(self):
        """把还开着的备注窗收掉并保存，避免截下一张图时把它截进去、也避免漏字"""
        pop = self.note_popup
        if pop is None:
            return
        try:
            if pop.winfo_exists():
                pop._save()
        except Exception:
            try:
                pop.destroy()
            except Exception:
                pass
            self.note_popup = None

    def _refresh_counts(self):
        n = len(self.step_data)
        k = sum(1 for s in self.step_data if s.get("note"))
        state = "录制中" if self.recording else "未录制"
        txt = "当前状态：%s，已记录：%d 步" % (state, n)
        if k:
            txt += "，其中 %d 步写了说明" % k
        try:
            self.status_label.config(text=txt)
        except Exception:
            pass

    def do_capture(self, click_x, click_y):
        try:
            # 先把还开着的备注收掉：既保证截不到它，也保证字已经存进上一步
            self.commit_note_popup()
            mode = self.mode.get()
            # 必须在弹遮罩之前问清楚“点的是什么”，否则光标下就变成我们自己的遮罩了
            target = self.describe_click(click_x, click_y)
            if mode == "region_video":
                self.do_record_clip(click_x, click_y, target)
                return

            img = None
            mark = None
            final_text = LocalTextGen.get_default()

            if mode.startswith("auto"):
                if is_ctrl_pressed():
                    self.busy = False
                    return
                if mode == "auto_win":
                    if self._foreground_is_self():
                        self.busy = False
                        return
                    img = capture_active_window()
                    if img is None:
                        self.busy = False
                        return
                    rect = getattr(capture_active_window, "last_rect", None)
                    if rect:
                        mark = (click_x - rect[0], click_y - rect[1])
                else:
                    img = ImageGrab.grab()
                    mark = (click_x, click_y)
            else:
                sel = RegionSelector()
                self._modal_sel = sel
                bbox = sel.get_bbox()
                self._modal_sel = None
                if bbox is None:
                    self.busy = False
                    return
                img = self._grab_after_restore(bbox)
                if img is None:
                    self.busy = False
                    return
                mark = (click_x - bbox[0], click_y - bbox[1])

            self.add_step({
                "type": "image",
                "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                "pos": "X:%s, Y:%s" % (click_x, click_y),
                "img_path": img,
                "mark": mark,
                "desc": final_text,
                "clicked": target.get("clicked", ""),
                "clicked_from": target.get("clicked_from", ""),
                "win_title": target.get("win_title", "")
            })
            self.busy = False
            # 模式2 本来就要写“自定义解说”，截完直接把说明窗贴在光标旁，不拦流程；
            # 勾掉上面的开关就完全不弹，纯按 F8 写
            if mode == "region":
                self._auto_note()
        except Exception as e:
            log_error("截图记录失败：%r" % e)
            self.busy = False

    def _grab_after_restore(self, bbox):
        """框选遮罩关掉后，把用户当时点的那个窗口重新激活，再截图，
        避免截进本程序自己的窗口"""
        try:
            hwnd = getattr(self, "_last_target_hwnd", None)
            if hwnd and win32gui.IsWindow(hwnd) and win32gui.IsWindowVisible(hwnd):
                win32gui.SetForegroundWindow(hwnd)
                time.sleep(0.25)
        except Exception:
            pass
        try:
            return ImageGrab.grab(bbox=bbox)
        except Exception as e:
            log_error("区域截图失败：%r" % e)
            return None

    def do_record_clip(self, click_x, click_y, target=None):
        target = target or {}
        sel = RegionSelector()
        self._modal_sel = sel
        bbox = sel.get_bbox()
        self._modal_sel = None
        if bbox is None:
            self.busy = False
            return

        dlg = RegionActionDialog(self.root, bbox)
        self._modal_dlg = dlg
        action = dlg.ask()
        self._modal_dlg = None
        if action == "shot":
            self._shot_from_bbox(bbox, click_x, click_y, target)
            self.busy = False
            return
        if action != "video":
            self.busy = False
            return

        tag = time.strftime("%Y%m%d_%H%M%S")
        src = self.audio_source.get()
        self.clip = ClipRecorder(bbox, fps=10, with_audio=(src != "none"), audio_source=src)
        if not self.clip.start(tag):
            messagebox.showwarning("无法录制", self.clip.error or "录制初始化失败")
            self.busy = False
            return

        self.record_origin = (click_x, click_y)
        self.record_target = target
        self.control = ClipControl(self.root, bbox, on_stop=self.finish_clip)
        # 选区外侧套一圈红框，明确表示“正在录制这块”
        try:
            self.frame = RegionFrame(self.root, bbox)
        except Exception as e:
            log_error("录制边框创建失败：%r" % e)
            self.frame = None
        self.status_label.config(text="当前状态：片段录制中…点悬浮条“停止”或按 F9 结束本段")

    def _shot_from_bbox(self, bbox, click_x, click_y, target=None):
        target = target or {}
        img = self._grab_after_restore(bbox)
        if img is None:
            return
        default_text = LocalTextGen.get_default()
        self.add_step({
            "type": "image",
            "time": time.strftime("%Y-%m-%d %H:%M:%S"),
            "pos": "X:%s, Y:%s" % (click_x, click_y),
            "img_path": img,
            "mark": (click_x - bbox[0], click_y - bbox[1]),
            "desc": default_text,
            "clicked": target.get("clicked", ""),
            "clicked_from": target.get("clicked_from", ""),
            "win_title": target.get("win_title", "")
        })
        self._auto_note()

    def finish_clip(self):
        if getattr(self, "_finishing", False):
            return
        self._finishing = True
        # 先把“正在录制”的视觉提示收掉：悬浮条 + 选区红框
        ctrl = self.control
        self.control = None
        if ctrl is not None:
            try:
                ctrl.finished = True
            except Exception:
                pass
            try:
                ctrl.destroy()
            except Exception:
                pass
        fr = self.frame
        self.frame = None
        if fr is not None:
            try:
                fr.destroy()
            except Exception:
                pass
        try:
            if not self.clip:
                self.busy = False
                return
            result = self.clip.stop()
            if not result.get("video"):
                messagebox.showwarning("录制失败", "没有录到有效画面。")
                self.busy = False
                self.clip = None
                self.status_label.config(text="当前状态：录制中，已记录：%d 步" % len(self.step_data))
                return

            default_text = LocalTextGen.get_default()

            if self.clip.audio_error:
                messagebox.showwarning("录音未生效", self.clip.audio_error)

            self.add_step({
                "type": "video",
                "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                "pos": "X:%s, Y:%s" % self.record_origin,
                "video": result.get("video"),
                "audio": result.get("audio"),
                "keyframe": result.get("keyframe"),
                "duration": result.get("duration", 0),
                "audio_source": result.get("audio_source", ""),
                "desc": default_text,
                "clicked": (getattr(self, "record_target", None) or {}).get("clicked", ""),
                "clicked_from": (getattr(self, "record_target", None) or {}).get("clicked_from", ""),
                "win_title": (getattr(self, "record_target", None) or {}).get("win_title", "")
            })
            # 录完一段，顺手给这段写说明（不勾自动弹就不会打扰）
            self._auto_note()
        except Exception as e:
            log_error("片段收尾失败：%r" % e)
        finally:
            self.clip = None
            self.busy = False
            self._finishing = False
            try:
                self.control = None
            except Exception:
                pass
            if self.recording:
                self.status_label.config(text="当前状态：录制中，已记录：%d 步" % len(self.step_data))

    def add_step(self, data):
        data["step"] = len(self.step_data) + 1
        data["mode"] = self.mode.get()
        if "img_path" in data:
            img = data.pop("img_path")
            mk = data.pop("mark", None)
            if mk is not None:
                img = mark_click(img, mk[0], mk[1])
            os.makedirs(SAVE_FOLDER, exist_ok=True)
            fname = "step_%d_%s.png" % (data["step"], data["time"].replace(":", "-"))
            path = os.path.join(SAVE_FOLDER, fname)
            img.save(path)
            data["img"] = path
        # 先按 F8 写的话，贴在刚生成的这一步上
        if self.pending_note:
            data["note"] = self.pending_note
            self.pending_note = ""
        self.step_data.append(data)
        self._refresh_counts()

    @staticmethod
    def add_hyperlink(paragraph, url, text):
        part = paragraph.part
        r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
        hl = OxmlElement("w:hyperlink")
        hl.set(qn("r:id"), r_id)
        run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rPr.append(color)
        rPr.append(u)
        run.append(rPr)
        t = OxmlElement("w:t")
        t.text = text
        run.append(t)
        hl.append(run)
        paragraph._p.append(hl)

    def stop_rec(self):
        self.recording = False
        # 先收起常驻控制条，避免导出时还挂在屏幕上
        try:
            if self.session_bar is not None:
                self.session_bar.close()
                self.session_bar = None
        except Exception:
            self.session_bar = None
        if self.clip and self.clip.running:
            try:
                self.finish_clip()
            except Exception:
                pass
        self.stop_kb()
        if self.mouse_listener:
            try:
                self.mouse_listener.stop()
            except Exception:
                pass
            self.mouse_listener = None

        if not self.step_data:
            messagebox.showwarning("提示", "本次录制没有有效步骤。")
            self.reset_ui()
            return

        # 还开着的备注先收掉，别漏字
        self.commit_note_popup()
        self.last_session = SESSION_DIR
        # 先给一份清单：逐条补说明、删掉误触的废步骤，确认完再出 Word
        self._open_editor(first_run=True)
        self.reset_ui()

    def edit_and_export(self):
        """主界面按钮：对上一次记录再改一遍、再导一份 Word"""
        if self.recording:
            messagebox.showinfo("正在录制", "先按 F10 结束录制。")
            return
        if not self.step_data:
            messagebox.showinfo("还没有记录", "先录一场，再回来改。")
            return
        self.commit_note_popup()
        self._open_editor(first_run=False)

    def _open_editor(self, first_run=False):
        try:
            ed = StepEditor(self.root, self.step_data, SESSION_DIR, build_fn=self.build_docx)
        except Exception as e:
            log_error("步骤清单打开失败：%r" % (e,))
            messagebox.showerror("打开失败", "步骤清单打不开：%s" % e)
            return
        try:
            self.root.deiconify()
        except Exception:
            pass
        self.root.wait_window(ed)
        if ed.result:
            self.last_docx = ed.result
        # 取消导出也保留数据：主界面那个按钮还能接着改、接着导
        try:
            self.btn_edit.config(state=tk.NORMAL if self.step_data else tk.DISABLED)
        except Exception:
            pass

    def build_docx(self, steps, session_dir):
        """把步骤清单渲染成 Word，返回文件路径。

        有自定义说明就写自定义说明，没有就退回自动解说；
        同时把整份清单落成 steps.json，Word 出问题还能照着它重出。
        """
        doc = Document()
        style = doc.styles["Normal"]
        style.font.name = "微软雅黑"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        doc.add_heading("操作步骤教程", 0)
        mode_name_map = {
            "auto_win": "全自动-抓取当前活动窗口",
            "auto_full": "全自动-全屏截图",
            "region": "区域框选截图（支持自定义解说）",
            "region_video": "区域截图 / 区域录像",
            "shortcut": "快捷键记录"
        }
        used = []
        for it in steps:
            nm = mode_name_map.get(it.get("mode", ""), "")
            if nm and nm not in used:
                used.append(nm)
        doc.add_paragraph("录制模式：" + ("、".join(used) if used else "未标注"))
        doc.add_paragraph("总步骤数量：%d 步" % len(steps))
        noted = sum(1 for it in steps if (it.get("note") or "").strip())
        if noted:
            doc.add_paragraph("其中带自定义说明：%d 步" % noted)

        for item in steps:
            # 教程正文只要“第几步 + 点了什么 + 图 + 说明”，
            # 时间戳、鼠标坐标属于录制元信息，对看教程的人没用，不写进去
            hp = doc.add_paragraph()
            hr = hp.add_run("步骤 %s" % xml_safe(item.get("step", "?")))
            hr.bold = True
            hr.font.size = Pt(12)
            ck = xml_safe(item.get("clicked"))
            wt = xml_safe(item.get("win_title"))
            if ck:
                src_note = "（自动识别）" if item.get("clicked_from") == "识别" else ""
                doc.add_paragraph("点击对象：「%s」%s" % (ck, src_note))
            elif wt:
                doc.add_paragraph("操作窗口：" + wt)
            if wt and ck:
                doc.add_paragraph("所在窗口：" + wt)
            note = xml_safe(item.get("note"))
            desc = xml_safe(item.get("desc"))
            doc.add_paragraph("操作解说：" + (note if note else desc))
            if item.get("type") == "image" or (item.get("type") == "shortcut" and item.get("img")):
                try:
                    p = doc.add_paragraph()
                    run = p.add_run()
                    run.add_picture(item["img"], width=Inches(5.6))
                    p.alignment = 1
                except Exception:
                    doc.add_paragraph("【图片加载失败】")
            else:
                self._write_video_block(doc, item)
            doc.add_paragraph("")

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(session_dir, "操作步骤教程_%s.docx" % stamp)
        _i = 1
        while os.path.exists(out_path):
            out_path = os.path.join(session_dir, "操作步骤教程_%s_%d.docx" % (stamp, _i))
            _i += 1
        doc.save(out_path)

        # 清单留档：以后想改措辞、重出 Word，不用重录
        try:
            dump = []
            for it in steps:
                d = {k: it.get(k) for k in
                     ("step", "type", "time", "desc", "note", "clicked",
                      "clicked_from", "win_title", "duration", "audio_source", "mode")}
                for k in ("img", "video", "audio", "keyframe"):
                    p = it.get(k)
                    if p:
                        try:
                            d[k] = os.path.relpath(p, session_dir)
                        except Exception:
                            d[k] = p
                dump.append(d)
            with open(os.path.join(session_dir, "steps.json"), "w", encoding="utf-8") as f:
                json.dump(dump, f, ensure_ascii=False, indent=2)
        except Exception as e:
            log_error("步骤清单写入失败：%r" % (e,))

        return out_path

    def _write_video_block(self, doc, item):
        # 首帧作为封面图
        kf = item.get("keyframe")
        if kf and os.path.isfile(kf):
            try:
                p = doc.add_paragraph()
                run = p.add_run()
                run.add_picture(kf, width=Inches(4.2))
                p.alignment = 1
            except Exception:
                doc.add_paragraph("【视频首帧加载失败】")
        # 片段信息 + 可点击链接
        dur = item.get("duration", 0)
        src = xml_safe(item.get("audio_source"))
        info = doc.add_paragraph("录制片段：时长 %ss%s" % (dur, ("，录音来源：" + src) if src else "，无录音"))
        video = item.get("video")
        if video and os.path.isfile(video):
            p = doc.add_paragraph("视频文件：")
            try:
                self.add_hyperlink(p, Path(os.path.abspath(video)).as_uri(), os.path.basename(video))
            except Exception:
                p.add_run(os.path.basename(video))
            p.add_run("\n路径：" + os.path.abspath(video))
        else:
            doc.add_paragraph("【视频文件缺失】")
        audio = item.get("audio")
        if audio and os.path.isfile(audio):
            p = doc.add_paragraph("音频文件：")
            try:
                self.add_hyperlink(p, Path(os.path.abspath(audio)).as_uri(), os.path.basename(audio))
            except Exception:
                p.add_run(os.path.basename(audio))

    def _toast(self, text, ms=2600):
        """开始记录后的短暂提示，避免主窗口一收起就被误会成“没反应”"""
        try:
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            t = tk.Toplevel(self.root)
            t.overrideredirect(True)
            t.attributes("-topmost", True)
            t.configure(bg="#1b1b1b")
            tk.Label(t, text=text, fg="#7CFC9E", bg="#1b1b1b",
                     font=("微软雅黑", 10, "bold")).pack(padx=14, pady=8)
            t.update_idletasks()
            w, h = t.winfo_reqwidth(), t.winfo_reqheight()
            t.geometry("%dx%d+%d+%d" % (w, h, sw - w - 24, sh - h - 80))
            t.deiconify()
            t.lift()
            t.after(ms, t.destroy)
        except Exception:
            pass

    def reset_ui(self):
        try:
            if self.session_bar is not None:
                self.session_bar.close()
                self.session_bar = None
        except Exception:
            self.session_bar = None
        self.root.deiconify()
        try:
            self.root.lift()
            self.root.focus_force()
        except Exception:
            pass
        self.btn_start.config(state=tk.NORMAL, bg="#00B42A")
        self.btn_stop.config(state=tk.DISABLED, text="结束并导出 Word", bg="#1377EB")
        self.btn_edit.config(state=tk.NORMAL if self.step_data else tk.DISABLED)
        self.status_label.config(text="当前状态：未录制，已记录：%d 步" % len(self.step_data))
        self.path_label.config(text="输出根目录：" + OUTPUT_ROOT + "（每场录制自动新建子目录）")

    def clear_all(self):
        self.step_data.clear()
        self.btn_edit.config(state=tk.DISABLED)
        self.status_label.config(text="当前状态：未录制，已记录：0 步")
        messagebox.showinfo("完成", "所有步骤记录已清空。")


if __name__ == "__main__":
    root = tk.Tk()
    app = DualModeRecorder(root)
    root.mainloop()



