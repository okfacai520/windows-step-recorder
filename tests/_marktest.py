# -*- coding: utf-8 -*-
"""点击标注测试：单元 + 区域截图 + 全屏 + 抓窗口 三种真实路径"""
import os, sys, time, ctypes, glob, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
ctypes.windll.shcore.SetProcessDpiAwareness(2)
import tkinter as tk
from PIL import Image, ImageGrab
import 步骤记录器 as R

P = F = 0
def check(name, ok, extra=""):
    global P, F
    if ok: P += 1; print("  [PASS] %s  %s" % (name, extra), flush=True)
    else:  F += 1; print("  [FAIL] %s  %s" % (name, extra), flush=True)

HERE = os.path.dirname(os.path.abspath(__file__))
R.new_session_dir()   # 必须用全新场目录，否则会读到上一次残留的 step_*.png
for _old in glob.glob(os.path.join(R.SAVE_FOLDER, "step_*.png")):
    try:
        os.remove(_old)
    except Exception:
        pass
PROJ = r"C:\Users\Administrator\Doubao\chats\2026-12-03\new-chat"

# 把弹窗全部替换成“记录”，否则会卡住主循环
ERRS = []
R.messagebox.showinfo = lambda *a, **k: ERRS.append(("info", a))
R.messagebox.showwarning = lambda *a, **k: ERRS.append(("warn", a))
R.messagebox.showerror = lambda *a, **k: ERRS.append(("error", a))


def has_red_near(img, x, y, r=26):
    """在 (x,y) 周围 r 像素内找“红圈”像素"""
    px = img.load()
    for yy in range(max(0, y - r), min(img.height, y + r + 1)):
        for xx in range(max(0, x - r), min(img.width, x + r + 1)):
            p = px[xx, yy]
            if p[0] > 200 and 120 < p[1] < 235 and p[2] < 100:
                return True
    return False


def count_red(img):
    n = 0
    px = img.load()
    step = 3
    for yy in range(0, img.height, step):
        for xx in range(0, img.width, step):
            p = px[xx, yy]
            if p[0] > 200 and 120 < p[1] < 235 and p[2] < 100:
                n += 1
    return n


print("[1] mark_click 单元")
white = Image.new("RGB", (400, 300), (245, 245, 245))
out = R.mark_click(white, 100, 150)
check("尺寸不变", out.size == (400, 300), out.size)
check("点击处有红", has_red_near(out, 100, 150), "")
check("远处没红", not has_red_near(out, 300, 60, r=40), "")
check("原图未被改", not has_red_near(white, 100, 150), "")
# 圈的位置：半径 24 的圈应在 (124,150) 附近有红，而 (100,150) 中心是红点
check("中心有琥珀点", out.getpixel((100, 150))[0] > 200 and out.getpixel((100, 150))[2] < 100, out.getpixel((100, 150)))
# 越界点击（离画面太远）不画
far = R.mark_click(white.copy(), 900, 900)
check("画面外点击不画", not has_red_near(far, 380, 280, r=20), "")
# 贴边点击仍然画（截到边缘时也能看到）
edge = R.mark_click(white.copy(), 2, 2)
check("贴边点击画得出来", has_red_near(edge, 10, 10, r=26), "")
# 深色背景也能看清（白圈打底）
dark = Image.new("RGB", (200, 200), (20, 20, 20))
dark2 = R.mark_click(dark, 100, 100)
check("深色底有白圈", any(dark2.getpixel((100 + dx, 100))[0] > 220 for dx in range(18, 30)), "")

print("[2] 区域截图模式：标注落在真实点击点")
if os.path.exists(R.SIZE_CFG):
    os.remove(R.SIZE_CFG)
root = tk.Tk(); root.withdraw(); root.update()
app = R.DualModeRecorder(root)
root.update()
app.recording = True

app.mode.set("region_shot")
click = (700, 500)
bbox = (400, 350, 1000, 800)   # 600 × 450，点 (700,500) 落在框内 → 局部 (300,150)

def tick():
    sel = getattr(app, "_modal_sel", None)
    if sel is not None:
        sel.sel = bbox
        sel._paint(sel.sel)
        sel._accept()
        return
    root.after(40, tick)
root.after(40, tick)
app.do_capture(*click)
t0 = time.time()
while app.busy and time.time() - t0 < 15:
    root.update(); time.sleep(0.03)
root.update()

imgs = sorted(glob.glob(os.path.join(R.SAVE_FOLDER, "step_*.png")), key=os.path.getmtime)
check("生成了截图", bool(imgs), imgs[-1] if imgs else None)
if imgs:
    im = Image.open(imgs[-1])
    check("截图尺寸=选区", im.size == (600, 450), im.size)
    check("点击点(局部300,150)有标记", has_red_near(im, 300, 150), "")
    check("别处没有红圈", not has_red_near(im, 60, 380, r=30), "")
    im.save(os.path.join(PROJ, "标注_区域截图.png"))

print("[3] 全屏模式：标注落在屏幕坐标上")
app.mode.set("auto_full")
click2 = (600, 500)
app.do_capture(*click2)
t0 = time.time()
while app.busy and time.time() - t0 < 20:
    root.update(); time.sleep(0.03)
root.update()
imgs = sorted(glob.glob(os.path.join(R.SAVE_FOLDER, "step_*.png")), key=os.path.getmtime)
last = imgs[-1]
im = Image.open(last)
check("全屏图比区域图大", im.size[0] > 1000, im.size)
check("全屏图中(600,500)有标记", has_red_near(im, 600, 500), "")
im.crop((450, 350, 750, 650)).save(os.path.join(PROJ, "标注_全屏截图.png"))

print("[4] 抓窗口模式：标注要减去窗口左上角")
import subprocess
geo = os.path.join(HERE, "_geo.json"); cnt = os.path.join(HERE, "_cnt.txt")
for p in (geo, cnt):
    if os.path.exists(p): os.remove(p)
tgt = subprocess.Popen([sys.executable, os.path.join(HERE, "_target.py"), geo, cnt], cwd=HERE)
t0 = time.time()
while not os.path.exists(geo) and time.time() - t0 < 15:
    time.sleep(0.2)
import win32gui, win32con
hwnd = win32gui.FindWindow(None, "测试目标窗口")

def force_focus(h, limit=8.0):
    """SetForegroundWindow 常被系统拒绝（前台锁），这里用 AttachThreadInput + ALT 键解锁"""
    u = ctypes.windll.user32
    t0 = time.time()
    while time.time() - t0 < limit:
        if win32gui.GetForegroundWindow() == h:
            return True
        try:
            fg = u.GetForegroundWindow()
            ft = u.GetWindowThreadProcessId(fg, None)
            tt = u.GetWindowThreadProcessId(h, None)
            if ft and tt and ft != tt:
                u.AttachThreadInput(tt, ft, True)
            u.SetForegroundWindow(h)
            u.BringWindowToTop(h)
            u.SetFocus(h)
            if ft and tt and ft != tt:
                u.AttachThreadInput(tt, ft, False)
            # ALT 轻敲一下，解除系统的前台锁定
            u.keybd_event(0x12, 0, 0, 0)
            u.keybd_event(0x12, 0, 2, 0)
            u.SetForegroundWindow(h)
        except Exception:
            pass
        time.sleep(0.2)
    return win32gui.GetForegroundWindow() == h

ok = force_focus(hwnd)
fg = win32gui.GetForegroundWindow()
check("目标窗口在前台", ok, "%s / 实际前台=%r" % (ok, win32gui.GetWindowText(fg)))
g = json.load(open(geo, encoding="utf-8"))
bx, by = int(g["x"]), int(g["y"])          # 目标窗口里按钮的中心点
app.mode.set("auto_win")
app.do_capture(bx, by)
t0 = time.time()
while app.busy and time.time() - t0 < 20:
    root.update(); time.sleep(0.03)
root.update()
imgs = sorted(glob.glob(os.path.join(R.SAVE_FOLDER, "step_*.png")), key=os.path.getmtime)
im = Image.open(imgs[-1])
win = win32gui.GetWindowRect(hwnd)
cw, ch = win32gui.GetClientRect(hwnd)[2:]
check("抓的是客户区大小", im.size == (cw, ch), (im.size, (cw, ch)))
ox, oy = R.capture_active_window.last_rect
lx, ly = bx - ox, by - oy
check("窗口内局部坐标有标记", has_red_near(im, lx, ly, r=8), (lx, ly))
check("标记中心就是点击点", im.getpixel((lx, ly))[0] > 200 and im.getpixel((lx, ly))[2] < 100,
      im.getpixel((lx, ly)))
check("左上角无标记", not has_red_near(im, 8, 8, r=12), "")
im.save(os.path.join(PROJ, "标注_窗口截图.png"))

try: tgt.terminate()
except Exception: pass
print("[5] 无错误弹窗")
check("全程无弹窗", not ERRS, ERRS)

try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)

