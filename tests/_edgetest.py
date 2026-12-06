# -*- coding: utf-8 -*-
"""真鼠标：拖角/拖边改大小，确认红边框不抢鼠标"""
import os, sys, time, ctypes
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ctypes.windll.shcore.SetProcessDpiAwareness(2)
u = ctypes.windll.user32
import tkinter as tk
import 步骤记录器 as R

P = F = 0
def check(name, ok, extra=""):
    global P, F
    if ok: P += 1; print("  [PASS] %s  %s" % (name, extra), flush=True)
    else:  F += 1; print("  [FAIL] %s  %s" % (name, extra), flush=True)

class MI(ctypes.Structure):
    _fields_ = [("dx", ctypes.c_long), ("dy", ctypes.c_long), ("mouseData", ctypes.c_ulong),
                ("dwFlags", ctypes.c_ulong), ("time", ctypes.c_ulong),
                ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong))]
class IN(ctypes.Structure):
    class U(ctypes.Union):
        _fields_ = [("mi", MI)]
    _anonymous_ = ("u",)
    _fields_ = [("type", ctypes.c_ulong), ("u", U)]

def mouse(flag, x=None, y=None):
    if x is not None: u.SetCursorPos(int(x), int(y))
    i = IN(type=0, mi=MI(0, 0, 0, flag, 0, None))
    u.SendInput(1, ctypes.byref(i), ctypes.sizeof(IN))

def drag(x1, y1, x2, y2, steps=10):
    u.SetCursorPos(x1, y1); time.sleep(0.2)
    mouse(0x0002)
    for i in range(1, steps + 1):
        mouse(0x0001, int(x1 + (x2 - x1) * i / steps), int(y1 + (y2 - y1) * i / steps))
        time.sleep(0.035)
    mouse(0x0004); time.sleep(0.2)

if os.path.exists(R.SIZE_CFG): os.remove(R.SIZE_CFG)
root = tk.Tk(); root.withdraw(); root.update()
sel = R.RegionSelector(); root.update(); time.sleep(0.4)

print("[1] 拖右下角放大")
drag(300, 300, 700, 600)
root.update()
b0 = sel.sel
check("初始框 400×300", b0 and (b0[2]-b0[0], b0[3]-b0[1]) == (400, 300), b0)
drag(b0[2], b0[3], b0[2] + 100, b0[3] + 60)
root.update()
check("拖角后变大", sel.sel[2] - sel.sel[0] > 480, (sel.sel[2]-sel.sel[0], sel.sel[3]-sel.sel[1]))

print("[2] 拖右边框加宽")
b1 = sel.sel
drag(b1[2], (b1[1] + b1[3]) // 2, b1[2] - 80, (b1[1] + b1[3]) // 2)
root.update()
check("拖右边变窄", sel.sel[2] - sel.sel[0] < b1[2] - b1[0], (sel.sel[2]-sel.sel[0], sel.sel[3]-sel.sel[1]))

print("[3] 拖左下角")
b2 = sel.sel
drag(b2[0], b2[3], b2[0] - 60, b2[3] - 40)
root.update()
check("左下角生效", (sel.sel[0], sel.sel[3]) != (b2[0], b2[3]), (sel.sel[0], sel.sel[3]))

print("[4] 点边框内侧仍能移动")
b3 = sel.sel
cx, cy = (b3[0] + b3[2]) // 2, (b3[1] + b3[3]) // 2
drag(cx, cy, cx + 50, cy + 30)
root.update()
check("移动生效", sel.sel[0] == b3[0] + 50, (b3[:2], sel.sel[:2]))

try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)
