# -*- coding: utf-8 -*-
"""真实鼠标操作框选：验证遮罩能收到拖动、实红边框不挡鼠标"""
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
    if x is not None:
        u.SetCursorPos(int(x), int(y))
    i = IN(type=0, mi=MI(0, 0, 0, flag, 0, None))
    u.SendInput(1, ctypes.byref(i), ctypes.sizeof(IN))

def drag(x1, y1, x2, y2, steps=12):
    u.SetCursorPos(x1, y1); time.sleep(0.12)
    mouse(0x0002)
    for i in range(1, steps + 1):
        mouse(0x0001, int(x1 + (x2 - x1) * i / steps), int(y1 + (y2 - y1) * i / steps))
        time.sleep(0.03)
    mouse(0x0004)
    time.sleep(0.15)

if os.path.exists(R.SIZE_CFG):
    os.remove(R.SIZE_CFG)

root = tk.Tk()
root.withdraw()
root.update()
sel = R.RegionSelector()
root.update()
time.sleep(0.4)

print("[1] 真实鼠标框选")
drag(300, 300, 900, 750)
root.update()
check("框选被记录", bool(sel.sel), sel.sel)
if sel.sel:
    check("尺寸≈600×450", abs((sel.sel[2]-sel.sel[0]) - 600) <= 3 and abs((sel.sel[3]-sel.sel[1]) - 450) <= 3,
          (sel.sel[2]-sel.sel[0], sel.sel[3]-sel.sel[1]))
    check("红边框窗口已就位", getattr(sel, "_bwin", None) is not None)
    geo = sel._bwin.geometry()
    check("边框跟随到选区", sel._bwin.winfo_width() - 600 >= 4, geo)

print("[2] 框内拖动移动（真鼠标）")
before = sel.sel
cx = (before[0] + before[2]) // 2
cy = (before[1] + before[3]) // 2
drag(cx, cy, cx + 80, cy + 40)
root.update()
check("位置变了", sel.sel[:2] != before[:2], "%s → %s" % (before[:2], sel.sel[:2]))
check("尺寸没变", (sel.sel[2]-sel.sel[0], sel.sel[3]-sel.sel[1]) == (before[2]-before[0], before[3]-before[1]),
      (sel.sel[2]-sel.sel[0], sel.sel[3]-sel.sel[1]))

# 存一张实拍给用户看
from PIL import ImageGrab
full = ImageGrab.grab()
x1, y1, x2, y2 = sel.sel
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_out_选框.png")
full.crop((max(0, x1 - 50), max(0, y1 - 50), min(full.width, x2 + 50), min(full.height, y2 + 50))).save(out)
print("   已保存实拍:", out)

print("[3] 回车确认 + 样式记忆")
sel.root.event_generate("<Return>")
time.sleep(0.2)
root.update()
check("回车后拿到 bbox", bool(sel.bbox), sel.bbox)
check("尺寸已写入配置", os.path.exists(R.SIZE_CFG))
try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)
