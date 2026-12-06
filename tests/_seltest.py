# -*- coding: utf-8 -*-
"""RegionSelector 全功能测试：比例 / 移动 / 自由缩放 / 固定尺寸 / 记忆 / 确认取消"""
import os, sys, json, time, ctypes
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ctypes.windll.shcore.SetProcessDpiAwareness(2)
import tkinter as tk
import 步骤记录器 as R

P = F = 0
def check(name, ok, extra=""):
    global P, F
    if ok:
        P += 1; print("  [PASS] %s  %s" % (name, extra))
    else:
        F += 1; print("  [FAIL] %s  %s" % (name, extra))

class E:
    def __init__(self, x, y):
        self.x, self.y = x, y

def drag(s, x1, y1, x2, y2, rel=True):
    s.on_press(E(x1, y1))
    s.on_drag(E(x2, y2))
    if rel:
        s.on_release(E(x2, y2))

CFG = R.SIZE_CFG
if os.path.exists(CFG):
    os.remove(CFG)

root = tk.Tk()
root.withdraw()
root.update()

print("[1] 自由框选")
s = R.RegionSelector(); root.update()
drag(s, 100, 100, 500, 400)
check("框选结果正确", s.sel == (100, 100, 500, 400), s.sel)
s.cancel()

print("[2] 16:9 比例约束")
s = R.RegionSelector(); root.update()
s._set_ratio("16:9", 16 / 9)
drag(s, 100, 100, 500, 400)
w = s.sel[2] - s.sel[0]; h = s.sel[3] - s.sel[1]
check("宽高符合 16:9", abs(w / h - 16 / 9) < 0.02, "%dx%d" % (w, h))
check("比例名显示", s.ratio_name == "16:9")
s.cancel()

print("[3] 框内拖动移动")
s = R.RegionSelector(); root.update()
s._set_ratio("自由", 0.0)
drag(s, 200, 200, 600, 500)
before = (s.sel[2] - s.sel[0], s.sel[3] - s.sel[1])
s.on_press(E(400, 350)); s.on_drag(E(450, 380)); s.on_release(E(450, 380))
after = (s.sel[2] - s.sel[0], s.sel[3] - s.sel[1])
check("尺寸不变", before == after, "%s→%s" % (before, after))
check("位置右移 50", s.sel[0] == 250, s.sel)
check("位置下移 30", s.sel[1] == 230, s.sel)
s.on_press(E(400, 350)); s.on_drag(E(99999, 99999)); s.on_release(E(99999, 99999))
check("拖出屏幕被夹住", s.sel[2] <= s.sw and s.sel[3] <= s.sh, s.sel)
s.cancel()

print("[4] 固定尺寸：框外拖动尺寸不变")
s = R.RegionSelector(); root.update()
s.lock_var.set(True); s.fixed = (400, 300)
s.on_press(E(50, 60))
check("按下即摆出 400×300", (s.sel[2]-s.sel[0], s.sel[3]-s.sel[1]) == (400, 300), s.sel)
s.on_drag(E(300, 260)); s.on_release(E(300, 260))
check("拖动后尺寸仍 400×300", (s.sel[2]-s.sel[0], s.sel[3]-s.sel[1]) == (400, 300), s.sel)
check("位置跟随", s.sel[0] == 300 and s.sel[1] == 260, s.sel)
check("固定时不显示缩放柄", len(s.handles) == 0, len(s.handles))
s.cancel()

print("[5] 自由缩放：拖角 / 拖边")
s = R.RegionSelector(); root.update()
s.lock_var.set(False)
drag(s, 100, 100, 500, 400)
check("自由拖动不会偷偷锁比例", s.ratio == 0.0 and s.ratio_name == "自由", s.ratio_name)
check("自由模式有 8 个手柄", len(s.handles) == 8, len(s.handles))
hnd = s._handle_at(500, 400)
check("右下角命中 se", hnd == "se", hnd)
s.on_press(E(500, 400)); s.on_drag(E(700, 600)); s.on_release(E(700, 600))
check("拖角放大", (s.sel[2]-s.sel[0], s.sel[3]-s.sel[1]) == (600, 500), s.sel)
check("左下角命中 sw", s._handle_at(100, 600) == "sw", s._handle_at(100, 600))
x2 = s.sel[2]; cy = (s.sel[1] + s.sel[3]) // 2
check("右边命中 e", s._handle_at(x2, cy) == "e", s._handle_at(x2, cy))
s.on_press(E(x2, cy)); s.on_drag(E(x2 + 100, cy)); s.on_release(E(x2 + 100, cy))
check("拖右边框加宽 100", (s.sel[2]-s.sel[0]) == 700, s.sel)
s.cancel()

print("[6] 比例下的缩放仍守比例")
s = R.RegionSelector(); root.update()
s.lock_var.set(False)
s._set_ratio("16:9", 16 / 9)
drag(s, 100, 100, 500, 325)
s.on_press(E(500, 325)); s.on_drag(E(660, 325)); s.on_release(E(660, 325))
w = s.sel[2]-s.sel[0]; h = s.sel[3]-s.sel[1]
check("缩放后仍 16:9", abs(w / h - 16 / 9) < 0.02, "%dx%d" % (w, h))
s.cancel()

print("[7] 宽高输入精确设定")
s = R.RegionSelector(); root.update()
s.w_var.set("800"); s.h_var.set("450"); s._apply_wh()
check("尺寸=800×450", (s.sel[2]-s.sel[0], s.sel[3]-s.sel[1]) == (800, 450), s.sel)
check("自动锁定", s.lock_var.get())
check("自动认出 16:9", s.ratio_name == "16:9", s.ratio_name)
check("固定后无手柄", len(s.handles) == 0)

print("[8] 确认保存 + 下次同尺寸")
s._accept()
check("bbox 返回", s.bbox == s.sel, s.bbox)
check("写入配置文件", os.path.exists(CFG))
d = json.load(open(CFG, encoding="utf-8"))
check("文件内容正确", d["w"] == 800 and d["h"] == 450, d)
s2 = R.RegionSelector(); root.update()
check("新实例自动同尺寸", s2.sel and (s2.sel[2]-s2.sel[0], s2.sel[3]-s2.sel[1]) == (800, 450), s2.sel)
check("新实例默认锁定", s2.lock_var.get())

print("[9] 双击确认 / Esc 取消")
s2.on_press(E(s2.sel[0] + 100, s2.sel[1] + 100))
s2.on_press(E(s2.sel[0] + 100, s2.sel[1] + 100))
check("双击框内＝确认", s2.bbox is not None, s2.bbox)

s3 = R.RegionSelector(); root.update()
drag(s3, 100, 100, 400, 300)
s3.cancel()
check("Esc/取消后 bbox=None", s3.bbox is None)

print("[10] 看门狗不误杀已有选区")
s4 = R.RegionSelector(); root.update()
s4._watchdog()
alive = True
try:
    alive = bool(s4.root.winfo_exists())
except Exception:
    alive = False
check("有选区时保持存活", alive)
s4.cancel()

print("[11] 确认后不再有残留窗口")
root.update()
tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
check("无残留 Toplevel", len(tops) == 0, len(tops))

try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)
