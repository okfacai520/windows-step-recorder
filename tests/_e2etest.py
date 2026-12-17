# -*- coding: utf-8 -*-
"""端到端回归：真点击 → 选区 → 截图/录像 → 导出 Word（三模式，含耗时监控）"""
import os, sys, json, time, ctypes, subprocess, glob
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
ctypes.windll.shcore.SetProcessDpiAwareness(2)
u = ctypes.windll.user32
import tkinter as tk
from PIL import Image
import win32gui, win32con
import 步骤记录器 as R

PY = sys.executable
HERE = os.path.dirname(os.path.abspath(__file__))
P = F = 0
def check(name, ok, extra=""):
    global P, F
    if ok:
        P += 1; print("  [PASS] %s  %s" % (name, extra), flush=True)
    else:
        F += 1; print("  [FAIL] %s  %s" % (name, extra), flush=True)

INFOS, WARNS, ERRS = [], [], []
R.messagebox.showinfo = lambda t, m, **k: INFOS.append((t, m))
R.messagebox.showwarning = lambda t, m, **k: WARNS.append((t, m))
R.messagebox.showerror = lambda t, m, **k: ERRS.append((t, m))

class MI(ctypes.Structure):
    _fields_ = [("dx", ctypes.c_long), ("dy", ctypes.c_long), ("mouseData", ctypes.c_ulong),
                ("dwFlags", ctypes.c_ulong), ("time", ctypes.c_ulong),
                ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong))]
class IN(ctypes.Structure):
    class U(ctypes.Union):
        _fields_ = [("mi", MI)]
    _anonymous_ = ("u",)
    _fields_ = [("type", ctypes.c_ulong), ("u", U)]

def real_click(x, y):
    u.SetCursorPos(int(x), int(y))
    time.sleep(0.15)
    for flag in (2, 4):
        i = IN(type=0, mi=MI(0, 0, 0, flag, 0, None))
        u.SendInput(1, ctypes.byref(i), ctypes.sizeof(IN))
        time.sleep(0.06)

def focus(hwnd):
    for fn in (lambda: win32gui.ShowWindow(hwnd, win32con.SW_RESTORE),
               lambda: win32gui.SetForegroundWindow(hwnd),
               lambda: u.SwitchToThisWindow(hwnd, True)):
        try:
            fn()
        except Exception:
            pass
        time.sleep(0.25)
        if win32gui.GetForegroundWindow() == hwnd:
            return True
    return win32gui.GetForegroundWindow() == hwnd

class E:
    def __init__(self, x, y):
        self.x, self.y = x, y

geo = os.path.join(HERE, "_geo.json")
cnt = os.path.join(HERE, "_cnt.txt")
for p in (geo, cnt):
    if os.path.exists(p):
        os.remove(p)
tgt = subprocess.Popen([PY, os.path.join(HERE, "_target.py"), geo, cnt], cwd=HERE)
t0 = time.time()
while not os.path.exists(geo) and time.time() - t0 < 15:
    time.sleep(0.2)
check("目标窗口就绪", os.path.exists(geo))
g = json.load(open(geo, encoding="utf-8"))
time.sleep(0.8)
hwnd_t = win32gui.FindWindow(None, "测试目标窗口")
check("找到目标窗口并置前", bool(hwnd_t) and focus(hwnd_t), hwnd_t)

root = tk.Tk()
app = R.DualModeRecorder(root)
root.update()
# 新版停止后会先弹“导出前清单”（模态），自动化里跳过它，直接渲染 Word；
# 清单窗本身由 _notetest.py 覆盖
app._open_editor = lambda first_run=False: app.build_docx(app.step_data, R.SESSION_DIR)
# 关掉区域模式的自动说明框，保持本测试的点击节奏可预测（弹窗行为见 _notetest.py）
app.auto_note_var.set(False)

def drive_sel(timeout=12, drag=None):
    """等选区窗口出现：有预设框就直接确认，没有就按 drag 拖一个"""
    t0 = time.time()
    def tick():
        sel = getattr(app, "_modal_sel", None)
        if sel is not None:
            if sel.sel:
                x0, y0 = sel.sel[0], sel.sel[1]
                sel.on_press(E(x0 + 5, y0 + 5))
                sel.on_drag(E(x0 + 5, y0 + 5))
                sel.on_release(E(x0 + 5, y0 + 5))
            elif drag:
                sel.on_press(E(drag[0], drag[1]))
                sel.on_drag(E(drag[2], drag[3]))
                sel.on_release(E(drag[2], drag[3]))
            else:
                root.after(50, tick); return
            sel._accept()
            return
        if time.time() - t0 < timeout:
            root.after(50, tick)
    root.after(50, tick)

def wait(cond, limit=25):
    t0 = time.time()
    while time.time() - t0 < limit:
        root.update(); time.sleep(0.03)
        if cond():
            return time.time() - t0
    return -1

# ================= A. 区域截图 =================
print("[A] 区域截图（首次：拖 600×450，记住尺寸）", flush=True)
cfg = os.path.join(R.BASE_DIR, "选区尺寸.json")
if os.path.exists(cfg):
    os.remove(cfg)
app.mode.set("region")
old_dirs = set(os.listdir(R.OUTPUT_ROOT)) if os.path.isdir(R.OUTPUT_ROOT) else set()
app.start_rec()
drive_sel(drag=(120, 140, 720, 590))
real_click(g["x"], g["y"])
el = wait(lambda: bool(app.step_data), 25)
check("点击→出步骤 用时 %.1fs" % el, el >= 0 and el < 12, "%.2f" % el)
check("点击真的执行了", os.path.exists(cnt) and open(cnt).read().strip() == "1",
      open(cnt).read().strip() if os.path.exists(cnt) else "无")
check("1 个截图步骤", len(app.step_data) == 1, len(app.step_data))
if app.step_data:
    im = Image.open(app.step_data[0]["img"])
    check("截图尺寸=选区 600×450", im.size == (600, 450), im.size)
new_dirs = [d for d in os.listdir(R.OUTPUT_ROOT) if d not in old_dirs]
check("新建独立目录", len(new_dirs) == 1, new_dirs)
sess = os.path.join(R.OUTPUT_ROOT, new_dirs[0]) if new_dirs else R.SESSION_DIR

t1 = time.time()
app.events.put(("finish", None))
el = wait(lambda: not app.recording, 30)
check("停止导出 用时 %.1fs" % (time.time() - t1), 0 <= el < 10, "%.2f" % el)
check("导出无错误弹窗", not ERRS, ERRS)
docx = glob.glob(os.path.join(sess, "操作步骤教程_*.docx"))
check("Word 在本次目录", len(docx) == 1, os.path.basename(docx[0]) if docx else "")
if docx:
    from docx import Document
    txt = "\n".join(p.text for p in Document(docx[0]).paragraphs)
    check("正文有步骤 1", "步骤 1" in txt)
    check("无时间戳/坐标", "时间：" not in txt and "点击位置" not in txt)
d = json.load(open(cfg, encoding="utf-8"))
check("尺寸已记忆 600×450", d["w"] == 600 and d["h"] == 450, d)

# ================= B. 区域录像 =================
print("[B] 区域录像（沿用记忆尺寸，录 3 秒）", flush=True)
app.mode.set("region_video")
app.audio_source.set("none")
R.RegionActionDialog.ask = lambda self: "video"
old_dirs = set(os.listdir(R.OUTPUT_ROOT))
app.start_rec()
drive_sel()
real_click(g["x"], g["y"])
el = wait(lambda: bool(app.clip and app.clip.running), 25)
check("录像启动 用时 %.1fs" % el, el >= 0 and el < 12, "%.2f" % el)
check("选区红框出现", getattr(app, "frame", None) is not None)
check("悬浮控制条出现", getattr(app, "control", None) is not None)
time.sleep(3.0); root.update()
app.events.put(("stop", None))
el = wait(lambda: not (app.clip and app.clip.running), 40)
check("停止并合成 用时 %.1fs" % el, el >= 0 and el < 20, "%.2f" % el)
vsteps = [s for s in app.step_data if s.get("type") == "video"]
check("生成视频步骤", len(vsteps) == 1, len(vsteps))
if vsteps:
    v = vsteps[0]["video"]
    check("mp4 非空", bool(v) and os.path.isfile(v) and os.path.getsize(v) > 10000,
          "%s %dB" % (os.path.basename(v) if v else "", os.path.getsize(v) if v else 0))
    check("时长≥2s", vsteps[0].get("duration", 0) >= 2, vsteps[0].get("duration"))
    kf = vsteps[0].get("keyframe")
    check("首帧同尺寸 600×450", bool(kf) and os.path.isfile(kf) and Image.open(kf).size == (600, 450),
          Image.open(kf).size if kf and os.path.isfile(kf) else None)
check("悬浮条已关闭", getattr(app, "control", None) is None)
check("红框已关闭", getattr(app, "frame", None) is None)
app.events.put(("finish", None))
el = wait(lambda: not app.recording, 30)
check("第二场导出 用时 %.1fs" % el, 0 <= el < 10, "%.2f" % el)
docs2 = sorted(glob.glob(os.path.join(R.SESSION_DIR, "操作步骤教程_*.docx")))
check("第二场独立目录", bool(docs2) and os.path.dirname(docs2[-1]) != sess,
      os.path.basename(os.path.dirname(docs2[-1])) if docs2 else "")
if docs2:
    from docx import Document
    txt = "\n".join(p.text for p in Document(docs2[-1]).paragraphs)
    check("文档含视频块", "录制片段" in txt and "视频文件" in txt)

# ================= C. 全自动窗口 =================
print("[C] 全自动-抓当前窗口", flush=True)
app.mode.set("auto_win")
app.start_rec()
check("目标窗口在前台", focus(hwnd_t))
check("鼠标命中目标窗口",
      win32gui.GetAncestor(win32gui.WindowFromPoint((g["x"], g["y"])), 2) == hwnd_t)
real_click(g["x"], g["y"])
el = wait(lambda: bool(app.step_data), 25)
check("全自动 用时 %.1fs" % el, el >= 0 and el < 12, "%.2f" % el)
check("全自动记 1 步", len(app.step_data) == 1, len(app.step_data))
if app.step_data:
    im = Image.open(app.step_data[0]["img"])
    check("抓的是窗口不是全屏", im.size[0] < app.root.winfo_screenwidth() // 2, im.size)
check("点击计数已累加", os.path.exists(cnt) and int(open(cnt).read().strip()) >= 2,
      open(cnt).read().strip() if os.path.exists(cnt) else "无")
app.events.put(("finish", None))
wait(lambda: not app.recording, 30)
check("全程无错误弹窗", not ERRS, ERRS)

try:
    app._closing = True
    root.destroy()
except Exception:
    pass
tgt.terminate()
print("=" * 60, flush=True)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)
