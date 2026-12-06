# -*- coding: utf-8 -*-
"""录音四选一 + 真实 F9/F10 热键回归"""
import os, sys, time, ctypes, subprocess, glob, json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ctypes.windll.shcore.SetProcessDpiAwareness(2)
u = ctypes.windll.user32
import tkinter as tk
from PIL import Image
import 步骤记录器 as R

P = F = 0
def check(name, ok, extra=""):
    global P, F
    if ok:
        P += 1; print("  [PASS] %s  %s" % (name, extra), flush=True)
    else:
        F += 1; print("  [FAIL] %s  %s" % (name, extra), flush=True)

R.messagebox.showinfo = lambda *a, **k: None
R.messagebox.showwarning = lambda *a, **k: print("   [warn]", a[1], flush=True)
R.messagebox.showerror = lambda *a, **k: print("   [ERR]", a[1], flush=True)
R.simpledialog.askstring = lambda *a, **k: None

FFMPEG = None
try:
    import imageio_ffmpeg
    FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
except Exception:
    pass

def audio_streams(path):
    if not FFMPEG or not path or not os.path.isfile(path):
        return -1
    p = subprocess.run([FFMPEG, "-hide_banner", "-i", path], capture_output=True,
                       text=True, encoding="utf-8", errors="ignore")
    return p.stderr.count("Audio:")

def video_info(path):
    p = subprocess.run([FFMPEG, "-hide_banner", "-i", path], capture_output=True,
                       text=True, encoding="utf-8", errors="ignore")
    return p.stderr

print("[1] 录音四选一")
import wave
import winsound
import numpy as np

# 造一个 1kHz 提示音，用来验证“电脑声音”确实能录进去
_tone = os.path.join(R.BASE_DIR, "_tone.wav")
_sr = 44100
_t = np.linspace(0, 2.0, int(_sr * 2.0), False)
with wave.open(_tone, "wb") as f:
    f.setnchannels(1); f.setsampwidth(2); f.setframerate(_sr)
    f.writeframes((np.sin(2 * np.pi * 1000 * _t) * 0.35 * 32767).astype("<i2").tobytes())

for src, want, tone_on, note in (("none", 0, False, "不录音"),
                                 ("mic", 1, False, "麦克风"),
                                 ("system", 1, True, "电脑声音（有声音播放）"),
                                 ("both", 1, False, "两者（电脑静音，靠麦克风）")):
    R.new_session_dir()
    tag = "t_" + src
    cr = R.ClipRecorder((200, 200, 800, 650), fps=10, with_audio=(src != "none"), audio_source=src)
    ok = cr.start(tag)
    check("%s 启动" % note, ok, cr.error or "")
    if tone_on:
        winsound.PlaySound(_tone, winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_LOOP)
    time.sleep(2.4)
    if tone_on:
        winsound.PlaySound(None, winsound.SND_PURGE)
    res = cr.stop()
    v = res.get("video")
    check("%s 出 mp4" % note, bool(v) and os.path.isfile(v) and os.path.getsize(v) > 5000,
          "%dB" % (os.path.getsize(v) if v else 0))
    n = audio_streams(v)
    if want == 0:
        check("%s 无音轨" % note, n == 0, n)
    else:
        check("%s 有音轨" % note, n >= 1, n)
    check("%s 时长正常" % note, 1.5 <= res.get("duration", 0) <= 6, res.get("duration"))

try:
    os.remove(_tone)
except Exception:
    pass

print("[2] 真实 F9 / F10")
class E:
    def __init__(self, x, y): self.x, self.y = x, y

root = tk.Tk()
app = R.DualModeRecorder(root)
root.update()
app.mode.set("region_video")
app.audio_source.set("none")
R.RegionActionDialog.ask = lambda self: "video"

def key(vk):
    u.keybd_event(vk, 0, 0, 0); time.sleep(0.05)
    u.keybd_event(vk, 0, 2, 0); time.sleep(0.05)

def tick():
    sel = getattr(app, "_modal_sel", None)
    if sel is not None and sel.mode is None:
        if sel.sel:
            x0, y0 = sel.sel[0], sel.sel[1]
            sel.on_press(E(x0 + 5, y0 + 5)); sel.on_drag(E(x0 + 5, y0 + 5)); sel.on_release(E(x0 + 5, y0 + 5))
        else:
            sel.on_press(E(200, 200)); sel.on_drag(E(700, 600)); sel.on_release(E(700, 600))
        sel._accept(); return
    root.after(50, tick)

old_dirs = set(os.listdir(R.OUTPUT_ROOT))
app.start_rec()
root.after(50, tick)
app.events.put(("click", (400, 400)))
t0 = time.time()
while time.time() - t0 < 20 and not (app.clip and app.clip.running):
    root.update(); time.sleep(0.03)
check("录像已开始", bool(app.clip and app.clip.running))

time.sleep(1.2)
key(0x78)   # F9
t0 = time.time()
while time.time() - t0 < 20 and (app.clip and app.clip.running):
    root.update(); time.sleep(0.03)
check("F9 真的停住了", not (app.clip and app.clip.running), "%.2fs" % (time.time() - t0))
check("F9 后悬浮条消失", getattr(app, "control", None) is None)
check("F9 后红框消失", getattr(app, "frame", None) is None)
check("F9 后生成视频步骤", any(s.get("type") == "video" for s in app.step_data), len(app.step_data))

time.sleep(0.5)
key(0x79)   # F10
t0 = time.time()
while time.time() - t0 < 20 and app.recording:
    root.update(); time.sleep(0.03)
check("F10 结束整场录制", not app.recording)
docs = glob.glob(os.path.join(R.SESSION_DIR, "操作步骤教程_*.docx"))
check("F10 导出 Word", len(docs) == 1, os.path.basename(docs[0]) if docs else "")
new_dirs = [d for d in os.listdir(R.OUTPUT_ROOT) if d not in old_dirs]
check("本场独立目录", len(new_dirs) == 1, new_dirs)

app._closing = True
try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)
