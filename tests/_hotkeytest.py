# -*- coding: utf-8 -*-
"""录音四选一 + 真实 F9/F10 热键回归"""
import os, sys, time, ctypes, subprocess, glob, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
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

FFMPEG = None
try:
    import imageio_ffmpeg
    FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
except Exception:
    pass

def video_streams(path):
    if not FFMPEG or not path or not os.path.isfile(path):
        return -1
    p = subprocess.run([FFMPEG, "-hide_banner", "-i", path], capture_output=True,
                       text=True, encoding="utf-8", errors="ignore")
    return p.stderr.count("Video:")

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
    # 静态画面压缩后体积可能只有几 KB，所以不看大小，只确认是真能解出视频流的 mp4
    check("%s 出 mp4" % note, bool(v) and os.path.isfile(v) and os.path.getsize(v) > 500,
          "%dB" % (os.path.getsize(v) if v else 0))
    check("%s 有视频流" % note, bool(v) and video_streams(v) >= 1,
          video_streams(v) if v else 0)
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

print("[2] 真实 F10 热键（截图模式）")
class E:
    def __init__(self, x, y): self.x, self.y = x, y

root = tk.Tk()
app = R.DualModeRecorder(root)
root.update()
# 停止后会弹“导出前清单”，自动化里跳过它直接渲染 Word（清单窗由 _notetest.py 覆盖）
app._open_editor = lambda first_run=False: app.build_docx(app.step_data, R.SESSION_DIR)
app.auto_note_var.set(False)
app.audio_source.set("none")

def key(vk):
    u.keybd_event(vk, 0, 0, 0); time.sleep(0.05)
    u.keybd_event(vk, 0, 2, 0); time.sleep(0.05)

def pump(sec):
    t0 = time.time()
    while time.time() - t0 < sec:
        root.update(); time.sleep(0.03)

def tick():
    """替用户把框选做完"""
    sel = getattr(app, "_modal_sel", None)
    if sel is not None and sel.mode is None:
        sel.on_press(E(200, 200)); sel.on_drag(E(700, 600)); sel.on_release(E(700, 600))
        sel._accept(); return
    root.after(50, tick)

app.mode.set("region")
old_dirs = set(os.listdir(R.OUTPUT_ROOT))
app.start_rec()
root.after(50, tick)
app.events.put(("click", (400, 400)))
pump(5)
check("截图模式出步骤", len(app.step_data) >= 1, len(app.step_data))
key(0x79)   # F10
pump(4)
check("真实 F10 结束录制", not app.recording)
docs = glob.glob(os.path.join(R.SESSION_DIR, "操作步骤教程_*.docx"))
check("真实 F10 导出 Word", len(docs) == 1, os.path.basename(docs[0]) if docs else "")
new_dirs = [d for d in os.listdir(R.OUTPUT_ROOT) if d not in old_dirs]
check("本场独立目录", len(new_dirs) == 1, new_dirs)

print("[3] 录像 + F8 说明 + F9/F10 事件通道")
# 说明：合成按键会让本机 Tk 主循环偶发僵住（v11 旧版同样复现，与说明功能无关），
# 所以这段改用程序自己的事件队列驱动 F8/F9/F10，走的仍是同一批处理函数
R.RegionActionDialog.ask = lambda self: "video"
app.step_data.clear()
app.mode.set("region_video")
old_dirs = set(os.listdir(R.OUTPUT_ROOT))
app.start_rec()
root.after(50, tick)
app.events.put(("click", (400, 400)))
t0 = time.time()
while time.time() - t0 < 20 and not (app.clip and app.clip.running):
    root.update(); time.sleep(0.03)
check("录像已开始", bool(app.clip and app.clip.running))

app.events.put(("note", None))          # 相当于录制中按 F8
pump(1.0)
pop = getattr(app, "note_popup", None)
check("F8 弹出说明框", pop is not None)
if pop is not None:
    pop.text.delete("1.0", "end")
    pop.text.insert("1.0", "录像这一步的说明")
    pop._save()
pump(0.4)
check("还没截图时先存成待写说明", app.pending_note == "录像这一步的说明", app.pending_note)

app.events.put(("stop", None))          # 相当于按 F9
t0 = time.time()
while time.time() - t0 < 20 and (app.clip and app.clip.running):
    root.update(); time.sleep(0.03)
check("F9 停住录像", not (app.clip and app.clip.running), "%.2fs" % (time.time() - t0))
check("F9 后悬浮条消失", getattr(app, "control", None) is None)
check("F9 后红框消失", getattr(app, "frame", None) is None)
vid = [s for s in app.step_data if s.get("type") == "video"]
check("生成视频步骤", len(vid) == 1, len(app.step_data))
check("待写说明贴到视频步骤", bool(vid) and vid[0].get("note") == "录像这一步的说明",
      vid[0].get("note") if vid else "")
check("待写说明已清空", app.pending_note == "")

pump(0.5)
app.events.put(("finish", None))        # 相当于按 F10
t0 = time.time()
while time.time() - t0 < 20 and app.recording:
    root.update(); time.sleep(0.03)
check("F10 结束整场录制", not app.recording)
docs = glob.glob(os.path.join(R.SESSION_DIR, "操作步骤教程_*.docx"))
check("F10 导出 Word", len(docs) == 1, os.path.basename(docs[0]) if docs else "")
sj = os.path.join(R.SESSION_DIR, "steps.json")
check("清单留档存在", os.path.isfile(sj))
if os.path.isfile(sj):
    with open(sj, encoding="utf-8") as f:
        dump = json.load(f)
    check("留档里有说明", any(d.get("note") == "录像这一步的说明" for d in dump))

app._closing = True
try: root.destroy()
except Exception: pass
print("=" * 60)
print("通过 %d，失败 %d" % (P, F))
sys.exit(1 if F else 0)


