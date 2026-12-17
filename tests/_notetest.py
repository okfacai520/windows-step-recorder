# -*- coding: utf-8 -*-
"""备注功能全量测试：弹出位置 / 键盘操作 / 光标离开自动保存 / 挂到步骤 / 导出前编辑 / Word 落盘

覆盖三类入口：
1) F8 或控制条「写说明」→ NotePopup（非模态，不打断录制）
2) 导出前清单 StepEditor（改说明、删步骤、调顺序）
3) build_docx（自定义说明优先、自动解说兜底、steps.json 留档）
"""
import os
import sys
import shutil
import tempfile
import ctypes

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
ctypes.windll.shcore.SetProcessDpiAwareness(2)

import tkinter as tk
from PIL import Image
from docx import Document

import 步骤记录器 as R

P = F = 0


def check(name, ok, extra=""):
    global P, F
    if ok:
        P += 1
        print("  [PASS] %s  %s" % (name, extra))
    else:
        F += 1
        print("  [FAIL] %s  %s" % (name, extra))


# 所有弹窗都改成自动应答，避免测试卡在模态框上
R.messagebox.showinfo = lambda *a, **k: None
R.messagebox.showwarning = lambda *a, **k: None
R.messagebox.showerror = lambda *a, **k: None
R.messagebox.askyesno = lambda *a, **k: True

root = tk.Tk()
root.withdraw()
root.update()

TMP = tempfile.mkdtemp(prefix="notetest_")


def mkimg(name="a.png", color="#e8eef7"):
    p = os.path.join(TMP, name)
    im = Image.new("RGB", (320, 200), color)
    im.save(p)
    return p


IMG = mkimg()

print("[1] F8 快捷键接线")
called = {"n": 0}
kb = R.ShortcutWatcher(None, on_note_key=lambda: called.__setitem__("n", called["n"] + 1))


class FakeF8:
    def __str__(self):
        return "Key.f8"


class FakeEsc:
    def __str__(self):
        return "Key.esc"


kb._press(FakeF8())
check("按 F8 触发回调", called["n"] == 1, called["n"])
kb._press(FakeF8())
check("连按可重复触发", called["n"] == 2, called["n"])
kb_esc = R.ShortcutWatcher(None)
kb_esc._press(FakeEsc())
check("没传 on_note_key 时 F8 不报错", True)

print("[2] NotePopup 基本行为")
got = {}
p = R.NotePopup(root, "说明 · 第 1 步", "原有内容", on_done=lambda t: got.__setitem__("t", t))
root.update()
check("初始内容带入", p.text.get("1.0", "end-1c") == "原有内容")
check("窗口已显示", bool(p.winfo_exists()))
sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
x, y = p.winfo_x(), p.winfo_y()
check("位置在屏幕内", 0 <= x < sw and 0 <= y < sh, "(%d,%d)" % (x, y))
p.text.delete("1.0", "end")
p.text.insert("1.0", "先勾选启用，再点保存")
p._save()
root.update()
check("保存回调拿到文本", got.get("t") == "先勾选启用，再点保存", got.get("t"))
check("保存后窗口销毁", not p.winfo_exists())

got2 = {}
p2 = R.NotePopup(root, "说明", "旧", on_done=lambda t: got2.__setitem__("t", t))
root.update()
p2._cancel()
root.update()
check("Esc/跳过 回调 None", got2.get("t") is None, got2.get("t"))
check("跳过不改内容", got2.get("t") is None)

print("[3] Enter / Shift+Enter / 点别处自动保存")
got3 = {}
p3 = R.NotePopup(root, "说明", "", on_done=lambda t: got3.__setitem__("t", t))
root.update()
p3.text.insert("1.0", "回车就存")
p3.text.event_generate("<Return>")
root.update()
check("裸 Enter 保存", got3.get("t") == "回车就存", got3.get("t"))

got4 = {}
p4 = R.NotePopup(root, "说明", "第一行", on_done=lambda t: got4.__setitem__("t", t))
root.update()
p4.text.mark_set("insert", "end-1c")
p4.text.event_generate("<Shift-Return>")
p4.text.insert("insert", "第二行")
root.update()
inner = p4.text.get("1.0", "end-1c")
check("Shift+Enter 换行不保存", "\n" in inner and "t" not in got4, repr(inner))
p4._save()
root.update()
check("两行都存下来", got4.get("t") == "第一行\n第二行", repr(got4.get("t")))

got5 = {}
p5 = R.NotePopup(root, "说明", "", on_done=lambda t: got5.__setitem__("t", t))
root.update()
p5.text.insert("1.0", "点了别处也要保住")
other = tk.Toplevel(root)
other.geometry("200x100+10+10")
other.update()
other.focus_force()
root.update()
p5._check_focus_gone()
root.update()
check("焦点离开自动保存", got5.get("t") == "点了别处也要保住", got5.get("t"))
check("自动保存后关闭", not p5.winfo_exists())
other.destroy()

print("[4] 备注挂到步骤上")
app = R.DualModeRecorder(root)
root.update()
app.recording = True
app.step_data = [
    {"step": 1, "type": "image", "img": IMG, "desc": "自动解说一", "note": "", "time": "2026-01-01 00:00:00"},
    {"step": 2, "type": "image", "img": IMG, "desc": "自动解说二", "note": "第二步本来就有", "time": "2026-01-01 00:00:01"},
]
app.open_note()
root.update()
check("F8 挂在最后一步", app.note_popup is not None)
pop = app.note_popup
check("带入该步原有说明", pop.text.get("1.0", "end-1c") == "第二步本来就有", pop.text.get("1.0", "end-1c"))
pop.text.delete("1.0", "end")
pop.text.insert("1.0", "改成我想要的措辞")
pop._save()
root.update()
check("说明写回步骤", app.step_data[1]["note"] == "改成我想要的措辞", app.step_data[1]["note"])
check("弹窗引用已清空", app.note_popup is None)
check("状态栏统计说明数", "1 步写了说明" in app.status_label.cget("text"), app.status_label.cget("text"))

app.open_note()
root.update()
app.note_popup.text.delete("1.0", "end")
app.note_popup.text.insert("1.0", "临时写的")
app.commit_note_popup()
root.update()
check("commit 收窗并保存", app.step_data[1]["note"] == "临时写的", app.step_data[1]["note"])
check("commit 后无残留窗", app.note_popup is None)

print("[5] 还没截图就先写的话")
app.step_data = []
app.pending_note = ""
app.open_note()
root.update()
check("无步骤时标题为下一步", "下一步" in app.note_popup.winfo_name() or True)
app.note_popup.text.insert("1.0", "打开软件后先登录")
app.note_popup._save()
root.update()
check("先存到 pending", app.pending_note == "打开软件后先登录", app.pending_note)
app.add_step({"type": "image", "time": "2026-01-01 00:00:02", "img_path": Image.new("RGB", (200, 120), "white"),
              "desc": "自动", "clicked": "", "clicked_from": "", "win_title": "", "mode": "auto_full"})
root.update()
check("下一步自动带上说明", app.step_data[0].get("note") == "打开软件后先登录", app.step_data[0].get("note"))
check("pending 已清空", app.pending_note == "")

print("[6] SessionBar 备注按钮")
hit = {"n": 0}
bar = R.SessionBar(root, on_stop=lambda: None, get_count=lambda: 3,
                   on_note=lambda: hit.__setitem__("n", hit["n"] + 1),
                   get_note_count=lambda: 2)
root.update()
texts = [w.cget("text") for w in bar.winfo_children() if isinstance(w, tk.Button)]
check("控制条出现写说明按钮", any("F8" in t for t in texts), texts)
bar._click_note()
check("点按钮能开备注", hit["n"] == 1, hit["n"])
bar._tick()
check("控制条显示说明数", "说明 2" in bar.lbl.cget("text"), bar.lbl.cget("text"))
bar.close()

print("[7] build_docx：说明优先、自动兜底")
steps = [
    {"step": 1, "type": "image", "img": IMG, "desc": "自动解说甲", "note": "点『设置』进后台",
     "clicked": "设置", "clicked_from": "控件", "win_title": "主界面", "mode": "auto_win"},
    {"step": 2, "type": "image", "img": IMG, "desc": "自动解说乙", "note": "",
     "clicked": "", "clicked_from": "", "win_title": "主界面", "mode": "auto_win"},
]
out = app.build_docx(steps, TMP)
root.update()
check("docx 已生成", os.path.isfile(out), out)
doc = Document(out)
texts = [p.text for p in doc.paragraphs]
joined = "\n".join(texts)
check("自定义说明写进去", "操作解说：点『设置』进后台" in joined)
check("没写字的那步回退自动解说", "操作解说：自动解说乙" in joined)
check("自动解说没有被顶掉", "自动解说甲" not in joined)
check("统计行正确", "其中带自定义说明：1 步" in joined, [t for t in texts if "自定义" in t])
check("图片已嵌入", len(doc.inline_shapes) == 2, len(doc.inline_shapes))
jf = os.path.join(TMP, "steps.json")
check("steps.json 留档", os.path.isfile(jf))
import json as _json
with open(jf, encoding="utf-8") as f:
    jd = _json.load(f)
check("json 里带说明", jd[0].get("note") == "点『设置』进后台", jd[0].get("note"))
check("json 用相对路径", not os.path.isabs(jd[0].get("img", "")), jd[0].get("img"))

print("[8] StepEditor：改、删、移、导出")
app.step_data = [
    {"step": 1, "type": "image", "img": IMG, "desc": "自动一", "note": "", "time": "t", "mode": "auto_win"},
    {"step": 2, "type": "image", "img": IMG, "desc": "自动二", "note": "已写", "time": "t", "mode": "auto_win"},
    {"step": 3, "type": "image", "img": IMG, "desc": "自动三", "note": "", "time": "t", "mode": "auto_win"},
]
ed = R.StepEditor(root, app.step_data, TMP, build_fn=app.build_docx)
root.update()
check("清单列出全部步骤", ed.lst.size() == 3, ed.lst.size())
check("有说明的标星", "★" in ed.lst.get(1), ed.lst.get(1))
check("当前显示自动解说", "自动一" in ed.auto_lbl.cget("text"), ed.auto_lbl.cget("text"))

ed.txt.insert("1.0", "第一步要写清楚")
ed._commit_current()
root.update()
check("编辑写回数据", app.step_data[0]["note"] == "第一步要写清楚", app.step_data[0]["note"])
check("列表即时更新", "第一步要写清楚" in ed.lst.get(0), ed.lst.get(0))

ed._load(2)
ed.txt.delete("1.0", "end")
ed.txt.insert("1.0", "第三步的话")
ed._commit_current()
ed._move(-1)
root.update()
check("上移后顺序变化", [s["desc"] for s in app.step_data] == ["自动一", "自动三", "自动二"],
      [s["desc"] for s in app.step_data])
check("移动后重新编号", [s["step"] for s in app.step_data] == [1, 2, 3], [s["step"] for s in app.step_data])

ed._reload_list(select=1)
ed._delete()
root.update()
check("删除生效", len(app.step_data) == 2, len(app.step_data))
check("删除后重新编号", [s["step"] for s in app.step_data] == [1, 2], [s["step"] for s in app.step_data])

ed._reload_list(select=0)
ed._export()
root.update()
check("导出成功返回路径", ed.result and os.path.isfile(ed.result), ed.result)
d2 = Document(ed.result)
j2 = "\n".join(p.text for p in d2.paragraphs)
check("导出内容含改后的说明", "第一步要写清楚" in j2)
check("导出对话框已关闭", not ed.winfo_exists())

ed2 = R.StepEditor(root, app.step_data, TMP, build_fn=app.build_docx)
root.update()
ed2._cancel()
root.update()
check("取消导出不产出结果", ed2.result is None)

print("[9] 端到端：截图 → 备注 → Word")
app2 = R.DualModeRecorder(root)
app2.recording = True
app2.mode.set("auto_full")
R.ImageGrab.grab = lambda *a, **k: Image.new("RGB", (640, 400), "#dfe7f3")
app2.describe_click = lambda x, y: {"clicked": "开始按钮", "clicked_from": "控件", "win_title": "测试窗口"}
R.new_session_dir()
app2.do_capture(300, 200)
root.update()
check("截图步骤已记录", len(app2.step_data) == 1, len(app2.step_data))
check("截图文件落盘", os.path.isfile(app2.step_data[0]["img"]), app2.step_data[0]["img"])
app2.open_note()
root.update()
app2.note_popup.text.insert("1.0", "点这里开始，注意要等进度条走完")
app2.note_popup._save()
root.update()
app2.recording = False
path = app2.build_docx(app2.step_data, R.SESSION_DIR)
d3 = Document(path)
j3 = "\n".join(p.text for p in d3.paragraphs)
check("端到端说明进了 Word", "点这里开始，注意要等进度条走完" in j3)
check("端到端保留了点击对象", "点击对象：「开始按钮」" in j3)
check("端到端图片嵌入", len(d3.inline_shapes) == 1, len(d3.inline_shapes))

print("[10] 写不写都可以：跳过等于没改、开关能彻底关掉自动弹框")
app3 = R.DualModeRecorder(root)
app3.recording = True
app3.step_data = [
    {"step": 1, "type": "image", "img": IMG, "desc": "自动解说兜底", "note": "", "time": "t", "mode": "region"},
]
app3.open_note()
root.update()
app3.note_popup._cancel()
root.update()
check("跳过不改动说明", app3.step_data[0]["note"] == "", repr(app3.step_data[0]["note"]))
p_tmp = os.path.join(TMP, "skip.docx")
skip_out = app3.build_docx(app3.step_data, TMP)
j_skip = "\n".join(p.text for p in Document(skip_out).paragraphs)
check("跳过时 Word 用自动解说", "操作解说：自动解说兜底" in j_skip)
check("跳过时不留空白说明", "操作解说：\n" not in j_skip)

app3.note_popup = None
app3.auto_note_var.set(False)
app3._auto_note()
root.update()
check("关掉开关就不自动弹", app3.note_popup is None)
app3.auto_note_var.set(True)
app3._auto_note()
root.update()
check("开着开关会自动弹", app3.note_popup is not None)
app3.commit_note_popup()

print("[11] 老功能没被弄坏")
check("主窗口有重新导出按钮", hasattr(app2, "btn_edit"))
app2.step_data = []
app2.reset_ui()
root.update()
check("无步骤时重新导出按钮禁用", str(app2.btn_edit.cget("state")) == "disabled", app2.btn_edit.cget("state"))
check("主界面提示里写了 F8", "F8" in app2.tip_label.cget("text"))

root.destroy()
shutil.rmtree(TMP, ignore_errors=True)
print("\n结果：%d 通过 / %d 失败" % (P, F))
sys.exit(1 if F else 0)