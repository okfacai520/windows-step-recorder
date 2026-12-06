# -*- coding: utf-8 -*-
"""测试用目标窗口：被点了就把计数写文件，并输出按钮坐标"""
import sys, os, json, ctypes
ctypes.windll.shcore.SetProcessDpiAwareness(2)
import tkinter as tk

geo_file, cnt_file = sys.argv[1], sys.argv[2]

root = tk.Tk()
root.title("测试目标窗口")
root.geometry("420x260+60+120")
root.configure(bg="#20242b")
tk.Label(root, text="这是一个用于测试的窗口", fg="#dddddd", bg="#20242b",
         font=("Microsoft YaHei", 12)).pack(pady=(18, 8))

cnt = [0]
lab = tk.Label(root, text="点击次数：0", fg="#7CFC9E", bg="#20242b",
               font=("Microsoft YaHei", 12, "bold"))
lab.pack(pady=4)

def on_click():
    cnt[0] += 1
    with open(cnt_file, "w", encoding="utf-8") as f:
        f.write(str(cnt[0]))
    lab.config(text="点击次数：%d" % cnt[0])

btn = tk.Button(root, text="点我一下", command=on_click, bg="#c62828", fg="#ffffff",
                font=("Microsoft YaHei", 12, "bold"), relief="flat", padx=24, pady=8)
btn.pack(pady=14)

root.update_idletasks()
root.update()
bx = btn.winfo_rootx() + btn.winfo_width() // 2
by = btn.winfo_rooty() + btn.winfo_height() // 2
with open(geo_file, "w", encoding="utf-8") as f:
    json.dump({"x": bx, "y": by, "w": btn.winfo_width(), "h": btn.winfo_height()}, f)

root.mainloop()
