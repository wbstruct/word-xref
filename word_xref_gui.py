#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Word 交叉引用小工具：双击启动，选择 docx，处理后另存为 *_xref.docx。

本脚本只负责选文件、收选项、展示结果，实际处理在 word_xref.py。
"""
import os
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
SCRIPT = os.path.join(HERE, "word_xref.py")

FONT = ("Microsoft YaHei UI", 10)
FONT_TITLE = ("Microsoft YaHei UI", 13, "bold")
BG = "#f4f6f9"
CARD = "#ffffff"
BRAND = "#2563eb"
MUTED = "#64748b"

COLOR_MAP = {
    "蓝色（推荐，超链接色）": "0563C1",
    "纯蓝": "0000FF",
    "红色": "C00000",
    "不设置颜色": "",
}
SWITCH_MAP = {
    "保留格式 MERGEFORMAT（推荐）": "mergeformat",
    "按首字符格式 Charformat": "charformat",
    "不添加开关": "none",
}


def run():
    root = tk.Tk()
    root.title("Word 交叉引用")
    root.geometry("560x360")
    root.resizable(False, False)
    root.configure(bg=BG)

    tk.Label(root, text="Word 交叉引用", font=FONT_TITLE,
             bg=BG, fg=BRAND).pack(anchor="w", padx=20, pady=(16, 2))
    tk.Label(root, text="批量给参考文献、图、表、公式建立原生交叉引用域",
             font=FONT, bg=BG, fg=MUTED).pack(anchor="w", padx=20, pady=(0, 12))

    card = tk.Frame(root, bg=CARD, highlightbackground="#e2e8f0", highlightthickness=1)
    card.pack(fill="x", padx=20)

    tk.Label(card, text="选择 Word 文档（.docx）", font=FONT,
             bg=CARD).pack(anchor="w", padx=14, pady=(12, 4))
    row1 = tk.Frame(card, bg=CARD)
    row1.pack(fill="x", padx=14)
    path_var = tk.StringVar()
    tk.Entry(row1, textvariable=path_var, font=("Consolas", 10),
             relief="solid", bd=1).pack(side="left", fill="x", expand=True)
    tk.Button(row1, text="浏览…", font=FONT,
              command=lambda: pick(path_var),
              bg=BRAND, fg="white", relief="flat", padx=12).pack(side="left", padx=(8, 0))

    opt = tk.Frame(card, bg=CARD)
    opt.pack(fill="x", padx=14, pady=12)
    color_var = tk.StringVar(value=list(COLOR_MAP)[0])
    switch_var = tk.StringVar(value=list(SWITCH_MAP)[0])
    tk.Label(opt, text="显示颜色", font=FONT, bg=CARD).grid(row=0, column=0, sticky="w", pady=6)
    ttk.Combobox(opt, textvariable=color_var, values=list(COLOR_MAP),
                 width=26, state="readonly").grid(row=0, column=1, sticky="w", padx=(12, 0))
    tk.Label(opt, text="域开关", font=FONT, bg=CARD).grid(row=1, column=0, sticky="w", pady=6)
    ttk.Combobox(opt, textvariable=switch_var, values=list(SWITCH_MAP),
                 width=26, state="readonly").grid(row=1, column=1, sticky="w", padx=(12, 0))
    tk.Label(opt, text="域开关用于更新域后保留颜色；输出为同目录下的 *_xref.docx",
             font=("Microsoft YaHei UI", 9), bg=CARD, fg=MUTED).grid(
        row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

    tk.Button(root, text="开始处理", font=("Microsoft YaHei UI", 11),
              command=lambda: process(root, path_var, color_var, switch_var),
              bg=BRAND, fg="white", relief="flat", padx=18, pady=4).pack(pady=14)

    root.mainloop()


def pick(path_var):
    dlg = tk.Tk()
    dlg.withdraw()
    dlg.attributes("-topmost", True)
    p = filedialog.askopenfilename(
        title="选择要处理的 Word 文档",
        filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
    )
    dlg.destroy()
    if p:
        path_var.set(p)


def process(root, path_var, color_var, switch_var):
    path = path_var.get().strip()
    if not path or not os.path.isfile(path):
        messagebox.showwarning("提示", "请先选择一个 Word 文档。")
        return
    out = os.path.splitext(path)[0] + "_xref.docx"
    cmd = [PY, SCRIPT, path, "-o", out, "--mode", "field"]
    color = COLOR_MAP.get(color_var.get(), "")
    if color:
        cmd += ["--color", color]
    sw = SWITCH_MAP.get(switch_var.get(), "none")
    if sw == "mergeformat":
        cmd += ["--mergeformat"]
    elif sw == "charformat":
        cmd += ["--charformat"]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True,
                           encoding="utf-8", errors="replace")
    except Exception as exc:
        messagebox.showerror("处理失败", str(exc))
        return
    if r.returncode != 0:
        messagebox.showerror("处理失败", (r.stdout or "") + "\n" + (r.stderr or ""))
        return
    messagebox.showinfo(
        "完成",
        (r.stdout or "").strip() + "\n\n输出文件：\n" + out
        + "\n\nContact the author (Bo):\nwbstructures@qq.com",
    )


if __name__ == "__main__":
    run()
