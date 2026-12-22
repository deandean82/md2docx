"""Simple tkinter GUI wrapping docx_to_md.py / md_to_docx.py (unchanged)"""

import os
import sys
import threading
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))

import docx_to_md
import md_to_docx

MODES = {
    "docx2md": ("Word → Markdown", [("Word 文档", "*.docx")]),
    "md2docx": ("Markdown → Word", [("Markdown", "*.md"), ("所有文件", "*.*")]),
}


def run_docx_to_md(src):
    """docx → md, console output captured for the log pane"""
    out = StringIO()
    cwd = os.getcwd()
    os.chdir(Path(src).parent)  # images land next to the docx
    try:
        with redirect_stdout(out):
            docx_to_md.convert(src)
    finally:
        os.chdir(cwd)
    return out.getvalue()


def run_md_to_docx(src):
    """md → docx, console output captured for the log pane"""
    out = StringIO()
    with redirect_stdout(out):
        md_to_docx.convert(src, config=md_to_docx.load_config())
    return out.getvalue()


class App:
    def __init__(self, root):
        self.root = root
        root.title("Word ↔ Markdown 转换")
        root.resizable(False, False)

        self.mode = tk.StringVar(value="md2docx")
        self.src = None
        self.running = False

        frame = ttk.Frame(root, padding=12)
        frame.grid(row=0, column=0)

        ttk.Radiobutton(frame, text="Markdown → Word", variable=self.mode,
                        value="md2docx", command=self.on_mode_change).grid(
                            row=0, column=0, sticky="w")
        ttk.Radiobutton(frame, text="Word → Markdown", variable=self.mode,
                        value="docx2md", command=self.on_mode_change).grid(
                            row=1, column=0, sticky="w")

        self.file_var = tk.StringVar(value="（未选择文件）")
        ttk.Label(frame, textvariable=self.file_var, width=52, relief="groove",
                  anchor="w", padding=4).grid(row=2, column=0, pady=8, sticky="we")

        btns = ttk.Frame(frame)
        btns.grid(row=3, column=0, sticky="we")
        ttk.Button(btns, text="选择文件…", command=self.pick_file).grid(
            row=0, column=0, padx=(0, 8))
        self.convert_btn = ttk.Button(btns, text="开始转换", command=self.start)
        self.convert_btn.grid(row=0, column=1)

        self.log = tk.Text(frame, height=10, width=66, state="disabled",
                           font=("Consolas", 9))
        self.log.grid(row=4, column=0, pady=(10, 0))

    def on_mode_change(self):
        self.src = None
        self.file_var.set("（未选择文件）")

    def pick_file(self):
        title, types = MODES[self.mode.get()]
        path = filedialog.askopenfilename(title=title, filetypes=types)
        if path:
            self.src = path
            self.file_var.set(path)

    def append_log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text)
        self.log.see("end")
        self.log.configure(state="disabled")

    def start(self):
        if self.running:
            return
        if not self.src:
            messagebox.showinfo("提示", "请先选择文件")
            return
        self.running = True
        self.convert_btn.configure(state="disabled")
        self.append_log(f"--- {Path(self.src).name} ---\n")
        threading.Thread(target=self._work, daemon=True).start()

    def _work(self):
        try:
            if self.mode.get() == "docx2md":
                log = run_docx_to_md(self.src)
            else:
                log = run_md_to_docx(self.src)
            self.root.after(0, self._done, True, log)
        except Exception as e:  # surfaced on the UI thread
            self.root.after(0, self._done, False, str(e))

    def _done(self, ok, log_text):
        if ok:
            self.append_log(log_text if log_text.endswith("\n") else log_text + "\n")
            suffix = ".md" if self.mode.get() == "docx2md" else ".docx"
            messagebox.showinfo("完成", f"已生成:\n{Path(self.src).with_suffix(suffix)}")
        else:
            self.append_log(f"出错: {log_text}\n")
            messagebox.showerror("转换失败", log_text)
        self.running = False
        self.convert_btn.configure(state="normal")


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
