"""Optional Tk frontend. Only this module imports tkinter."""

import json
import queue
import shutil
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .core import docx_to_markdown, list_templates, markdown_to_docx


class DocumentConverter(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Markdown ↔ Word 2.0")
        self.geometry("820x640")
        self.configure(padx=16, pady=16)
        self.direction = tk.StringVar(value="to-docx")
        self.source = tk.StringVar()
        self.destination = tk.StringVar()
        self.reference = tk.StringVar()
        self.template = tk.StringVar(value="report")
        self.toc = tk.IntVar(value=0)
        self.numbered = tk.BooleanVar(value=False)
        self.auto_open = tk.BooleanVar(value=False)
        self.events = queue.Queue()
        row = ttk.Frame(self)
        row.pack(fill="x")
        for value, label in (("to-docx", "Markdown → Word"), ("to-md", "Word → Markdown")):
            ttk.Radiobutton(row, text=label, variable=self.direction, value=value).pack(side="left", padx=8)
        for label, variable, browse in (("输入文件", self.source, self.browse_input),
                                         ("输出文件", self.destination, self.browse_output),
                                         ("自带 Word 模板（可选）", self.reference, self.browse_reference)):
            frame = ttk.LabelFrame(self, text=label)
            frame.pack(fill="x", pady=8)
            ttk.Entry(frame, textvariable=variable).pack(side="left", fill="x", expand=True, padx=6, pady=8)
            ttk.Button(frame, text="浏览", command=browse).pack(side="right", padx=6)
        options = ttk.Frame(self)
        options.pack(fill="x", pady=8)
        ttk.Label(options, text="内置模板").pack(side="left")
        ttk.Combobox(options, values=[t["id"] for t in list_templates()], textvariable=self.template,
                     state="readonly", width=12).pack(side="left", padx=8)
        ttk.Label(options, text="目录层级（0=关闭）").pack(side="left")
        ttk.Spinbox(options, from_=0, to=6, textvariable=self.toc, width=4).pack(side="left", padx=8)
        ttk.Checkbutton(options, text="标题编号", variable=self.numbered).pack(side="left")
        ttk.Checkbutton(self, text="完成后打开文件", variable=self.auto_open).pack(anchor="w")
        self.button = ttk.Button(self, text="开始转换", command=self.convert)
        self.button.pack(pady=10)
        self.progress = ttk.Progressbar(self, mode="indeterminate")
        self.progress.pack(fill="x")
        self.log = tk.Text(self, height=14, wrap="word")
        self.log.pack(fill="both", expand=True, pady=8)
        self.after(100, self.poll)

    def browse_input(self):
        word = self.direction.get() == "to-md"
        path = filedialog.askopenfilename(filetypes=[("Word" if word else "Markdown", "*.docx" if word else "*.md *.markdown *.txt")])
        if path:
            self.source.set(path)
            self.destination.set(str(Path(path).with_suffix(".md" if word else ".docx")))

    def browse_output(self):
        suffix = ".md" if self.direction.get() == "to-md" else ".docx"
        path = filedialog.asksaveasfilename(defaultextension=suffix, filetypes=[("Output", "*" + suffix)])
        if path:
            self.destination.set(path)

    def browse_reference(self):
        path = filedialog.askopenfilename(filetypes=[("Word template", "*.docx")])
        if path:
            self.reference.set(path)

    def convert(self):
        if not self.source.get() or not self.destination.get():
            messagebox.showerror("错误", "请选择输入与输出文件。")
            return
        options = dict(input_path=self.source.get(), template=self.template.get(),
                       reference_docx=self.reference.get() or None,
                       toc_depth=self.toc.get(), number_sections=self.numbered.get())
        direction, destination = self.direction.get(), Path(self.destination.get()).resolve()
        self.button.configure(state="disabled")
        self.progress.start()

        def worker():
            try:
                destination.parent.mkdir(parents=True, exist_ok=True)
                if direction == "to-docx":
                    result = markdown_to_docx(**options)
                    artifact = result["artifacts"]["word"]
                else:
                    result = docx_to_markdown(options["input_path"])
                    artifact = result["artifacts"]["markdown"]
                    for asset in result["assets"]:
                        dest = destination.parent / asset["name"]
                        dest.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copyfile(asset["path"], dest)
                shutil.copyfile(artifact["path"], destination)
                self.events.put((True, result, destination))
            except Exception as exc:
                self.events.put((False, str(exc), destination))

        threading.Thread(target=worker, daemon=True).start()

    def poll(self):
        try:
            success, result, destination = self.events.get_nowait()
            self.progress.stop()
            self.button.configure(state="normal")
            self.log.insert("end", json.dumps(result, ensure_ascii=False, indent=2) + "\n")
            if not success:
                messagebox.showerror("转换失败", result)
            elif self.auto_open.get():
                import os
                import subprocess
                import sys
                if sys.platform == "win32":
                    os.startfile(destination)
                else:
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(destination)])
        except queue.Empty:
            pass
        self.after(100, self.poll)


def main():
    DocumentConverter().mainloop()
