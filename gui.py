"""Excel 批量自动化工具 — 图形界面（tkinter，Python 自带，无需额外安装）"""
from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pandas as pd

from excel_auto import clean, merge_files

OUTFILE = Path("merged.xlsx")


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Excel 批量自动化工具")
        self.geometry("560x420")
        self.files: list[Path] = []
        self._build()

    def _build(self) -> None:
        frame = ttk.Frame(self, padding=12)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="1. 选择要合并的 Excel 文件（可多选）").grid(row=0, column=0, sticky="w")
        ttk.Button(frame, text="选择文件…", command=self._pick).grid(row=0, column=1, sticky="e")
        self.listbox = tk.Listbox(frame, height=6)
        self.listbox.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=6)

        ttk.Label(frame, text="2. 选择输出文件").grid(row=2, column=0, sticky="w")
        self.out_entry = ttk.Entry(frame)
        self.out_entry.insert(0, str(OUTFILE.resolve()))
        self.out_entry.grid(row=3, column=0, columnspan=2, sticky="ew")
        ttk.Button(frame, text="浏览…", command=self._pick_out).grid(row=3, column=1, sticky="e")

        ttk.Label(frame, text="3. 处理选项").grid(row=4, column=0, sticky="w", pady=(10, 0))
        self.dedup_var = tk.StringVar(value="")
        ttk.Entry(frame, textvariable=self.dedup_var, width=24).grid(row=5, column=0, sticky="w")
        ttk.Label(frame, text="去重列（留空 = 整行去重）").grid(row=5, column=1, sticky="w")

        ttk.Button(frame, text="开始处理", command=self._run).grid(row=6, column=0, pady=14, sticky="w")
        self.status = ttk.Label(frame, text="就绪", foreground="gray")
        self.status.grid(row=6, column=1, sticky="e")

        frame.columnconfigure(0, weight=1)

    def _pick(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择 Excel 文件", filetypes=[("Excel 文件", "*.xlsx *.xls")])
        self.files = [Path(p) for p in paths]
        self.listbox.delete(0, tk.END)
        for f in self.files:
            self.listbox.insert(tk.END, f.name)

    def _pick_out(self) -> None:
        p = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                         filetypes=[("Excel 文件", "*.xlsx")])
        if p:
            self.out_entry.delete(0, tk.END)
            self.out_entry.insert(0, p)

    def _run(self) -> None:
        if not self.files:
            messagebox.showwarning("提示", "请先选择 Excel 文件")
            return
        out = Path(self.out_entry.get())
        try:
            self.status.config(text="处理中…")
            self.update()
            merged = merge_files(self.files, out)
            cleaned = clean(merged, dedup_on=self.dedup_var.get() or None)
            cleaned.to_excel(out, index=False)
            self.status.config(text="完成")
            messagebox.showinfo("完成", f"合并+清洗完成：{len(cleaned)} 行\n{out}")
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("出错", str(exc))
            self.status.config(text="出错")


if __name__ == "__main__":
    App().mainloop()