#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Excel 批量处理工具 · 图形界面（双击 启动工具.command 运行）"""
from __future__ import annotations

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import xlkit

FILETYPES = [("表格文件", "*.xlsx *.xlsm *.csv"), ("所有文件", "*.*")]


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.q: queue.Queue = queue.Queue()
        root.title("Excel 批量处理工具 v1.0")
        root.geometry("760x520")
        root.minsize(680, 460)

        header = ttk.Frame(root, padding=(16, 14, 16, 6))
        header.pack(fill="x")
        ttk.Label(header, text="Excel 批量处理", font=("PingFang SC", 20, "bold")).pack(anchor="w")
        ttk.Label(
            header,
            text="合并 / 拆分 / 去重 / 匹配 / 汇总 / 清洗 —— 全部本地运行，文件不上传。",
            foreground="#666",
        ).pack(anchor="w", pady=(2, 0))

        btns = ttk.Frame(root, padding=(16, 8))
        btns.pack(fill="x")
        items = [
            ("① 合并多个表格", self.do_merge),
            ("② 按某列拆分", self.do_split),
            ("③ 按列去重", self.do_dedupe),
            ("④ 两表匹配 (VLOOKUP)", self.do_match),
            ("⑤ 生成汇总报表", self.do_report),
            ("⑥ 一键清洗格式", self.do_clean),
        ]
        for i, (text, cmd) in enumerate(items):
            b = ttk.Button(btns, text=text, command=cmd, width=22)
            b.grid(row=i // 3, column=i % 3, padx=6, pady=6, sticky="ew")
        for c in range(3):
            btns.columnconfigure(c, weight=1)

        self.log_box = tk.Text(root, height=12, wrap="word", font=("PingFang SC", 12))
        self.log_box.pack(fill="both", expand=True, padx=16, pady=(4, 16))
        self.log_box.insert("end", "准备就绪。点上面的按钮开始，处理结果会写在这里。\n")
        self.log_box.configure(state="disabled")

        self.root.after(120, self._drain)
        self.busy = False

    # ------------------------------------------------------------ 工具
    def log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _drain(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self.log(payload)
                elif kind == "done":
                    self.busy = False
                    self.log("✅ 完成。")
                    messagebox.showinfo("完成", payload)
                elif kind == "error":
                    self.busy = False
                    self.log("❌ " + payload)
                    messagebox.showerror("出错了", payload)
        except queue.Empty:
            pass
        self.root.after(120, self._drain)

    def run_bg(self, fn):
        if self.busy:
            messagebox.showwarning("稍等", "上一个任务还在跑。")
            return
        self.busy = True

        def worker():
            try:
                msg = fn()
                self.q.put(("done", msg or "处理完成"))
            except Exception as exc:  # noqa: BLE001
                self.q.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def ask_open(self, multiple=False):
        if multiple:
            return filedialog.askopenfilenames(title="选择表格文件", filetypes=FILETYPES)
        path = filedialog.askopenfilename(title="选择表格文件", filetypes=FILETYPES)
        return path or None

    def ask_save(self, default="结果.xlsx"):
        return filedialog.asksaveasfilename(
            title="保存为", defaultextension=".xlsx",
            initialfile=default, filetypes=[("Excel 文件", "*.xlsx"), ("CSV 文件", "*.csv")])

    # ------------------------------------------------------------ 功能
    def do_merge(self):
        files = self.ask_open(multiple=True)
        if not files:
            return
        out = self.ask_save("合并结果.xlsx")
        if not out:
            return
        self.log(f"开始合并 {len(files)} 个文件 …")
        self.run_bg(lambda: (xlkit.write_table(xlkit.merge_tables(files), out),
                             f"已合并 {len(files)} 个文件 → {out}")[1])

    def do_split(self):
        path = self.ask_open()
        if not path:
            return
        column = simpledialog.askstring("按列拆分", "要按哪一列拆分？（填列名）", parent=self.root)
        if not column:
            return
        outdir = filedialog.askdirectory(title="选择输出文件夹")
        if not outdir:
            return
        self.log(f"按「{column}」拆分 …")
        self.run_bg(lambda: f"已拆成 {len(xlkit.split_by_column(xlkit.read_table(path), column, outdir))} 个文件 → {outdir}")

    def do_dedupe(self):
        path = self.ask_open()
        if not path:
            return
        keys = simpledialog.askstring("去重", "按哪些列去重？（多列用逗号分隔）", parent=self.root)
        if not keys:
            return
        out = self.ask_save("去重结果.xlsx")
        if not out:
            return
        def job():
            df = xlkit.read_table(path)
            before = len(df)
            cleaned = xlkit.dedupe(df, keys)
            xlkit.write_table(cleaned, out)
            return f"去重：{before} 行 → {len(cleaned)} 行（删除 {before - len(cleaned)} 行）"
        self.run_bg(job)

    def do_match(self):
        left = self.ask_open()
        if not left:
            return
        right = self.ask_open()
        if not right:
            return
        keys = simpledialog.askstring("两表匹配", "按哪一列匹配？（多列用逗号分隔）", parent=self.root)
        if not keys:
            return
        out = self.ask_save("匹配结果.xlsx")
        if not out:
            return
        def job():
            df = xlkit.vlookup(xlkit.read_table(left), xlkit.read_table(right), keys)
            xlkit.write_table(df, out)
            return f"匹配完成：{len(df)} 行 → {out}"
        self.run_bg(job)

    def do_report(self):
        path = self.ask_open()
        if not path:
            return
        out = self.ask_save("汇总报表.xlsx")
        if not out:
            return
        self.run_bg(lambda: f"汇总已生成 → {xlkit.write_summary(xlkit.read_table(path), out)}")

    def do_clean(self):
        path = self.ask_open()
        if not path:
            return
        out = self.ask_save("清洗结果.xlsx")
        if not out:
            return
        def job():
            df = xlkit.clean_table(xlkit.read_table(path))
            xlkit.write_table(df, out)
            return f"清洗完成：{len(df)} 行 → {out}"
        self.run_bg(job)


def main():
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.2)
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
