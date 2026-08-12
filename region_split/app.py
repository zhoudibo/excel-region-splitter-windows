from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import threading
import traceback
from dataclasses import asdict
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    DND_FILES = None
    TkinterDnD = None

from .com_backend import OfficeUnavailable, read_workbook_info, split_workbook
from .rules import SheetRule, default_rule_for_sheet


APP_TITLE = "Excel 地区拆分工具"
LOG_PATH = Path(tempfile.gettempdir()) / "Excel地区拆分工具.log"


class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} 1.0.3")
        self.root.geometry("980x680")
        self.root.minsize(860, 560)
        self.source = tk.StringVar()
        self.status = tk.StringVar(value="请选择或拖入 Excel 文件")
        self.info = None
        self.rows: dict[str, dict] = {}
        self.remove_filtered_rows = tk.BooleanVar(value=True)
        self._build()

    def _build(self):
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_TITLE, font=("Microsoft YaHei UI", 18, "bold")).pack(anchor="w")
        ttk.Label(outer, text="整本复制后原位清空不匹配数据，最大化保留格式、图片、图表和打印设置。",
                  foreground="#555").pack(anchor="w", pady=(2, 12))

        top = ttk.Frame(outer)
        top.pack(fill="x")
        entry = ttk.Entry(top, textvariable=self.source)
        entry.pack(side="left", fill="x", expand=True)
        ttk.Button(top, text="选择 Excel", command=self.choose_file).pack(side="left", padx=(8, 0))
        ttk.Button(top, text="读取结构", command=self.load_file).pack(side="left", padx=(8, 0))
        if DND_FILES and hasattr(entry, "drop_target_register"):
            entry.drop_target_register(DND_FILES)
            entry.dnd_bind("<<Drop>>", self._drop)

        self.summary = ttk.Label(outer, text="", foreground="#176b3a")
        self.summary.pack(anchor="w", pady=(10, 6))

        headers = ttk.Frame(outer)
        headers.pack(fill="x")
        widths = (32, 16, 16, 18)
        for i, (text, width) in enumerate(zip(("Sheet", "处理方式", "识别规则", "无目标数据时"), widths)):
            ttk.Label(headers, text=text, width=width, font=("Microsoft YaHei UI", 10, "bold")).grid(row=0, column=i, sticky="w")

        canvas_wrap = ttk.Frame(outer)
        canvas_wrap.pack(fill="both", expand=True, pady=(4, 8))
        self.canvas = tk.Canvas(canvas_wrap, highlightthickness=1, highlightbackground="#d0d0d0")
        scroll = ttk.Scrollbar(canvas_wrap, orient="vertical", command=self.canvas.yview)
        self.sheet_frame = ttk.Frame(self.canvas, padding=6)
        self.sheet_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.sheet_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        bottom = ttk.Frame(outer)
        bottom.pack(fill="x")
        ttk.Checkbutton(
            outer,
            text="删除拆分产生的空白数据行（推荐；不影响表头和说明行）",
            variable=self.remove_filtered_rows,
        ).pack(anchor="w", pady=(0, 8))
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)
        self.run_button = ttk.Button(bottom, text="一键开始拆分", command=self.start, state="disabled")
        self.run_button.pack(side="left", padx=(10, 0))
        ttk.Label(outer, textvariable=self.status, foreground="#444").pack(anchor="w", pady=(8, 0))

    def _drop(self, event):
        paths = self.root.tk.splitlist(event.data)
        if paths:
            self.source.set(paths[0])
            self.load_file()

    def choose_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel 工作簿", "*.xlsx *.xlsm *.xls"), ("所有文件", "*.*")])
        if path:
            self.source.set(path)
            self.load_file()

    def load_file(self):
        path = self.source.get().strip().strip('"')
        if not path:
            return
        self.status.set("正在通过本机 Excel/WPS 读取工作簿结构……")
        self.run_button.config(state="disabled")
        threading.Thread(target=self._load_worker, args=(path,), daemon=True).start()

    def _load_worker(self, path):
        try:
            info = read_workbook_info(path)
            self.root.after(0, lambda: self._show_info(info))
        except Exception as exc:
            detail = traceback.format_exc()
            self.root.after(0, lambda exc=exc, detail=detail: self._show_error("读取失败", exc, detail))

    def _show_info(self, info):
        self.info = info
        for child in self.sheet_frame.winfo_children():
            child.destroy()
        self.rows.clear()
        for row_num, name in enumerate(info["sheets"]):
            default = default_rule_for_sheet(name)
            mode_default = {"split": "拆分", "keep": "保留", "drop": "不保留"}[default.mode]
            mode = tk.StringVar(value=mode_default)
            detection = tk.StringVar(value={"auto": "自动", "region": "按地区", "manager": "按经理", "both": "地区+经理"}[default.detection])
            empty = tk.StringVar(value="删除Sheet" if default.empty_policy == "delete" else "保留空表")
            diag = info.get("diagnostics", {}).get(name, {})
            suffix = f"  [识别 {diag.get('tables', 0)} 个表]" if name != "对应关系" else ""
            ttk.Label(self.sheet_frame, text=name + suffix, width=32).grid(row=row_num, column=0, sticky="w", pady=3)
            ttk.Combobox(self.sheet_frame, textvariable=mode, values=("拆分", "保留", "不保留"),
                         width=13, state="readonly").grid(row=row_num, column=1, sticky="w")
            ttk.Combobox(self.sheet_frame, textvariable=detection,
                         values=("自动", "按地区", "按经理", "地区+经理"), width=13,
                         state="readonly").grid(row=row_num, column=2, sticky="w")
            ttk.Combobox(self.sheet_frame, textvariable=empty, values=("保留空表", "删除Sheet"),
                         width=15, state="readonly").grid(row=row_num, column=3, sticky="w")
            self.rows[name] = {"mode": mode, "detection": detection, "empty": empty}
        mapping_text = "；".join(f"{r}：{'、'.join(ms) or '（无经理）'}" for r, ms in info["mapping"].items())
        self.summary.config(text=f"已连接 {info['office']}｜{len(info['sheets'])} 个 Sheet｜{len(info['regions'])} 个地区\n{mapping_text}")
        self.status.set("请确认每个 Sheet 的处理方式，然后点击“一键开始拆分”。")
        self.run_button.config(state="normal")

    def _rules(self):
        mode_map = {"拆分": "split", "保留": "keep", "不保留": "drop"}
        detect_map = {"自动": "auto", "按地区": "region", "按经理": "manager", "地区+经理": "both"}
        return [SheetRule(
            name=name,
            mode=mode_map[x["mode"].get()],
            empty_policy="delete" if x["empty"].get() == "删除Sheet" else "keep_empty",
            detection=detect_map[x["detection"].get()],
            remove_filtered_rows=self.remove_filtered_rows.get(),
        ) for name, x in self.rows.items()]

    def start(self):
        if not self.info:
            return
        if not any(r.mode == "split" for r in self._rules()):
            if not messagebox.askyesno("确认", "当前没有任何 Sheet 设为“拆分”，仍继续生成各地区副本吗？"):
                return
        self.run_button.config(state="disabled")
        self.progress["value"] = 0
        self.status.set("正在拆分，请勿打开输出文件……")
        threading.Thread(target=self._run_worker, daemon=True).start()

    def _run_worker(self):
        try:
            out = split_workbook(self.source.get(), self._rules(), self._on_progress)
            self.root.after(0, lambda: self._done(out))
        except Exception as exc:
            detail = traceback.format_exc()
            self.root.after(0, lambda exc=exc, detail=detail: self._show_error("拆分失败", exc, detail))

    def _on_progress(self, text, current, total):
        self.root.after(0, lambda: (self.status.set(text), self.progress.configure(maximum=total, value=current)))

    def _done(self, out):
        self.run_button.config(state="normal")
        self.status.set(f"拆分完成：{out}")
        if messagebox.askyesno("完成", f"拆分完成。\n\n{out}\n\n是否打开结果文件夹？"):
            os.startfile(str(out))

    def _show_error(self, title, exc, detail=""):
        self.run_button.config(state="normal" if self.info else "disabled")
        message = str(exc).strip() if exc is not None else ""
        if not message or message == "None":
            message = repr(exc) if exc is not None else "未知错误（异常对象为空）"
        try:
            LOG_PATH.write_text(
                f"{title}\n源文件：{self.source.get()}\n异常类型：{type(exc).__name__}\n"
                f"异常内容：{message}\n\n{detail}\n",
                encoding="utf-8",
            )
        except Exception:
            pass
        self.status.set(message)
        messagebox.showerror(
            title,
            f"{message}\n\n详细日志：\n{LOG_PATH}\n\n"
            "请确认源文件可以在桌面版 Excel/WPS 中正常打开且未被其他程序占用。",
        )


def main():
    root_cls = TkinterDnD.Tk if TkinterDnD else tk.Tk
    root = root_cls()
    try:
        ttk.Style().theme_use("vista" if os.name == "nt" else "clam")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
