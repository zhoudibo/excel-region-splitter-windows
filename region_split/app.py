from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    DND_FILES = None
    TkinterDnD = None

from .config import load_config, save_config
from .models import ManualTableRule, SheetRule, SplitConfig
from .parsing import column_number, header_rows, manual_parts
from .platform_backend import backend_name, read_workbook_info, split_workbook
from .rules import default_rule_for_sheet


APP_TITLE = "Excel 多Sheet单列拆分工具"
APP_VERSION = "2.2.1-alpha.1"
LOG_PATH = Path(tempfile.gettempdir()) / "Excel多Sheet拆分工具.log"


def column_letter(number: int | None) -> str:
    if not number:
        return ""
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} {APP_VERSION}")
        self.root.geometry("980x720")
        self.root.minsize(820, 580)
        self.source = tk.StringVar()
        self.output_template = tk.StringVar(value="{value}")
        self.status = tk.StringVar(value="请选择或拖入 Excel 文件")
        self.remove_filtered_rows = tk.BooleanVar(value=True)
        self.info = None
        self.rows: dict[str, dict[str, tk.Variable]] = {}
        self.loaded_rules: dict[str, SheetRule] = {}
        self.cancel_event = threading.Event()
        self._build()

    def _build(self):
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_TITLE, font=("Microsoft YaHei UI", 18, "bold")).pack(anchor="w")
        ttk.Label(
            outer,
            text=f"当前后端：{backend_name()}｜每个 Sheet 只选一个拆分列；列值直接作为文件标识。",
            foreground="#555",
        ).pack(anchor="w", pady=(2, 10))

        file_row = ttk.Frame(outer)
        file_row.pack(fill="x")
        entry = ttk.Entry(file_row, textvariable=self.source)
        entry.pack(side="left", fill="x", expand=True)
        ttk.Button(file_row, text="选择 Excel", command=self.choose_file).pack(side="left", padx=(8, 0))
        ttk.Button(file_row, text="读取/刷新结构", command=self.load_file).pack(side="left", padx=(8, 0))
        if getattr(self.root, "_dnd_available", False) and DND_FILES and hasattr(entry, "drop_target_register"):
            entry.drop_target_register(DND_FILES)
            entry.dnd_bind("<<Drop>>", self._drop)

        config_row = ttk.Frame(outer)
        config_row.pack(fill="x", pady=(8, 4))
        ttk.Label(config_row, text="文件名模板：").pack(side="left")
        ttk.Entry(config_row, textvariable=self.output_template, width=22).pack(side="left")
        ttk.Button(config_row, text="导入规则模板", command=self.import_template).pack(side="left", padx=(12, 0))
        ttk.Button(config_row, text="导出规则模板", command=self.export_template).pack(side="left", padx=(8, 0))
        ttk.Label(config_row, text="可用 {value}；多表表头示例：1-3;10", foreground="#666").pack(side="right")

        self.summary = ttk.Label(outer, text="", foreground="#176b3a")
        self.summary.pack(anchor="w", pady=(6, 6))

        headers = ttk.Frame(outer)
        headers.pack(fill="x")
        columns = (("Sheet", 38), ("处理", 11), ("拆分列（唯一）", 16), ("表头行（可选）", 18), ("无数据", 14))
        for index, (label, width) in enumerate(columns):
            ttk.Label(headers, text=label, width=width, font=("Microsoft YaHei UI", 9, "bold")).grid(
                row=0, column=index, sticky="w"
            )

        wrap = ttk.Frame(outer)
        wrap.pack(fill="both", expand=True, pady=(4, 8))
        self.canvas = tk.Canvas(wrap, highlightthickness=1, highlightbackground="#d0d0d0")
        y_scroll = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        x_scroll = ttk.Scrollbar(wrap, orient="horizontal", command=self.canvas.xview)
        self.sheet_frame = ttk.Frame(self.canvas, padding=6)
        self.sheet_frame.bind("<Configure>", lambda _: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.sheet_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)

        ttk.Checkbutton(
            outer,
            text="删除拆分产生的无效数据行（仅删除明确不匹配行；标题、说明和合计默认保留）",
            variable=self.remove_filtered_rows,
        ).pack(anchor="w", pady=(0, 8))

        bottom = ttk.Frame(outer)
        bottom.pack(fill="x")
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)
        self.cancel_button = ttk.Button(bottom, text="取消", command=self.cancel, state="disabled")
        self.cancel_button.pack(side="left", padx=(8, 0))
        self.run_button = ttk.Button(bottom, text="预检并开始拆分", command=self.start, state="disabled")
        self.run_button.pack(side="left", padx=(8, 0))
        ttk.Label(outer, textvariable=self.status, foreground="#444").pack(anchor="w", pady=(8, 0))

    def _drop(self, event):
        paths = self.root.tk.splitlist(event.data)
        if paths:
            self.source.set(paths[0])
            self.load_file()

    def choose_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.source.set(path)
            self.load_file()

    def _config(self) -> SplitConfig:
        return SplitConfig(
            output_name_template=self.output_template.get().strip() or "{value}",
            sheets=self._rules(),
        )

    def import_template(self):
        path = filedialog.askopenfilename(filetypes=[("拆分规则", "*.json")])
        if not path:
            return
        try:
            config = load_config(path)
            self.output_template.set(config.output_name_template)
            self.loaded_rules = {item.name: item for item in config.sheets}
            if self.info:
                self._show_info(self.info)
            self.status.set(f"已导入规则模板：{path}")
        except Exception as exc:
            self._show_error("模板导入失败", exc, traceback.format_exc())

    def export_template(self):
        if not self.rows:
            messagebox.showwarning("提示", "请先读取一个工作簿。")
            return
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("拆分规则", "*.json")])
        if not path:
            return
        try:
            save_config(self._config(), path)
            self.status.set(f"规则模板已保存：{path}")
        except Exception as exc:
            self._show_error("模板保存失败", exc, traceback.format_exc())

    def load_file(self):
        path = self.source.get().strip().strip('"')
        if not path:
            return
        self.status.set(f"正在通过 {backend_name()} 读取工作簿结构……")
        self.run_button.config(state="disabled")
        try:
            rules = self._rules() if self.rows else (list(self.loaded_rules.values()) or None)
        except Exception as exc:
            self._show_error("规则校验失败", exc)
            return
        if rules:
            self.loaded_rules = {item.name: item for item in rules}
        config = SplitConfig(
            output_name_template=self.output_template.get().strip() or "{value}",
            sheets=rules or [],
        )
        threading.Thread(target=self._load_worker, args=(path, rules, config), daemon=True).start()

    def _load_worker(self, path, rules, config):
        try:
            info = read_workbook_info(path, rules=rules, config=config)
            self.root.after(0, lambda info=info: self._show_info(info))
        except Exception as exc:
            detail = traceback.format_exc()
            self.root.after(0, lambda exc=exc, detail=detail: self._show_error("读取失败", exc, detail))

    def _show_info(self, info):
        self.info = info
        for child in self.sheet_frame.winfo_children():
            child.destroy()
        self.rows.clear()
        for row_num, name in enumerate(info["sheets"]):
            default = self.loaded_rules.get(name, default_rule_for_sheet(name))
            values = {
                "mode": tk.StringVar(value={"split": "拆分", "keep": "保留", "drop": "不保留"}[default.mode]),
                "header_rows": tk.StringVar(),
                "split_col": tk.StringVar(value=column_letter(default.split_column)),
                "empty": tk.StringVar(value="删除Sheet" if default.empty_policy == "delete" else "保留空表"),
            }
            if default.manual_tables:
                values["header_rows"].set(";".join(
                    f"{item.header_start_row}-{item.header_end_row}" for item in default.manual_tables
                ))
            diag = info.get("diagnostics", {}).get(name, {})
            analysis = diag.get("analysis", {})
            suffix = f" [{diag.get('tables', 0)}表/{len(analysis.get('targets', []))}值]" if diag.get("tables") else ""
            if analysis.get("errors") or analysis.get("warnings"):
                suffix += " ⚠"
            ttk.Label(self.sheet_frame, text=name + suffix, width=38).grid(row=row_num, column=0, sticky="w", pady=3)
            ttk.Combobox(self.sheet_frame, textvariable=values["mode"], values=("拆分", "保留", "不保留"),
                         width=10, state="readonly").grid(row=row_num, column=1)
            last_col = max(int(diag.get("last_col", 1)), default.split_column or 1)
            choices = [column_letter(col) for col in range(1, last_col + 1)]
            ttk.Combobox(self.sheet_frame, textvariable=values["split_col"], values=choices,
                         width=14, state="readonly").grid(row=row_num, column=2)
            ttk.Entry(self.sheet_frame, textvariable=values["header_rows"], width=16).grid(row=row_num, column=3)
            ttk.Combobox(self.sheet_frame, textvariable=values["empty"], values=("保留空表", "删除Sheet"),
                         width=12, state="readonly").grid(row=row_num, column=4)
            self.rows[name] = values

        target_count = len(info.get("targets", []))
        preflight = info.get("preflight", {})
        warning_count = len(preflight.get("warnings", []))
        error_count = len(preflight.get("errors", []))
        self.summary.config(
            text=f"已连接 {info['office']}｜{len(info['sheets'])} 个 Sheet｜当前识别 {target_count} 个拆分值"
                 f"｜预检：{error_count} 项错误，{warning_count} 项提醒"
        )
        self.status.set("请为每个“拆分”Sheet选择唯一拆分列；特殊表格可填写表头行，再刷新结构。")
        self.run_button.config(state="normal")

    def _rules(self) -> list[SheetRule]:
        mode_map = {"拆分": "split", "保留": "keep", "不保留": "drop"}
        rules = []
        for name, values in self.rows.items():
            manual = []
            header_parts = manual_parts(values["header_rows"].get())
            split_col = column_number(values["split_col"].get())
            if mode_map[values["mode"].get()] == "split" and not split_col:
                raise ValueError(f"Sheet“{name}”设为拆分，请选择一个拆分列。")
            for index, header_text in enumerate(header_parts):
                header_range = header_rows(header_text)
                next_start = header_rows(header_parts[index + 1])[0] if index + 1 < len(header_parts) else None
                manual.append(ManualTableRule(
                    header_start_row=header_range[0],
                    header_end_row=header_range[1],
                    data_start_row=header_range[1] + 1,
                    data_end_row=next_start - 1 if next_start else None,
                ))
            rules.append(SheetRule(
                name=name,
                mode=mode_map[values["mode"].get()],
                empty_policy="delete" if values["empty"].get() == "删除Sheet" else "keep_empty",
                split_column=split_col,
                remove_filtered_rows=self.remove_filtered_rows.get(),
                manual_tables=manual,
            ))
        return rules

    def start(self):
        if not self.info:
            return
        try:
            rules = self._rules()
        except Exception as exc:
            messagebox.showerror("规则校验失败", str(exc))
            return
        if not any(rule.mode == "split" for rule in rules):
            if not messagebox.askyesno("确认", "没有 Sheet 设为拆分，仍要生成目标副本吗？"):
                return
        config = SplitConfig(
            output_name_template=self.output_template.get().strip() or "{value}",
            sheets=rules,
        )
        self.run_button.config(state="disabled")
        self.status.set("正在执行完整预检：检查拆分列、表格、空值和跨 Sheet 覆盖……")
        threading.Thread(
            target=self._preflight_worker, args=(rules, config), daemon=True
        ).start()

    def _preflight_worker(self, rules, config):
        try:
            info = read_workbook_info(self.source.get(), rules=rules, config=config)
            self.root.after(0, lambda: self._after_preflight(info, rules, config))
        except Exception as exc:
            detail = traceback.format_exc()
            self.root.after(0, lambda exc=exc, detail=detail: self._show_error("预检失败", exc, detail))

    def _after_preflight(self, info, rules, config):
        self.info = info
        preflight = info.get("preflight", {})
        errors = preflight.get("errors", [])
        warnings = preflight.get("warnings", [])
        if errors:
            self.run_button.config(state="normal")
            messagebox.showerror(
                "预检未通过",
                "请修正以下问题并点击“读取/刷新结构”：\n\n" + "\n".join(f"• {item}" for item in errors[:15]),
            )
            self.status.set(f"预检未通过：{len(errors)} 项错误")
            return
        if warnings:
            text = "\n".join(f"• {item}" for item in warnings[:12])
            if len(warnings) > 12:
                text += f"\n• 另有 {len(warnings) - 12} 项提醒，请查看拆分日志。"
            if not messagebox.askyesno(
                "预检提醒",
                text + "\n\n这些情况可由无数据策略和安全归一机制处理。是否继续拆分？",
            ):
                self.run_button.config(state="normal")
                self.status.set("用户根据预检提醒取消了拆分")
                return
        self._begin_run(rules, config)

    def _begin_run(self, rules, config):
        self.cancel_event.clear()
        self.run_button.config(state="disabled")
        self.cancel_button.config(state="normal")
        self.progress["value"] = 0
        self.status.set("正在拆分，请勿打开输出文件……")
        threading.Thread(target=self._run_worker, args=(rules, config), daemon=True).start()

    def cancel(self):
        self.cancel_event.set()
        self.status.set("正在安全取消；完成当前 Office 操作后停止……")
        self.cancel_button.config(state="disabled")

    def _run_worker(self, rules, config):
        try:
            output = split_workbook(
                self.source.get(), rules, self._on_progress, cancel_event=self.cancel_event, config=config
            )
            self.root.after(0, lambda output=output: self._done(output))
        except Exception as exc:
            detail = traceback.format_exc()
            self.root.after(0, lambda exc=exc, detail=detail: self._show_error("拆分失败", exc, detail))

    def _on_progress(self, text, current, total):
        self.root.after(0, lambda: (self.status.set(text), self.progress.configure(maximum=total, value=current)))

    def _done(self, output):
        self.run_button.config(state="normal")
        self.cancel_button.config(state="disabled")
        self.status.set(f"拆分完成：{output}")
        if messagebox.askyesno("完成", f"拆分完成。\n\n{output}\n\n是否打开结果目录？"):
            self._open_path(output)

    def _open_path(self, path):
        if sys.platform == "win32":
            os.startfile(str(path))
        elif sys.platform == "darwin":
            subprocess.run(["open", str(path)], check=False)
        else:
            subprocess.run(["xdg-open", str(path)], check=False)

    def _show_error(self, title, exc, detail=""):
        self.run_button.config(state="normal" if self.info else "disabled")
        self.cancel_button.config(state="disabled")
        message = str(exc).strip() if exc is not None else "未知错误"
        if not message or message == "None":
            message = repr(exc) if exc is not None else "未知错误（异常对象为空）"
        try:
            LOG_PATH.write_text(
                f"{title}\n源文件：{self.source.get()}\n平台：{sys.platform}\n"
                f"异常类型：{type(exc).__name__}\n异常内容：{message}\n\n{detail}\n",
                encoding="utf-8",
            )
        except Exception:
            pass
        self.status.set(message)
        if sys.platform == "darwin" and (
            "-1743" in message or "自动化权限" in message or "macOS 拒绝" in message
        ):
            if messagebox.askyesno(
                "需要授予 Excel 自动化权限",
                f"{message}\n\n是否现在打开 macOS“隐私与安全性”设置？\n\n详细日志：\n{LOG_PATH}",
            ):
                subprocess.run([
                    "open",
                    "x-apple.systempreferences:com.apple.preference.security?Privacy_Automation",
                ], check=False)
            return
        messagebox.showerror(title, f"{message}\n\n详细日志：\n{LOG_PATH}")


def main():
    # Some macOS Python/Tcl combinations can import tkinterdnd2 while its
    # native tkdnd library is incompatible.  File selection must still work,
    # so gracefully fall back to plain Tk instead of aborting at startup.
    if TkinterDnD:
        try:
            root = TkinterDnD.Tk()
            root._dnd_available = True
        except Exception:
            root = tk.Tk()
            root._dnd_available = False
    else:
        root = tk.Tk()
        root._dnd_available = False
    try:
        ttk.Style().theme_use("vista" if sys.platform == "win32" else "clam")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
