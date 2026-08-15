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
from .parsing import column_number, header_rows, manual_parts, split_headers
from .platform_backend import backend_name, read_workbook_info, split_workbook
from .rules import default_rule_for_sheet


APP_TITLE = "Excel 多Sheet通用拆分工具"
APP_VERSION = "2.0.0-alpha.1"
LOG_PATH = Path(tempfile.gettempdir()) / "Excel多Sheet拆分工具.log"


class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} {APP_VERSION}")
        self.root.geometry("1320x760")
        self.root.minsize(1080, 620)
        self.source = tk.StringVar()
        self.mapping_sheet = tk.StringVar(value="对应关系")
        self.output_template = tk.StringVar(value="{target}_{sources}")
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
            text=f"当前后端：{backend_name()}｜按任意主字段/辅助映射拆分，保留行不重建单元格。",
            foreground="#555",
        ).pack(anchor="w", pady=(2, 10))

        file_row = ttk.Frame(outer)
        file_row.pack(fill="x")
        entry = ttk.Entry(file_row, textvariable=self.source)
        entry.pack(side="left", fill="x", expand=True)
        ttk.Button(file_row, text="选择 Excel", command=self.choose_file).pack(side="left", padx=(8, 0))
        ttk.Button(file_row, text="读取/刷新结构", command=self.load_file).pack(side="left", padx=(8, 0))
        if DND_FILES and hasattr(entry, "drop_target_register"):
            entry.drop_target_register(DND_FILES)
            entry.dnd_bind("<<Drop>>", self._drop)

        config_row = ttk.Frame(outer)
        config_row.pack(fill="x", pady=(8, 4))
        ttk.Label(config_row, text="映射Sheet：").pack(side="left")
        ttk.Entry(config_row, textvariable=self.mapping_sheet, width=18).pack(side="left")
        ttk.Label(config_row, text="文件名：").pack(side="left", padx=(12, 0))
        ttk.Entry(config_row, textvariable=self.output_template, width=22).pack(side="left")
        ttk.Button(config_row, text="导入规则模板", command=self.import_template).pack(side="left", padx=(12, 0))
        ttk.Button(config_row, text="导出规则模板", command=self.export_template).pack(side="left", padx=(8, 0))
        ttk.Label(config_row, text="多表手动示例：表头 1-3;10，主列 A;D；无列填 -", foreground="#666").pack(side="right")

        self.summary = ttk.Label(outer, text="", foreground="#176b3a")
        self.summary.pack(anchor="w", pady=(6, 6))

        headers = ttk.Frame(outer)
        headers.pack(fill="x")
        columns = (
            ("Sheet", 25), ("处理", 9), ("主字段表头", 19), ("辅助字段表头", 19),
            ("识别", 11), ("表头行", 9), ("主列", 7), ("辅助列", 7), ("无数据", 11),
        )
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
            mapping_sheet=self.mapping_sheet.get().strip() or "对应关系",
            output_name_template=self.output_template.get().strip() or "{target}_{sources}",
            sheets=self._rules(),
        )

    def import_template(self):
        path = filedialog.askopenfilename(filetypes=[("拆分规则", "*.json")])
        if not path:
            return
        try:
            config = load_config(path)
            self.mapping_sheet.set(config.mapping_sheet)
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
        rules = list(self.loaded_rules.values()) or (self._rules() if self.rows else None)
        config = SplitConfig(
            mapping_sheet=self.mapping_sheet.get().strip() or "对应关系",
            output_name_template=self.output_template.get().strip() or "{target}_{sources}",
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
                "primary": tk.StringVar(value="、".join(default.primary_headers)),
                "secondary": tk.StringVar(value="、".join(default.secondary_headers)),
                "detection": tk.StringVar(value={
                    "auto": "自动", "primary": "主字段", "region": "主字段",
                    "secondary": "辅助字段", "manager": "辅助字段", "both": "两者",
                }.get(default.detection, "自动")),
                "header_rows": tk.StringVar(),
                "primary_col": tk.StringVar(),
                "secondary_col": tk.StringVar(),
                "empty": tk.StringVar(value="删除Sheet" if default.empty_policy == "delete" else "保留空表"),
            }
            if default.manual_tables:
                values["header_rows"].set(";".join(
                    f"{item.header_start_row}-{item.header_end_row}" for item in default.manual_tables
                ))
                values["primary_col"].set(";".join(str(item.primary_col or "-") for item in default.manual_tables))
                values["secondary_col"].set(";".join(
                    str(item.secondary_col or "-") for item in default.manual_tables
                ))
            diag = info.get("diagnostics", {}).get(name, {})
            suffix = f" [{diag.get('tables', 0)}表]" if name != self.mapping_sheet.get() else " [映射]"
            ttk.Label(self.sheet_frame, text=name + suffix, width=25).grid(row=row_num, column=0, sticky="w", pady=3)
            ttk.Combobox(self.sheet_frame, textvariable=values["mode"], values=("拆分", "保留", "不保留"),
                         width=8, state="readonly").grid(row=row_num, column=1)
            ttk.Entry(self.sheet_frame, textvariable=values["primary"], width=19).grid(row=row_num, column=2)
            ttk.Entry(self.sheet_frame, textvariable=values["secondary"], width=19).grid(row=row_num, column=3)
            ttk.Combobox(self.sheet_frame, textvariable=values["detection"],
                         values=("自动", "主字段", "辅助字段", "两者"), width=10,
                         state="readonly").grid(row=row_num, column=4)
            ttk.Entry(self.sheet_frame, textvariable=values["header_rows"], width=8).grid(row=row_num, column=5)
            ttk.Entry(self.sheet_frame, textvariable=values["primary_col"], width=6).grid(row=row_num, column=6)
            ttk.Entry(self.sheet_frame, textvariable=values["secondary_col"], width=6).grid(row=row_num, column=7)
            ttk.Combobox(self.sheet_frame, textvariable=values["empty"], values=("保留空表", "删除Sheet"),
                         width=10, state="readonly").grid(row=row_num, column=8)
            self.rows[name] = values

        mapping = info.get("mapping", {})
        mapping_text = "；".join(f"{target}：{'、'.join(sources) or '直接匹配'}" for target, sources in mapping.items())
        target_count = len(info.get("targets", []))
        mapping_state = "已找到映射表" if info.get("mapping_sheet_found") else "未找到映射表，将从主字段发现目标"
        self.summary.config(
            text=f"已连接 {info['office']}｜{len(info['sheets'])} 个 Sheet｜{target_count} 个目标｜{mapping_state}"
                 + (f"\n{mapping_text}" if mapping_text else "")
        )
        self.status.set("请确认规则；修改表头名称后可点击“读取/刷新结构”重新识别。")
        self.run_button.config(state="normal")

    def _rules(self) -> list[SheetRule]:
        mode_map = {"拆分": "split", "保留": "keep", "不保留": "drop"}
        detection_map = {"自动": "auto", "主字段": "primary", "辅助字段": "secondary", "两者": "both"}
        rules = []
        for name, values in self.rows.items():
            manual = []
            header_parts = manual_parts(values["header_rows"].get())
            primary_parts = manual_parts(values["primary_col"].get())
            secondary_parts = manual_parts(values["secondary_col"].get())
            for label, parts in (("主列", primary_parts), ("辅助列", secondary_parts)):
                if len(parts) not in {0, 1, len(header_parts)}:
                    raise ValueError(f"Sheet“{name}”的{label}数量必须为 1 或与表头数量一致。")
            for index, header_text in enumerate(header_parts):
                header_range = header_rows(header_text)
                primary_text = primary_parts[index if len(primary_parts) > 1 else 0] if primary_parts else ""
                secondary_text = secondary_parts[index if len(secondary_parts) > 1 else 0] if secondary_parts else ""
                primary_col = column_number(primary_text)
                secondary_col = column_number(secondary_text)
                if not primary_col and detection_map[values["detection"].get()] != "secondary":
                    raise ValueError(f"Sheet“{name}”设置了手动表头行，但第{index + 1}张表未填写主列。")
                next_start = header_rows(header_parts[index + 1])[0] if index + 1 < len(header_parts) else None
                manual.append(ManualTableRule(
                    header_start_row=header_range[0],
                    header_end_row=header_range[1],
                    data_start_row=header_range[1] + 1,
                    data_end_row=next_start - 1 if next_start else None,
                    primary_col=primary_col,
                    secondary_col=secondary_col,
                ))
            rules.append(SheetRule(
                name=name,
                mode=mode_map[values["mode"].get()],
                empty_policy="delete" if values["empty"].get() == "删除Sheet" else "keep_empty",
                detection=detection_map[values["detection"].get()],
                remove_filtered_rows=self.remove_filtered_rows.get(),
                primary_headers=split_headers(values["primary"].get()),
                secondary_headers=split_headers(values["secondary"].get()),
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
        warnings = [
            name for name, diag in self.info.get("diagnostics", {}).items()
            if self.rows.get(name) and self.rows[name]["mode"].get() == "拆分" and not diag.get("tables")
        ]
        if warnings:
            messagebox.showerror(
                "预检未通过",
                "以下 Sheet 设为拆分，但未识别到表格：\n\n"
                + "\n".join(warnings)
                + "\n\n请修改表头名称/手动规则，或将 Sheet 改为保留/不保留。",
            )
            return
        if not any(rule.mode == "split" for rule in rules):
            if not messagebox.askyesno("确认", "没有 Sheet 设为拆分，仍要生成目标副本吗？"):
                return
        self.cancel_event.clear()
        self.run_button.config(state="disabled")
        self.cancel_button.config(state="normal")
        self.progress["value"] = 0
        self.status.set("正在拆分，请勿打开输出文件……")
        config = self._config()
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
        messagebox.showerror(title, f"{message}\n\n详细日志：\n{LOG_PATH}")


def main():
    root_cls = TkinterDnD.Tk if TkinterDnD else tk.Tk
    root = root_cls()
    try:
        ttk.Style().theme_use("vista" if sys.platform == "win32" else "clam")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
