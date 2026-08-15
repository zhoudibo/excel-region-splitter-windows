from __future__ import annotations

import os
import shutil
from datetime import datetime
from pathlib import Path
from typing import Callable

from .engine import Mapping, detect_tables as detect_tables_matrix, discover_targets, plan_sheet
from .models import SheetRule, SplitConfig, TableSpec
from .rules import default_rule_for_sheet, output_label


Progress = Callable[[str, int, int], None]


class OfficeUnavailable(RuntimeError):
    pass


class SplitCancelled(RuntimeError):
    pass


OFFICE_CANDIDATES = (
    ("Excel.Application", "Microsoft Excel"),
    ("ket.Application", "WPS Spreadsheets"),
    ("KET.Application", "WPS Spreadsheets"),
)


def _new_office(prog_id: str, label: str):
    if os.name != "nt":
        raise OfficeUnavailable("COM 自动化仅可在 Windows 上运行。")
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx(prog_id)
    if app is None:
        raise OfficeUnavailable(f"{label} COM 返回空的 Application 对象。")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        app.AskToUpdateLinks = False
    except Exception:
        pass
    return app


def _open_workbook(app, path: str | Path, read_only: bool):
    filename = str(Path(path).resolve())
    errors = []
    attempts = (
        lambda: app.Workbooks.Open(FileName=filename, UpdateLinks=0, ReadOnly=read_only),
        lambda: app.Workbooks.Open(filename, 0, read_only),
        lambda: app.Workbooks.Open(filename),
    )
    for attempt in attempts:
        try:
            workbook = attempt()
            if workbook is not None:
                return workbook
            errors.append("Workbooks.Open returned None")
        except Exception as exc:
            errors.append(repr(exc))
    raise OfficeUnavailable("无法打开工作簿：" + filename + "\n" + "\n".join(errors))


def _open_with_available_office(path: str | Path, read_only: bool):
    errors = []
    for prog_id, label in OFFICE_CANDIDATES:
        app = None
        try:
            app = _new_office(prog_id, label)
            workbook = _open_workbook(app, path, read_only)
            return app, label, workbook
        except Exception as exc:
            errors.append(f"{label} [{prog_id}]: {repr(exc)}")
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
            _co_uninitialize()
    raise OfficeUnavailable(
        "Microsoft Excel 和 WPS 表格均无法打开该文件。请先在桌面软件中手动打开并关闭一次，"
        "确认文件未受保护、未被占用。\n" + "\n".join(errors)
    )


def _co_uninitialize() -> None:
    if os.name != "nt":
        return
    try:
        import pythoncom

        pythoncom.CoUninitialize()
    except Exception:
        pass


def _matrix(value, rows: int, cols: int) -> list[list[object]]:
    if rows == 1 and cols == 1:
        return [[value]]
    if rows == 1:
        if isinstance(value, tuple) and value and not isinstance(value[0], tuple):
            return [list(value)]
    if cols == 1 and isinstance(value, tuple) and value and not isinstance(value[0], tuple):
        return [[v] for v in value]
    return [list(r) for r in value]


def read_workbook_info(
    path: str,
    rules: list[SheetRule] | None = None,
    config: SplitConfig | None = None,
) -> dict:
    app = wb = None
    try:
        app, office, wb = _open_with_available_office(path, True)
        sheets = [wb.Worksheets.Item(i).Name for i in range(1, wb.Worksheets.Count + 1)]
        config = config or SplitConfig()
        mapping = Mapping.empty()
        if config.mapping_sheet in sheets:
            mapping = _read_mapping(
                wb.Worksheets.Item(config.mapping_sheet),
                config.mapping_target_col,
                config.mapping_source_col,
            )
        rule_by_name = {item.name: item for item in (rules or [])}
        diagnostics = {}
        discovered: list[str] = []
        seen_targets: set[str] = set(mapping.targets)
        for name in sheets:
            if name == config.mapping_sheet:
                diagnostics[name] = {"tables": 0, "note": "映射表，默认原样保留"}
                continue
            rule = rule_by_name.get(name, default_rule_for_sheet(name))
            first_row, first_col, _, _, values = _read_sheet_matrix(wb.Worksheets.Item(name))
            tables = detect_tables_matrix(values, rule, first_row=first_row, first_col=first_col)
            if rule.mode == "split" and not mapping.targets:
                for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                    if target not in seen_targets:
                        seen_targets.add(target)
                        discovered.append(target)
            diagnostics[name] = {
                "tables": len(tables),
                "headers": [t.header_row for t in tables],
                "table_specs": [
                    {
                        "header_start": t.header_start_row,
                        "header_end": t.header_end_row,
                        "data_start": t.first_data_row,
                        "data_end": t.last_data_row,
                        "primary_col": t.primary_col,
                        "secondary_col": t.secondary_col,
                    }
                    for t in tables
                ],
                "note": "" if tables else "未自动识别到拆分表头",
            }
        targets = mapping.targets + discovered
        return {
            "office": office,
            "sheets": sheets,
            "targets": targets,
            "regions": targets,
            "mapping": {
                target: sorted(mapping.target_to_sources.get(target, set())) for target in mapping.targets
            },
            "mapping_sheet_found": config.mapping_sheet in sheets,
            "diagnostics": diagnostics,
        }
    finally:
        if wb is not None:
            wb.Close(False)
        if app is not None:
            app.Quit()
        _co_uninitialize()


def _read_mapping(ws, target_col: int = 1, source_col: int = 2) -> Mapping:
    used = ws.UsedRange
    first_row = int(used.Row)
    last_row = first_row + int(used.Rows.Count) - 1
    rows = []
    for r in range(first_row, last_row + 1):
        rows.append((ws.Cells(r, target_col).Value, ws.Cells(r, source_col).Value))
    return Mapping.from_rows(rows)


def _used_bounds(ws) -> tuple[int, int, int, int]:
    used = ws.UsedRange
    return (
        int(used.Row),
        int(used.Column),
        int(used.Row + used.Rows.Count - 1),
        int(used.Column + used.Columns.Count - 1),
    )


def _read_sheet_matrix(ws) -> tuple[int, int, int, int, list[list[object]]]:
    first_row, first_col, last_row, last_col = _used_bounds(ws)
    row_count, col_count = last_row - first_row + 1, last_col - first_col + 1
    values = _matrix(
        ws.Range(ws.Cells(first_row, first_col), ws.Cells(last_row, last_col)).Value,
        row_count,
        col_count,
    )
    return first_row, first_col, last_row, last_col, values


def detect_tables(ws, rule: SheetRule) -> list[TableSpec]:
    first_row, first_col, _, _, values = _read_sheet_matrix(ws)
    return detect_tables_matrix(values, rule, first_row=first_row, first_col=first_col)


def _process_split_sheet(ws, rule: SheetRule, target: str, mapping: Mapping) -> dict:
    first_row, first_col, _, _, values = _read_sheet_matrix(ws)
    tables = detect_tables_matrix(values, rule, first_row=first_row, first_col=first_col)
    if not tables:
        raise ValueError(f"Sheet“{ws.Name}”设为拆分，但未识别到表头。请改为保留/不保留或配置手动表格规则。")
    plan = plan_sheet(
        ws.Name,
        values,
        tables,
        target,
        mapping,
        rule,
        first_row=first_row,
        first_col=first_col,
    )
    for row in sorted(plan.removed_rows, reverse=True):
        ws.Rows(row).EntireRow.Delete()
    for item in sorted(plan.clear_ranges, key=lambda value: value.row, reverse=True):
        ws.Range(ws.Cells(item.row, item.first_col), ws.Cells(item.row, item.last_col)).ClearContents()
    return {
        "tables": len(tables),
        "kept": plan.kept_count,
        "removed": plan.removed_count or len(plan.clear_ranges),
        "warning": "；".join(plan.warnings) if plan.warnings else (
            "" if rule.remove_filtered_rows else "不匹配行已清空但未删除"
        ),
    }


def _delete_sheet(wb, name: str) -> None:
    if wb.Worksheets.Count <= 1:
        ws = wb.Worksheets.Item(name)
        ws.Cells.ClearContents()
        ws.Name = "空"
    else:
        wb.Worksheets.Item(name).Delete()


def split_workbook(
    source: str,
    rules: list[SheetRule],
    progress: Progress | None = None,
    cancel_event=None,
    config: SplitConfig | None = None,
) -> Path:
    source_path = Path(source).resolve()
    if not source_path.exists():
        raise FileNotFoundError(source)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir = source_path.parent / f"拆分结果_{stamp}"
    output_dir.mkdir(parents=True, exist_ok=False)

    app = source_wb = None
    logs: list[dict] = []
    try:
        app, office, source_wb = _open_with_available_office(source_path, True)
        config = config or SplitConfig(sheets=rules)
        names = [source_wb.Worksheets.Item(i).Name for i in range(1, source_wb.Worksheets.Count + 1)]
        mapping = Mapping.empty()
        if config.mapping_sheet in names:
            mapping = _read_mapping(
                source_wb.Worksheets.Item(config.mapping_sheet),
                config.mapping_target_col,
                config.mapping_source_col,
            )
        rule_by_name = {r.name: r for r in rules}
        targets = list(mapping.targets)
        seen_targets = set(targets)
        for sheet_name in names:
            rule = rule_by_name.get(sheet_name, default_rule_for_sheet(sheet_name))
            if rule.mode != "split" or sheet_name == config.mapping_sheet:
                continue
            first_row, first_col, _, _, values = _read_sheet_matrix(source_wb.Worksheets.Item(sheet_name))
            tables = detect_tables_matrix(values, rule, first_row=first_row, first_col=first_col)
            if not mapping.targets:
                for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                    if target not in seen_targets:
                        seen_targets.add(target)
                        targets.append(target)
        source_wb.Close(False)
        source_wb = None
        if not targets:
            raise ValueError("没有发现可拆分的目标值。请检查映射表、表头名称或手动表格配置。")

        total = len(targets)
        extension = source_path.suffix.lower()
        for index, target in enumerate(targets, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise SplitCancelled("用户已取消拆分任务。")
            sources = mapping.target_to_sources.get(target, set())
            label = output_label(config.output_name_template, target, sources)
            output_path = output_dir / f"{label}{extension}"
            shutil.copyfile(source_path, output_path)
            try:
                output_path.chmod(output_path.stat().st_mode | 0o200)
            except OSError:
                pass
            if progress:
                progress(f"正在生成：{output_path.name}", index - 1, total)
            wb = _open_workbook(app, output_path, False)
            try:
                sheet_names = [wb.Worksheets.Item(i).Name for i in range(1, wb.Worksheets.Count + 1)]
                for sheet_name in reversed(sheet_names):
                    if cancel_event is not None and cancel_event.is_set():
                        raise SplitCancelled("用户已取消拆分任务。")
                    rule = rule_by_name.get(sheet_name, SheetRule(sheet_name, mode="keep"))
                    if rule.mode == "drop":
                        _delete_sheet(wb, sheet_name)
                        logs.append({"目标": target, "映射来源": "、".join(sorted(sources)),
                                     "Sheet": sheet_name, "模式": "不保留", "表格数": 0,
                                     "保留数据行": 0, "移除数据行": 0, "备注": ""})
                    elif rule.mode == "keep":
                        logs.append({"目标": target, "映射来源": "、".join(sorted(sources)),
                                     "Sheet": sheet_name, "模式": "保留", "表格数": 0,
                                     "保留数据行": "原样", "移除数据行": 0, "备注": ""})
                    else:
                        result = _process_split_sheet(wb.Worksheets.Item(sheet_name), rule, target, mapping)
                        note = result["warning"]
                        if result["kept"] == 0 and rule.empty_policy == "delete":
                            _delete_sheet(wb, sheet_name)
                            note = (note + "；" if note else "") + "目标地区无数据，已删除Sheet"
                        logs.append({"目标": target, "映射来源": "、".join(sorted(sources)),
                                     "Sheet": sheet_name, "模式": "拆分", "表格数": result["tables"],
                                     "保留数据行": result["kept"], "移除数据行": result["removed"],
                                     "备注": note})
                wb.Save()
            finally:
                wb.Close(True)
            if progress:
                progress(f"已完成：{output_path.name}", index, total)

        _write_log(app, output_dir / "拆分日志.xlsx", source_path, office, logs, rules)
        return output_dir
    except Exception:
        # Keep the folder for diagnosis; never touch the source workbook.
        raise
    finally:
        if source_wb is not None:
            source_wb.Close(False)
        if app is not None:
            app.Quit()
        _co_uninitialize()


def _write_log(app, path: Path, source: Path, office: str, logs: list[dict], rules: list[SheetRule]) -> None:
    wb = app.Workbooks.Add()
    try:
        ws = wb.Worksheets.Item(1)
        ws.Name = "拆分日志"
        headers = ["目标", "映射来源", "Sheet", "模式", "表格数", "保留数据行", "移除数据行", "备注"]
        ws.Range(ws.Cells(1, 1), ws.Cells(1, len(headers))).Value = tuple(headers)
        for r, item in enumerate(logs, start=2):
            ws.Range(ws.Cells(r, 1), ws.Cells(r, len(headers))).Value = tuple(item[h] for h in headers)
        ws.Rows(1).Font.Bold = True
        ws.Rows(1).Interior.Color = 0xD9EAD3
        ws.Columns.AutoFit()
        meta = wb.Worksheets.Add(After=ws)
        meta.Name = "运行信息"
        info = [
            ("源文件", str(source)), ("运行时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("自动化程序", office), ("版本", "2.0.0-alpha.1"),
            ("保真策略", "复制整本工作簿后，从下往上删除不匹配数据行；保留行不重建单元格"),
        ]
        for i, row in enumerate(info, start=1):
            meta.Cells(i, 1).Value, meta.Cells(i, 2).Value = row
        meta.Columns.AutoFit()
        # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.SaveAs(str(path), 51)
    finally:
        wb.Close(False)
