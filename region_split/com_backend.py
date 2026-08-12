from __future__ import annotations

import os
import shutil
import time
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Callable

from .rules import (
    MANAGER_HEADERS,
    REGION_HEADERS,
    Mapping,
    SheetRule,
    TableSpec,
    cell_matches_target,
    default_rule_for_sheet,
    header_alias_rank,
    normalize,
    safe_filename,
    unique_output_label,
)


Progress = Callable[[str, int, int], None]


class OfficeUnavailable(RuntimeError):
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
    raise OfficeUnavailable(
        "Microsoft Excel 和 WPS 表格均无法打开该文件。请先在桌面软件中手动打开并关闭一次，"
        "确认文件未受保护、未被占用。\n" + "\n".join(errors)
    )


def _matrix(value, rows: int, cols: int) -> list[list[object]]:
    if rows == 1 and cols == 1:
        return [[value]]
    if rows == 1:
        if isinstance(value, tuple) and value and not isinstance(value[0], tuple):
            return [list(value)]
    if cols == 1 and isinstance(value, tuple) and value and not isinstance(value[0], tuple):
        return [[v] for v in value]
    return [list(r) for r in value]


def read_workbook_info(path: str) -> dict:
    app = wb = None
    try:
        app, office, wb = _open_with_available_office(path, True)
        sheets = [wb.Worksheets.Item(i).Name for i in range(1, wb.Worksheets.Count + 1)]
        if "对应关系" not in sheets:
            raise ValueError("工作簿中未找到“对应关系”Sheet。")
        mapping = _read_mapping(wb.Worksheets.Item("对应关系"))
        if not mapping.regions:
            raise ValueError("“对应关系”Sheet 未读取到有效地区。默认要求 A 列地区、B 列经理。")
        diagnostics = {}
        for name in sheets:
            if name == "对应关系":
                diagnostics[name] = {"tables": 0, "note": "映射表，默认原样保留"}
                continue
            rule = default_rule_for_sheet(name)
            tables = detect_tables(wb.Worksheets.Item(name), rule)
            diagnostics[name] = {
                "tables": len(tables),
                "headers": [t.header_row for t in tables],
                "note": "" if tables else "未自动识别到拆分表头",
            }
        return {
            "office": office,
            "sheets": sheets,
            "regions": mapping.regions,
            "mapping": {
                r: sorted(mapping.region_to_managers.get(r, set())) for r in mapping.regions
            },
            "diagnostics": diagnostics,
        }
    finally:
        if wb is not None:
            wb.Close(False)
        if app is not None:
            app.Quit()


def _read_mapping(ws) -> Mapping:
    used = ws.UsedRange
    first_row = int(used.Row)
    last_row = first_row + int(used.Rows.Count) - 1
    rows = []
    for r in range(first_row, last_row + 1):
        rows.append((ws.Cells(r, 1).Value, ws.Cells(r, 2).Value))
    return Mapping.from_rows(rows)


def _used_bounds(ws) -> tuple[int, int, int, int]:
    used = ws.UsedRange
    return (
        int(used.Row),
        int(used.Column),
        int(used.Row + used.Rows.Count - 1),
        int(used.Column + used.Columns.Count - 1),
    )


def detect_tables(ws, rule: SheetRule) -> list[TableSpec]:
    first_row, first_col, last_row, last_col = _used_bounds(ws)
    row_count, col_count = last_row - first_row + 1, last_col - first_col + 1
    values = _matrix(ws.Range(ws.Cells(first_row, first_col), ws.Cells(last_row, last_col)).Value,
                     row_count, col_count)
    header_hits: dict[int, dict[str, list[tuple[int, int]]]] = {}
    for rr, row in enumerate(values, start=first_row):
        for cc, value in enumerate(row, start=first_col):
            region_rank = header_alias_rank(value, rule.region_headers)
            manager_rank = header_alias_rank(value, rule.manager_headers)
            if region_rank is not None:
                header_hits.setdefault(rr, {"region": [], "manager": []})["region"].append((region_rank, cc))
            if manager_rank is not None:
                header_hits.setdefault(rr, {"region": [], "manager": []})["manager"].append((manager_rank, cc))

    tables: list[TableSpec] = []
    hit_rows = sorted(header_hits)
    for i, header_row in enumerate(hit_rows):
        hits = header_hits[header_row]
        # Prefer the semantic "地区" column over an earlier physical "大区" column.
        region_col = min(hits["region"])[1] if hits["region"] else None
        manager_col = min(hits["manager"])[1] if hits["manager"] else None
        if rule.detection == "region" and not region_col:
            continue
        if rule.detection == "manager" and not manager_col:
            continue
        if rule.detection == "both" and not (region_col and manager_col):
            continue
        if not region_col and not manager_col:
            continue

        # A following recognized header row closes a vertically stacked table.
        next_header = next((r for r in hit_rows[i + 1:] if r > header_row), last_row + 1)
        end = min(last_row, next_header - 1)
        key_cols = [c for c in (region_col, manager_col) if c]
        blank_run = 0
        last_content = header_row
        for r in range(header_row + 1, end + 1):
            has_any = any(normalize(ws.Cells(r, c).Value) for c in key_cols)
            if has_any:
                blank_run = 0
                last_content = r
            else:
                blank_run += 1
                # Three blank key rows normally mark the end but keep structural spacing.
                if blank_run >= 3:
                    end = max(last_content, r - blank_run)
                    break
        if end >= header_row + 1:
            tables.append(TableSpec(header_row, header_row + 1, end, first_col, last_col,
                                    region_col, manager_col))
    return tables


def _process_split_sheet(ws, rule: SheetRule, target: str, mapping: Mapping) -> dict:
    tables = detect_tables(ws, rule)
    if not tables:
        return {"tables": 0, "kept": 0, "removed": 0, "warning": "未识别到地区/经理表头"}
    kept = removed = 0
    row_outcomes: dict[int, set[bool]] = {}
    row_ranges: dict[int, tuple[int, int]] = {}
    for table in tables:
        for row in range(table.first_data_row, table.last_data_row + 1):
            region_value = ws.Cells(row, table.region_col).Value if table.region_col else None
            manager_value = ws.Cells(row, table.manager_col).Value if table.manager_col else None
            verdict = cell_matches_target(region_value, manager_value, target, mapping)
            if verdict is True:
                kept += 1
                row_outcomes.setdefault(row, set()).add(True)
            elif verdict is False:
                row_outcomes.setdefault(row, set()).add(False)
                if row in row_ranges:
                    old_first, old_last = row_ranges[row]
                    row_ranges[row] = (min(old_first, table.first_col), max(old_last, table.last_col))
                else:
                    row_ranges[row] = (table.first_col, table.last_col)

    # Delete bottom-up so earlier table coordinates remain valid while processing.
    # A physical row shared by horizontal tables is not deleted if any table matched it.
    filtered_rows = sorted(
        (row for row, outcomes in row_outcomes.items() if False in outcomes and True not in outcomes),
        reverse=True,
    )
    for row in filtered_rows:
        if rule.remove_filtered_rows:
            ws.Rows(row).EntireRow.Delete()
        else:
            first_col, last_col = row_ranges[row]
            ws.Range(ws.Cells(row, first_col), ws.Cells(row, last_col)).ClearContents()
        removed += 1
    return {
        "tables": len(tables),
        "kept": kept,
        "removed": removed,
        "warning": "" if rule.remove_filtered_rows else "不匹配行已清空但未删除",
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
        names = [source_wb.Worksheets.Item(i).Name for i in range(1, source_wb.Worksheets.Count + 1)]
        if "对应关系" not in names:
            raise ValueError("工作簿中未找到“对应关系”Sheet。")
        mapping = _read_mapping(source_wb.Worksheets.Item("对应关系"))
        source_wb.Close(False)
        source_wb = None
        if not mapping.regions:
            raise ValueError("对应关系中没有有效地区/经理映射。")

        rule_by_name = {r.name: r for r in rules}
        total = len(mapping.regions)
        extension = source_path.suffix.lower()
        for index, region in enumerate(mapping.regions, start=1):
            managers = mapping.region_to_managers.get(region, set())
            label = unique_output_label(region, managers)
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
                    rule = rule_by_name.get(sheet_name, SheetRule(sheet_name, mode="keep"))
                    if rule.mode == "drop":
                        _delete_sheet(wb, sheet_name)
                        logs.append({"地区": region, "经理": "、".join(sorted(managers)),
                                     "Sheet": sheet_name, "模式": "不保留", "表格数": 0,
                                     "保留数据行": 0, "移除数据行": 0, "备注": ""})
                    elif rule.mode == "keep":
                        logs.append({"地区": region, "经理": "、".join(sorted(managers)),
                                     "Sheet": sheet_name, "模式": "保留", "表格数": 0,
                                     "保留数据行": "原样", "移除数据行": 0, "备注": ""})
                    else:
                        result = _process_split_sheet(wb.Worksheets.Item(sheet_name), rule, region, mapping)
                        note = result["warning"]
                        if result["kept"] == 0 and rule.empty_policy == "delete":
                            _delete_sheet(wb, sheet_name)
                            note = (note + "；" if note else "") + "目标地区无数据，已删除Sheet"
                        logs.append({"地区": region, "经理": "、".join(sorted(managers)),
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


def _write_log(app, path: Path, source: Path, office: str, logs: list[dict], rules: list[SheetRule]) -> None:
    wb = app.Workbooks.Add()
    try:
        ws = wb.Worksheets.Item(1)
        ws.Name = "拆分日志"
        headers = ["地区", "经理", "Sheet", "模式", "表格数", "保留数据行", "移除数据行", "备注"]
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
            ("自动化程序", office), ("版本", "1.0.3"),
            ("保真策略", "复制整本工作簿后，从下往上删除不匹配数据行；保留行不重建单元格"),
        ]
        for i, row in enumerate(info, start=1):
            meta.Cells(i, 1).Value, meta.Cells(i, 2).Value = row
        meta.Columns.AutoFit()
        # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.SaveAs(str(path), 51)
    finally:
        wb.Close(False)
