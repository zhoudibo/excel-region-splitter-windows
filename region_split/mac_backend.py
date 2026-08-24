from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

from .com_backend import SplitCancelled
from .engine import (
    Mapping, analyze_split_sheet, build_workbook_preflight, detect_split_tables,
    discover_targets, match_key, plan_sheet,
)
from .models import SheetRule, SplitConfig
from .rules import default_rule_for_sheet, output_label


class MacExcelUnavailable(RuntimeError):
    pass


class MacExcelPermissionDenied(MacExcelUnavailable):
    pass


def _exception_chain_text(exc: BaseException) -> str:
    parts = []
    current: BaseException | None = exc
    while current is not None and current not in parts:
        parts.append(current)
        current = current.__cause__ or current.__context__
    return " | ".join(f"{type(item).__name__}: {item}" for item in parts)


def is_automation_permission_error(exc: BaseException) -> bool:
    detail = _exception_chain_text(exc).lower()
    return "-1743" in detail or "declined permission" in detail or "not authorized" in detail


def _xlwings():
    try:
        import xlwings as xw
    except Exception as exc:
        raise MacExcelUnavailable(
            "macOS 高保真模式需要 Microsoft Excel for Mac 和 xlwings。请运行安装脚本后重试。"
        ) from exc
    return xw


def _new_app():
    xw = _xlwings()
    excel_paths = (Path("/Applications/Microsoft Excel.app"), Path.home() / "Applications/Microsoft Excel.app")
    if not any(path.exists() for path in excel_paths):
        raise MacExcelUnavailable("未找到 Microsoft Excel for Mac。请先安装桌面版 Excel。")
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        return app
    except Exception as exc:
        if is_automation_permission_error(exc):
            raise MacExcelPermissionDenied(
                "Microsoft Excel 已安装，但 macOS 拒绝了自动化权限（错误 -1743）。\n\n"
                "请打开：系统设置 → 隐私与安全性 → 自动化，找到“Excel多Sheet拆分工具”，"
                "并开启其下方的 Microsoft Excel。\n\n"
                "如果列表中没有本工具，请关闭工具，在终端运行：\n"
                "tccutil reset AppleEvents com.zhoudibo.excelmultisheetsplitter\n"
                "然后重新打开工具并在系统弹窗中选择“允许”。"
            ) from exc
        raise MacExcelUnavailable(
            "Microsoft Excel 已安装，但自动化启动失败。请先手动打开并关闭 Excel 后重试；"
            "若仍失败，请查看详细日志。"
        ) from exc


def _matrix(value, rows: int, cols: int) -> list[list[object]]:
    if rows == 1 and cols == 1:
        return [[value]]
    if rows == 1:
        return [list(value)] if isinstance(value, (list, tuple)) else [[value]]
    if cols == 1:
        return [[item] for item in value]
    return [list(item) for item in value]


def _read_sheet(sheet):
    used = sheet.used_range
    first_row, first_col = int(used.row), int(used.column)
    last_row, last_col = int(used.last_cell.row), int(used.last_cell.column)
    rows, cols = last_row - first_row + 1, last_col - first_col + 1
    values = _matrix(sheet.range((first_row, first_col), (last_row, last_col)).value, rows, cols)
    return first_row, first_col, last_row, last_col, values


def _read_mapping(sheet, target_col: int, source_col: int) -> Mapping:
    first_row, _, last_row, _, _ = _read_sheet(sheet)
    if target_col == source_col:
        return Mapping.empty()
    targets = sheet.range((first_row, target_col), (last_row, target_col)).value
    sources = sheet.range((first_row, source_col), (last_row, source_col)).value
    targets = targets if isinstance(targets, list) else [targets]
    sources = sources if isinstance(sources, list) else [sources]
    rows = [[target, source] for target, source in zip(targets, sources)]
    return Mapping.from_rows(rows)


def _delete_row(sheet, row: int) -> None:
    errors = []
    for operation in (
        lambda: sheet.range(f"{row}:{row}").delete(),
        lambda: sheet.api.rows[row].delete(),
    ):
        try:
            operation()
            return
        except Exception as exc:
            errors.append(repr(exc))
    raise RuntimeError(f"Excel for Mac 删除第{row}行失败：{' | '.join(errors)}")


def _delete_sheet(book, name: str) -> None:
    if len(book.sheets) <= 1:
        sheet = book.sheets[name]
        sheet.used_range.clear_contents()
        sheet.name = "空"
    else:
        book.sheets[name].delete()


def read_workbook_info(
    path: str,
    rules: list[SheetRule] | None = None,
    config: SplitConfig | None = None,
) -> dict:
    app = book = None
    try:
        app = _new_app()
        book = app.books.open(str(Path(path).resolve()), update_links=False, read_only=True)
        config = config or SplitConfig()
        names = [sheet.name for sheet in book.sheets]
        rule_by_name = {item.name: item for item in (rules or [])}
        diagnostics, discovered, seen, analyses = {}, [], set(), {}
        for name in names:
            rule = rule_by_name.get(name, default_rule_for_sheet(name))
            first_row, first_col, _, last_col, values = _read_sheet(book.sheets[name])
            tables = detect_split_tables(values, rule, first_row=first_row, first_col=first_col)
            analysis = analyze_split_sheet(
                values, tables, rule, first_row=first_row, first_col=first_col
            )
            analysis["split"] = rule.mode == "split"
            analyses[name] = analysis
            if rule.mode == "split":
                for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                    key = match_key(target)
                    if key not in seen:
                        seen.add(key)
                        discovered.append(target)
            diagnostics[name] = {
                "tables": len(tables),
                "headers": [item.header_row for item in tables],
                "table_specs": [
                    {
                        "header_start": item.header_start_row,
                        "header_end": item.header_end_row,
                        "data_start": item.first_data_row,
                        "data_end": item.last_data_row,
                        "split_col": item.primary_col,
                    }
                    for item in tables
                ],
                "first_col": first_col,
                "last_col": last_col,
                "note": "" if tables else ("请选择拆分列" if rule.split_column is None else "未识别到表格；可填写表头行"),
                "analysis": analysis,
            }
        return {
            "office": "Microsoft Excel for Mac",
            "sheets": names,
            "targets": discovered,
            "regions": discovered,
            "diagnostics": diagnostics,
            "preflight": build_workbook_preflight(analyses),
        }
    finally:
        if book is not None:
            book.close()
        if app is not None:
            app.quit()


def split_workbook(source: str, rules: list[SheetRule], progress=None, cancel_event=None, config=None) -> Path:
    source_path = Path(source).resolve()
    config = config or SplitConfig(sheets=rules)
    output_dir = source_path.parent / f"拆分结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    output_dir.mkdir(parents=True, exist_ok=False)
    app = source_book = None
    logs = []
    try:
        app = _new_app()
        source_book = app.books.open(str(source_path), update_links=False, read_only=True)
        names = [sheet.name for sheet in source_book.sheets]
        mapping = Mapping.empty()
        rule_by_name = {item.name: item for item in rules}
        targets, seen, analyses = [], set(), {}
        for name in names:
            rule = rule_by_name.get(name, default_rule_for_sheet(name))
            if rule.mode != "split":
                analyses[name] = {"split": False, "errors": [], "warnings": [], "targets": []}
                continue
            first_row, first_col, _, _, values = _read_sheet(source_book.sheets[name])
            tables = detect_split_tables(values, rule, first_row=first_row, first_col=first_col)
            analysis = analyze_split_sheet(
                values, tables, rule, first_row=first_row, first_col=first_col
            )
            analysis["split"] = True
            analyses[name] = analysis
            for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                key = match_key(target)
                if key not in seen:
                    seen.add(key)
                    targets.append(target)
        preflight = build_workbook_preflight(analyses)
        if preflight["errors"]:
            raise ValueError("拆分预检未通过：\n" + "\n".join(preflight["errors"]))
        source_book.close()
        source_book = None
        if not targets:
            raise ValueError("没有发现可拆分值。请为拆分 Sheet 选择一列，并检查该列的数据或表头行。")

        for index, target in enumerate(targets, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise SplitCancelled("用户已取消拆分任务。")
            sources: set[str] = set()
            output = output_dir / f"{output_label(config.output_name_template, target, sources)}{source_path.suffix.lower()}"
            shutil.copyfile(source_path, output)
            if progress:
                progress(f"正在生成：{output.name}", index - 1, len(targets))
            book = app.books.open(str(output), update_links=False, read_only=False)
            try:
                for name in reversed([sheet.name for sheet in book.sheets]):
                    if cancel_event is not None and cancel_event.is_set():
                        raise SplitCancelled("用户已取消拆分任务。")
                    rule = rule_by_name.get(name, SheetRule(name, mode="keep"))
                    if rule.mode == "drop":
                        _delete_sheet(book, name)
                        logs.append([target, name, "不保留", 0, 0, 0, ""])
                        continue
                    if rule.mode == "keep":
                        logs.append([target, name, "保留", 0, "原样", 0, ""])
                        continue
                    sheet = book.sheets[name]
                    first_row, first_col, _, _, values = _read_sheet(sheet)
                    tables = detect_split_tables(values, rule, first_row=first_row, first_col=first_col)
                    if not tables:
                        raise ValueError(
                            f"Sheet“{name}”设为拆分，但未识别到表头。请改为保留/不保留或配置手动表格规则。"
                        )
                    plan = plan_sheet(name, values, tables, target, mapping, rule,
                                      first_row=first_row, first_col=first_col)
                    for row in sorted(plan.removed_rows, reverse=True):
                        _delete_row(sheet, row)
                    for item in sorted(plan.clear_ranges, key=lambda value: value.row, reverse=True):
                        sheet.range((item.row, item.first_col), (item.row, item.last_col)).clear_contents()
                    note = "；".join(plan.warnings)
                    if plan.kept_count == 0 and rule.empty_policy == "delete":
                        _delete_sheet(book, name)
                        note = (note + "；" if note else "") + "目标无数据，已删除Sheet"
                    logs.append([target, name, "拆分", len(tables),
                                 plan.kept_count, plan.removed_count, note])
                book.save()
            finally:
                book.close()
            if progress:
                progress(f"已完成：{output.name}", index, len(targets))
        _write_log(app, output_dir / "拆分日志.xlsx", source_path, logs)
        return output_dir
    finally:
        if source_book is not None:
            source_book.close()
        if app is not None:
            app.quit()


def _write_log(app, path: Path, source: Path, logs: list[list[object]]) -> None:
    book = app.books.add()
    try:
        sheet = book.sheets[0]
        sheet.name = "拆分日志"
        headers = ["拆分值", "Sheet", "模式", "表格数", "保留数据行", "移除数据行", "备注"]
        sheet.range("A1").value = [headers] + logs
        sheet.range("A1:G1").font.bold = True
        sheet.autofit("c")
        book.save(str(path))
    finally:
        book.close()
