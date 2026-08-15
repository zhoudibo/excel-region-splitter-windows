from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

from .com_backend import SplitCancelled
from .engine import Mapping, detect_tables, discover_targets, plan_sheet
from .models import SheetRule, SplitConfig
from .rules import default_rule_for_sheet, output_label


class MacExcelUnavailable(RuntimeError):
    pass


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
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        return app
    except Exception as exc:
        raise MacExcelUnavailable(
            "无法启动 Microsoft Excel for Mac。请确认已安装 Excel，并在系统设置→隐私与安全性→自动化中授权。"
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
        mapping = Mapping.empty()
        if config.mapping_sheet in names:
            mapping = _read_mapping(
                book.sheets[config.mapping_sheet], config.mapping_target_col, config.mapping_source_col
            )
        rule_by_name = {item.name: item for item in (rules or [])}
        diagnostics, discovered, seen = {}, [], set(mapping.targets)
        for name in names:
            if name == config.mapping_sheet:
                diagnostics[name] = {"tables": 0, "note": "映射表，默认原样保留"}
                continue
            rule = rule_by_name.get(name, default_rule_for_sheet(name))
            first_row, first_col, _, _, values = _read_sheet(book.sheets[name])
            tables = detect_tables(values, rule, first_row=first_row, first_col=first_col)
            if rule.mode == "split" and not mapping.targets:
                for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                    if target not in seen:
                        seen.add(target)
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
                        "primary_col": item.primary_col,
                        "secondary_col": item.secondary_col,
                    }
                    for item in tables
                ],
                "note": "" if tables else "未自动识别到拆分表头",
            }
        targets = mapping.targets + discovered
        return {
            "office": "Microsoft Excel for Mac",
            "sheets": names,
            "targets": targets,
            "regions": targets,
            "mapping": {key: sorted(mapping.target_to_sources.get(key, set())) for key in mapping.targets},
            "mapping_sheet_found": config.mapping_sheet in names,
            "diagnostics": diagnostics,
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
        if config.mapping_sheet in names:
            mapping = _read_mapping(
                source_book.sheets[config.mapping_sheet], config.mapping_target_col, config.mapping_source_col
            )
        rule_by_name = {item.name: item for item in rules}
        targets, seen = list(mapping.targets), set(mapping.targets)
        if not mapping.targets:
            for name in names:
                rule = rule_by_name.get(name, default_rule_for_sheet(name))
                if rule.mode != "split" or name == config.mapping_sheet:
                    continue
                first_row, first_col, _, _, values = _read_sheet(source_book.sheets[name])
                tables = detect_tables(values, rule, first_row=first_row, first_col=first_col)
                for target in discover_targets(values, tables, first_row=first_row, first_col=first_col):
                    if target not in seen:
                        seen.add(target)
                        targets.append(target)
        source_book.close()
        source_book = None
        if not targets:
            raise ValueError("没有发现可拆分的目标值。请检查映射表、表头或手动规则。")

        for index, target in enumerate(targets, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise SplitCancelled("用户已取消拆分任务。")
            sources = mapping.target_to_sources.get(target, set())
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
                        logs.append([target, "、".join(sorted(sources)), name, "不保留", 0, 0, 0, ""])
                        continue
                    if rule.mode == "keep":
                        logs.append([target, "、".join(sorted(sources)), name, "保留", 0, "原样", 0, ""])
                        continue
                    sheet = book.sheets[name]
                    first_row, first_col, _, _, values = _read_sheet(sheet)
                    tables = detect_tables(values, rule, first_row=first_row, first_col=first_col)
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
                    logs.append([target, "、".join(sorted(sources)), name, "拆分", len(tables),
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
        headers = ["目标", "映射来源", "Sheet", "模式", "表格数", "保留数据行", "移除数据行", "备注"]
        sheet.range("A1").value = [headers] + logs
        sheet.range("A1:H1").font.bold = True
        sheet.autofit("c")
        book.save(str(path))
    finally:
        book.close()
