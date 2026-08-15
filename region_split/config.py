from __future__ import annotations

import json
from dataclasses import fields
from pathlib import Path

from .models import ManualTableRule, SheetRule, SplitConfig


def save_config(config: SplitConfig, path: str | Path) -> Path:
    destination = Path(path)
    destination.write_text(json.dumps(config.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    return destination


def _sheet_rule(data: dict) -> SheetRule:
    manual = [ManualTableRule(**item) for item in data.pop("manual_tables", [])]
    allowed = {item.name for item in fields(SheetRule)}
    clean = {key: value for key, value in data.items() if key in allowed}
    for key in ("primary_headers", "secondary_headers"):
        if key in clean:
            clean[key] = tuple(clean[key])
    return SheetRule(**clean, manual_tables=manual)


def load_config(path: str | Path) -> SplitConfig:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    schema_version = int(data.get("schema_version", 0))
    if schema_version not in {2, 3}:
        raise ValueError("不支持的配置模板版本。")
    sheets = [_sheet_rule(dict(item)) for item in data.get("sheets", [])]
    # V2 templates remain readable.  When an old manual rule contains a
    # primary/secondary column, migrate the first available column to the new
    # sheet-level single split column.
    if schema_version == 2:
        for sheet in sheets:
            if sheet.split_column is None:
                for table in sheet.manual_tables:
                    sheet.split_column = table.primary_col or table.secondary_col
                    if sheet.split_column is not None:
                        break
    return SplitConfig(
        schema_version=3,
        mapping_sheet=data.get("mapping_sheet", "对应关系"),
        mapping_target_col=int(data.get("mapping_target_col", 1)),
        mapping_source_col=int(data.get("mapping_source_col", 2)),
        output_name_template=data.get("output_name_template", "{value}"),
        sheets=sheets,
    )
