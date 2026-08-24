from __future__ import annotations

from .engine import Mapping, detect_split_tables, discover_targets, plan_sheet
from .models import SheetRule


def run_self_test() -> None:
    matrix = [
        ["地区", "数值"],
        ["华北一区", "经理甲", 10],
        ["华北二区", "经理乙", 20],
        ["华北一区/华南一区", 30],
    ]
    rule = SheetRule("自检", split_column=1)
    tables = detect_split_tables(matrix, rule)
    targets = discover_targets(matrix, tables)
    plan = plan_sheet("自检", matrix, tables, "华北一区", Mapping.empty(), rule)
    if len(tables) != 1 or targets != ["华北一区", "华北二区", "华南一区"] \
            or plan.kept_rows != {2, 4} or plan.removed_rows != {3}:
        raise RuntimeError("内置拆分规则自检失败")
