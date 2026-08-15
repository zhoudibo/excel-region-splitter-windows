from __future__ import annotations

from .engine import Mapping, detect_tables, plan_sheet
from .models import SheetRule


def run_self_test() -> None:
    mapping = Mapping.from_rows([
        ["目标", "来源"],
        ["华北一区", "经理甲"],
        ["华北二区", "经理乙"],
    ])
    matrix = [
        ["地区", "负责人", "数值"],
        ["华北一区", "经理甲", 10],
        ["华北二区", "经理乙", 20],
        [None, "经理甲/经理乙", 30],
    ]
    rule = SheetRule("自检")
    tables = detect_tables(matrix, rule)
    plan = plan_sheet("自检", matrix, tables, "华北一区", mapping, rule)
    if len(tables) != 1 or plan.kept_rows != {2, 4} or plan.removed_rows != {3}:
        raise RuntimeError("内置拆分规则自检失败")
