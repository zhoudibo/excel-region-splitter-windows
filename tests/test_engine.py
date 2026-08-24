import tempfile
import unittest
from pathlib import Path

from region_split.config import load_config, save_config
from region_split.engine import (
    Mapping, analyze_split_sheet, build_workbook_preflight, detect_split_tables,
    detect_tables, discover_targets, match_row, normalize, plan_sheet,
)
from region_split.models import ManualTableRule, MatchState, SheetRule, SplitConfig


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.mapping = Mapping.from_rows([
            ("目标", "来源"),
            ("华北一区", "经理甲"),
            ("华北二区", "经理乙"),
            ("华东一区", "经理丙"),
        ])

    def test_detects_multiple_vertical_tables(self):
        matrix = [
            ["月报"],
            ["地区", "经理", "金额"],
            ["华北一区", "经理甲", 10],
            ["华北二区", "经理乙", 20],
            ["说明"],
            ["区域", "负责人", "数量"],
            ["华东一区", "经理丙", 3],
        ]
        rule = SheetRule(name="月报", blank_run_limit=0)
        tables = detect_tables(matrix, rule)
        self.assertEqual([item.header_row for item in tables], [2, 6])
        self.assertEqual(tables[0].primary_col, 1)
        self.assertEqual(tables[1].secondary_col, 2)

    def test_manual_multiline_header(self):
        matrix = [["销售报告"], ["2026年度"], ["部门", "金额"], ["研发", 10]]
        rule = SheetRule(name="部门", manual_tables=[ManualTableRule(
            header_start_row=1,
            header_end_row=3,
            data_start_row=4,
            primary_col=1,
        )])
        table = detect_tables(matrix, rule)[0]
        self.assertEqual((table.header_start_row, table.header_end_row, table.first_data_row), (1, 3, 4))

    def test_auto_detects_headers_spanning_adjacent_rows(self):
        matrix = [
            ["销售报表", None, None],
            ["地区", None, "金额"],
            [None, "负责人", None],
            ["华北一区", "经理甲", 10],
        ]
        table = detect_tables(matrix, SheetRule("跨行表头"))[0]
        self.assertEqual((table.header_start_row, table.header_end_row, table.first_data_row), (2, 3, 4))
        self.assertEqual((table.primary_col, table.secondary_col), (1, 2))

    def test_shared_physical_row_is_not_deleted_when_any_table_matches(self):
        matrix = [
            ["地区", "值", None, "地区", "值"],
            ["华北一区", 1, None, "华北二区", 2],
        ]
        rule = SheetRule(name="横向", manual_tables=[
            ManualTableRule(1, 1, 2, first_col=1, last_col=2, primary_col=1),
            ManualTableRule(1, 1, 2, first_col=4, last_col=5, primary_col=4),
        ])
        tables = detect_tables(matrix, rule)
        plan = plan_sheet("横向", matrix, tables, "华北一区", self.mapping, rule)
        self.assertEqual(plan.kept_rows, {2})
        self.assertFalse(plan.removed_rows)
        self.assertTrue(plan.warnings)
        self.assertEqual([(item.row, item.first_col, item.last_col) for item in plan.clear_ranges], [(2, 4, 5)])

    def test_remove_rows_are_planned_bottom_up_by_adapter(self):
        matrix = [
            ["地区", "金额"],
            ["华北一区", 1],
            ["华北二区", 2],
            ["华东一区", 3],
        ]
        rule = SheetRule(name="明细")
        tables = detect_tables(matrix, rule)
        plan = plan_sheet("明细", matrix, tables, "华北一区", self.mapping, rule)
        self.assertEqual(sorted(plan.removed_rows, reverse=True), [4, 3])
        self.assertEqual(plan.kept_rows, {2})

    def test_unknown_policy(self):
        self.assertEqual(match_row("未映射区域", "", "华北一区", self.mapping), MatchState.STRUCTURAL)
        self.assertEqual(
            match_row("未映射区域", "", "华北一区", self.mapping, unknown_policy="remove"),
            MatchState.NOT_MATCH,
        )

    def test_discovers_targets_without_mapping_sheet(self):
        matrix = [["部门"], ["研发"], ["销售"], ["研发"]]
        rule = SheetRule(name="部门", primary_headers=("部门",), secondary_headers=())
        tables = detect_tables(matrix, rule)
        self.assertEqual(discover_targets(matrix, tables), ["研发", "销售"])

    def test_direct_split_without_mapping_removes_other_targets(self):
        matrix = [
            ["地区", "金额"],
            ["研发", 10],
            ["销售", 20],
        ]
        rule = SheetRule("直接分类", detection="primary")
        tables = detect_tables(matrix, rule)
        plan = plan_sheet("直接分类", matrix, tables, "研发", Mapping.empty(), rule)
        self.assertEqual(plan.kept_rows, {2})
        self.assertEqual(plan.removed_rows, {3})

    def test_secondary_only_split_without_mapping(self):
        matrix = [["负责人", "金额"], ["经理甲", 10], ["经理乙", 20]]
        rule = SheetRule("负责人", detection="secondary", primary_headers=())
        tables = detect_tables(matrix, rule)
        self.assertEqual(discover_targets(matrix, tables), ["经理甲", "经理乙"])
        plan = plan_sheet("负责人", matrix, tables, "经理甲", Mapping.empty(), rule)
        self.assertEqual(plan.kept_rows, {2})
        self.assertEqual(plan.removed_rows, {3})

    def test_mapping_header_row_is_not_a_target(self):
        mapping = Mapping.from_rows([
            ["目标区域", "负责人"],
            ["华北一区", "经理甲/经理乙"],
        ])
        self.assertEqual(mapping.targets, ["华北一区"])
        self.assertEqual(mapping.source_to_targets["经理甲"], {"华北一区"})

    def test_config_round_trip(self):
        config = SplitConfig(sheets=[SheetRule(
            name="部门数据",
            split_column=2,
            manual_tables=[ManualTableRule(1, 2, 3, primary_col=2)],
        )])
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "rule.json"
            save_config(config, path)
            loaded = load_config(path)
        self.assertEqual(loaded.schema_version, 3)
        self.assertEqual(loaded.sheets[0].split_column, 2)
        self.assertEqual(loaded.sheets[0].manual_tables[0].header_end_row, 2)

    def test_single_column_auto_detects_multiple_vertical_tables(self):
        matrix = [
            ["月度报表", None, None],
            ["地区", "产品", "数量"],
            ["华北", "甲", 1],
            ["华东", "乙", 2],
            [None, None, None],
            ["第二张表", None, None],
            [None, None, None],
            ["地区", "产品", "金额"],
            ["华北/华南", "丙", 30],
            ["华东", "丁", 40],
        ]
        rule = SheetRule("多表", split_column=1)
        tables = detect_split_tables(matrix, rule)
        self.assertEqual([item.header_end_row for item in tables], [2, 8])
        self.assertTrue(all(item.primary_col == 1 and item.secondary_col is None for item in tables))
        self.assertEqual(discover_targets(matrix, tables), ["华北", "华东", "华南"])
        north = plan_sheet("多表", matrix, tables, "华北", Mapping.empty(), rule)
        south = plan_sheet("多表", matrix, tables, "华南", Mapping.empty(), rule)
        self.assertEqual(north.kept_rows, {3, 9})
        self.assertEqual(south.kept_rows, {9})

    def test_single_column_manual_multiline_headers_use_same_column(self):
        matrix = [["标题", None], ["2026", None], ["门店", "金额"], ["一店", 1], ["二店", 2]]
        rule = SheetRule(
            "门店",
            split_column=1,
            manual_tables=[ManualTableRule(1, 3, 4)],
        )
        table = detect_split_tables(matrix, rule)[0]
        self.assertEqual((table.header_start_row, table.header_end_row, table.primary_col), (1, 3, 1))
        self.assertEqual(discover_targets(matrix, [table]), ["一店", "二店"])

    def test_safe_tolerance_fullwidth_spaces_case_and_numeric_text(self):
        self.assertEqual(normalize(" Ａ  B "), "AB")
        self.assertEqual(match_row("North", None, "north", Mapping.empty()), MatchState.MATCH)
        self.assertEqual(match_row(123.0, None, "123", Mapping.empty()), MatchState.MATCH)

    def test_preflight_reports_blank_values_and_cross_sheet_coverage(self):
        matrix_a = [["地区", "金额"], ["华北", 1], [None, "说明"], ["华南", 2]]
        matrix_b = [["地区", "金额"], ["华北", 3], ["华东", 4]]
        rule_a = SheetRule("A表", split_column=1)
        rule_b = SheetRule("B表", split_column=1)
        analysis_a = analyze_split_sheet(matrix_a, detect_split_tables(matrix_a, rule_a), rule_a)
        analysis_b = analyze_split_sheet(matrix_b, detect_split_tables(matrix_b, rule_b), rule_b)
        analysis_a["split"] = analysis_b["split"] = True
        report = build_workbook_preflight({"A表": analysis_a, "B表": analysis_b})
        self.assertFalse(report["errors"])
        self.assertTrue(any("拆分列为空" in item for item in report["warnings"]))
        self.assertTrue(any("不能覆盖全部" in item for item in report["warnings"]))

    def test_preflight_rejects_column_outside_used_range(self):
        matrix = [["地区", "金额"], ["华北", 1]]
        rule = SheetRule("错误列", split_column=5)
        analysis = analyze_split_sheet(matrix, detect_split_tables(matrix, rule), rule)
        self.assertTrue(any("超出已用范围" in item for item in analysis["errors"]))

    def test_single_column_only_table_is_supported(self):
        matrix = [["门店"], ["一店"], ["二店"]]
        rule = SheetRule("单列表", split_column=1)
        tables = detect_split_tables(matrix, rule)
        self.assertEqual(len(tables), 1)
        self.assertEqual(discover_targets(matrix, tables), ["一店", "二店"])


if __name__ == "__main__":
    unittest.main()
