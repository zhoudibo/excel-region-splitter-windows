import unittest
from pathlib import Path

from region_split.engine import Mapping, detect_tables, plan_sheet
from region_split.models import SheetRule
from region_split.ooxml_reader import read_workbook_values


FIXTURE = Path(__file__).parent / "fixtures" / "anonymous_multi_sheet.xlsx"


class AnonymousWorkbookIntegrationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sheets = read_workbook_values(FIXTURE)
        cls.mapping = Mapping.from_rows(cls.sheets["对应关系"])

    def test_fixture_has_expected_sheet_structure(self):
        self.assertEqual(
            list(self.sheets),
            ["对应关系", "多行表头销售", "单Sheet多表", "单区域数据", "汇总说明"],
        )
        self.assertEqual(self.mapping.targets, ["华北一区", "华北二区", "华东一区"])

    def test_overlap_manager_row_is_kept_in_both_outputs(self):
        matrix = self.sheets["多行表头销售"]
        rule = SheetRule("多行表头销售")
        tables = detect_tables(matrix, rule)
        north_one = plan_sheet("多行表头销售", matrix, tables, "华北一区", self.mapping, rule)
        north_two = plan_sheet("多行表头销售", matrix, tables, "华北二区", self.mapping, rule)
        self.assertIn(7, north_one.kept_rows)
        self.assertIn(7, north_two.kept_rows)
        self.assertEqual(north_one.removed_rows, {5, 6})
        self.assertEqual(north_two.removed_rows, {4, 6, 8})

    def test_every_vertical_table_is_filtered(self):
        matrix = self.sheets["单Sheet多表"]
        rule = SheetRule("单Sheet多表")
        tables = detect_tables(matrix, rule)
        plan = plan_sheet("单Sheet多表", matrix, tables, "华北一区", self.mapping, rule)
        self.assertEqual([table.header_row for table in tables], [3, 10])
        self.assertEqual(plan.kept_rows, {4, 11})
        self.assertEqual(plan.removed_rows, {5, 6, 12, 13})

    def test_single_target_sheet_can_be_deleted_for_other_targets(self):
        matrix = self.sheets["单区域数据"]
        rule = SheetRule("单区域数据", empty_policy="delete")
        tables = detect_tables(matrix, rule)
        own_plan = plan_sheet("单区域数据", matrix, tables, "华北一区", self.mapping, rule)
        other_plan = plan_sheet("单区域数据", matrix, tables, "华东一区", self.mapping, rule)
        self.assertEqual(own_plan.kept_rows, {2, 3})
        self.assertEqual(other_plan.kept_count, 0)
        self.assertEqual(other_plan.removed_rows, {2, 3})


if __name__ == "__main__":
    unittest.main()
