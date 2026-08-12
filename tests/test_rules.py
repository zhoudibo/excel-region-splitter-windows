import unittest

from region_split.rules import Mapping, cell_matches_target, header_alias_rank, safe_filename, tokenize


class RuleTests(unittest.TestCase):
    def setUp(self):
        self.mapping = Mapping.from_rows([
            ("地区", "地区经理"),
            ("华北一区", "经理甲"),
            ("华北二区", "经理乙"),
            ("华东一区", "经理丙"),
        ])

    def test_multi_manager_duplicates_row(self):
        self.assertTrue(cell_matches_target("", "经理甲/经理乙", "华北一区", self.mapping))
        self.assertTrue(cell_matches_target("", "经理甲/经理乙", "华北二区", self.mapping))
        self.assertFalse(cell_matches_target("", "经理甲/经理乙", "华东一区", self.mapping))

    def test_region_match(self):
        self.assertTrue(cell_matches_target("华北一区", "", "华北一区", self.mapping))
        self.assertFalse(cell_matches_target("华北一区", "", "华北二区", self.mapping))

    def test_structural_row_is_none(self):
        self.assertIsNone(cell_matches_target("合计", "", "石家庄", self.mapping))
        self.assertIsNone(cell_matches_target("", "", "石家庄", self.mapping))

    def test_tokens_and_filename(self):
        self.assertEqual(tokenize("经理甲/ 经理乙、经理丙"), {"经理甲", "经理乙", "经理丙"})
        self.assertEqual(safe_filename('华北一区:经理/甲?'), "华北一区_经理_甲_")

    def test_header_priority(self):
        aliases = ("地区", "区域", "大区", "所属地区")
        hits = [(header_alias_rank("大区", aliases), 3), (header_alias_rank("地区", aliases), 4)]
        self.assertEqual(min(hits)[1], 4)
        self.assertIsNone(header_alias_rank("华北一区地区", aliases))


if __name__ == "__main__":
    unittest.main()
