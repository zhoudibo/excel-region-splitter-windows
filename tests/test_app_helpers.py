import unittest

from region_split.parsing import column_number, header_rows, manual_parts
from region_split.rules import output_label


class AppHelperTests(unittest.TestCase):
    def test_column_letters_and_manual_placeholder(self):
        self.assertEqual(column_number("AA"), 27)
        self.assertEqual(column_number("4"), 4)
        self.assertIsNone(column_number("-"))

    def test_multiple_manual_table_syntax(self):
        self.assertEqual(manual_parts("1-3; 10；20-22"), ["1-3", "10", "20-22"])
        self.assertEqual(header_rows("1-3"), (1, 3))

    def test_output_template(self):
        self.assertEqual(output_label("报表_{target}_{sources}", "华北", {"经理乙", "经理甲"}),
                         "报表_华北_经理乙、经理甲")
        self.assertEqual(output_label("拆分_{value}", "华东", set()), "拆分_华东")


if __name__ == "__main__":
    unittest.main()
