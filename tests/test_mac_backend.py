import unittest

from region_split.mac_backend import is_automation_permission_error


class MacBackendTests(unittest.TestCase):
    def test_detects_declined_apple_events_permission_from_cause_chain(self):
        cause = RuntimeError("The user has declined permission. (-1743)")
        wrapper = RuntimeError("Excel startup failed")
        wrapper.__cause__ = cause
        self.assertTrue(is_automation_permission_error(wrapper))

    def test_other_excel_errors_are_not_misclassified(self):
        self.assertFalse(is_automation_permission_error(RuntimeError("Workbook is password protected")))


if __name__ == "__main__":
    unittest.main()
