import unittest

from region_split.selftest import run_self_test


class PackagedSelfTest(unittest.TestCase):
    def test_built_in_self_test(self):
        run_self_test()


if __name__ == "__main__":
    unittest.main()
