import sys

if __name__ == "__main__":
    if "--self-test" in sys.argv:
        from region_split.selftest import run_self_test

        run_self_test()
    else:
        from region_split.app import main

        main()
