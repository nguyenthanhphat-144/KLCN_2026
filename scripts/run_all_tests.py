# -*- coding: utf-8 -*-
"""Wrapper tương thích ngược: Chạy toàn bộ bộ kiểm thử trong scripts/tests/"""
import os
import sys
import subprocess

if __name__ == "__main__":
    target = os.path.join(os.path.dirname(__file__), "tests", "run_all_tests.py")
    sys.exit(subprocess.run([sys.executable, "-X", "utf8", target] + sys.argv[1:]).returncode)
