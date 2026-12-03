# -*- coding: utf-8 -*-
"""Wrapper tương thích ngược: Chạy nạp dữ liệu trong scripts/data_tools/"""
import os
import sys
import subprocess

if __name__ == "__main__":
    target = os.path.join(os.path.dirname(__file__), "data_tools", "import_mau_nhap_lieu.py")
    sys.exit(subprocess.run([sys.executable, "-X", "utf8", target] + sys.argv[1:]).returncode)
