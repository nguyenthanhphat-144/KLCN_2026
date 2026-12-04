# -*- coding: utf-8 -*-
"""Wrapper tương thích ngược: Sinh báo cáo Word trong scripts/report_builders/"""
import os
import sys
import subprocess

if __name__ == "__main__":
    target = os.path.join(os.path.dirname(__file__), "report_builders", "generate_bao_cao_khoa_luan.py")
    sys.exit(subprocess.run([sys.executable, "-X", "utf8", target] + sys.argv[1:]).returncode)
