# -*- coding: utf-8 -*-
import os
import sys

sys.stdout.reconfigure(encoding='utf-8')

terms = ['Rừng cô lập', 'Tự mã hóa', 'rừng cô lập', 'tự mã hóa']
for root, dirs, files in os.walk('.'):
    if '.git' in root or '__pycache__' in root or 'brain' in root:
        continue
    for f in files:
        if f.endswith(('.py', '.html', '.json', '.md')):
            p = os.path.join(root, f)
            try:
                with open(p, 'r', encoding='utf-8') as fh:
                    for idx, line in enumerate(fh):
                        for t in terms:
                            if t.lower() in line.lower():
                                print(f"{p}:{idx+1}: {line.strip()[:120]}")
                                break
            except Exception:
                pass
