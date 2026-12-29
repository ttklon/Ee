# -*- coding: utf-8 -*-
"""Ищет предложения источников по фразе-образцу и печатает их."""
import sys
import re
sys.path.insert(0, '.work')
import build_tsp6 as B6

pat = sys.argv[1]
limit = int(sys.argv[2]) if len(sys.argv) > 2 else 8
rx = re.compile(pat, re.I)
seen = []
for prio, name, pn, i, low, t in B6._sentences():
    if not rx.search(t):
        continue
    key = t[:60]
    if key in seen:
        continue
    seen.append(key)
    print('[%s] %s' % (name[:26], t[:300]))
    if len(seen) >= limit:
        break
