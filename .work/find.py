# -*- coding: utf-8 -*-
"""Печатает длинные предложения источников, содержащие заданные фразы.
Использование: python3 .work/find.py "фраза1" "фраза2" ... [--min 20] [--files префикс1,префикс2]
"""
import sys
import re

sys.path.insert(0, '.work')
import build_tsp6 as B6

args = [a for a in sys.argv[1:] if not a.startswith('--')]
opts = {}
for a in sys.argv[1:]:
    if a.startswith('--') and '=' in a:
        k, v = a.split('=', 1)
        opts[k] = v
minw = int(opts.get('--min', '18'))
pref = [x for x in opts.get('--files', '').split(',') if x]

rx = re.compile('|'.join(args), re.I) if args else None
seen = []
for prio, name, pn, i, low, t in B6._sentences():
    if rx and not rx.search(t):
        continue
    if len(t.split()) < minw:
        continue
    if pref and not any(p.lower() in name.lower() for p in pref):
        continue
    key = t[:45]
    if any(k[:45] == key for k in seen):
        continue
    seen.append(key)
    print('[' + name[:30] + '] ' + t)
