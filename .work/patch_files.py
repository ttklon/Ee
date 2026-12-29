# -*- coding: utf-8 -*-
"""Выбор источников по плотности якорей (вместо ручных подсказок по файлам)."""
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

old = """    hints = FILE_HINTS.get(num, []) if hints_on else []
    cand = []
    for prio, name, n, i, low, t in _sentences():
        if hints:
            ln = name.lower().replace('ё', 'е')
            if not any(h in ln for h in hints):
                continue
"""
new = """    sents = _sentences()
    by_file = {}
    for rec in sents:
        low = rec[4]
        h = sum(1 for a in anch if hit_anchor(low, a))
        if h:
            by_file[rec[1]] = by_file.get(rec[1], 0) + h
    ranked = sorted(by_file.items(), key=lambda kv: -kv[1])
    keep, acc, total_hits = set(), 0, sum(by_file.values())
    for fname, h in ranked:
        keep.add(fname)
        acc += h
        if acc >= total_hits * 0.85 or len(keep) >= 4:
            break
    cand = []
    for prio, name, n, i, low, t in sents:
        if name not in keep:
            continue
"""
assert old in s
s = s.replace(old, new, 1)
io.open(P, 'w', encoding='utf-8').write(s)
print('ok')
