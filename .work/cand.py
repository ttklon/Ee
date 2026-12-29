# -*- coding: utf-8 -*-
"""Показывает лучшие предложения-кандидаты по вопросу (для ручного отбора)."""
import sys
sys.path.insert(0, '.work')
import build_tsp6 as B6
import build_tsp5 as B5

n = int(sys.argv[1])
limit = int(sys.argv[2]) if len(sys.argv) > 2 else 14

anch = B6.anchors_of(n)
top = B6.topic_of(n)
rows = []
for prio, name, pn, i, low, t in B6._sentences():
    ah = sum(1 for a in anch if B6.hit_anchor(low, a))
    if not ah:
        continue
    th = sum(1 for w in top if w in low)
    if not th:
        continue
    rows.append((3 * ah + 3 * th - 0.4 * prio, name, t))
rows.sort(key=lambda x: -x[0])
seen = []
for score, name, t in rows:
    k = B5.ngram_key(t)
    if any(B5.similar(k, u) > 0.7 for u in seen):
        continue
    seen.append(k)
    print('%.1f [%s] %s' % (score, name[:28], t[:260]))
    if len(seen) >= limit:
        break
