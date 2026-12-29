# -*- coding: utf-8 -*-
"""Диагностика: что реально попало в ответ по каждому вопросу."""
import sys
sys.path.insert(0, '.work')
import re
from docx import Document
import build_tsp6 as B6

DOC = 'ТСП. Ответы на 52 вопроса — по источникам.docx'
lo, hi = int(sys.argv[1]), int(sys.argv[2])

ps = [p.text for p in Document(DOC).paragraphs]
sents = B6._sentences()

for n in range(lo, hi + 1):
    j = [k for k, t in enumerate(ps) if t.startswith('Вопрос %d.' % n)]
    if not j:
        print('[%d] НЕТ СЕКЦИИ' % n)
        continue
    j = j[0]
    k, out, w = j + 1, [], 0
    while k < len(ps) and not (k > j and ps[k].startswith('Вопрос ')):
        w += len(ps[k].split())
        if ps[k].strip() and ps[k] not in ('КРАТКО', 'ОСНОВНЫЕ ПОЛОЖЕНИЯ', 'ПОРЯДОК ДЕЙСТВИЙ',
                                           'НА ЧТО ОБРАТИТЬ ВНИМАНИЕ') and len(out) < 3:
            out.append(ps[k])
        k += 1
    anch = B6.anchors_of(n)
    byf = {}
    for prio, name, pn, i, low, t in sents:
        h = sum(1 for a in anch if B6.hit_anchor(low, a))
        if h:
            byf[name] = byf.get(name, 0) + h
    files = ', '.join('%s(%d)' % (f[:34], v) for f, v in sorted(byf.items(), key=lambda x: -x[1])[:3])
    print('=' * 100)
    print('[%d] %s — %d слов\n   файлы: %s' % (n, ps[j][:70], w, files))
    for x in out:
        print('   •', x[:190])
