# -*- coding: utf-8 -*-
"""Сначала — материал строго по теме вопроса, «фоновый» — только в конце."""
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

s = s.replace("""        if sum(len(c[4].split()) for c in strong) >= budget * 0.7:
            cand = strong + weak[:0]
        else:
            cand = strong + weak""",
"""        strong_words = sum(len(c[4].split()) for c in strong)
        if strong_words >= budget * 0.5:
            cand = [(c[0] + 100, c[1], c[2], c[3], c[4]) for c in strong]
        else:
            cand = ([(c[0] + 100, c[1], c[2], c[3], c[4]) for c in strong]
                    + [c for c in weak])""", 1)

# порядок вывода: сильные (score>100) сначала, внутри — по источнику
s = s.replace("""    picked.sort(key=lambda x: (x[0], x[1], x[2]))""",
"""    picked.sort(key=lambda x: (x[0] < 100, x[1], x[2]))""", 1)

io.open(P, 'w', encoding='utf-8').write(s)
print('ok')
