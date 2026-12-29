# -*- coding: utf-8 -*-
"""Ещё чистка мусора, приоритет определения в лиде, точечные запреты."""
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

s = s.replace("""            if re.search(r'§|Упражнение|На занятии|пособия является|методической помощью|'
                         r'учебного занятия|данного пособия', t):
                continue""",
"""            if re.search(r'§|Упражнение|На занятии|пособия является|методической помощью|'
                         r'учебного занятия|данного пособия|пособии представлен|'
                         r'учебно-методическом|=|\u00b1', t):
                continue""", 1)

# лид-определение: «Термин — это ...» выводим первым
s = s.replace("""    out = []
    for b in blocks:""",
"""    def _is_def(x):
        return bool(re.search(r'^[^.]{4,90}\\s[—–:-]\\s', x)) and not x.startswith(('1)', '2)', '3)'))

    defs = [x for x in blocks if _is_def(x)]
    if defs:
        lead = defs[0]
        blocks = [lead] + [x for x in blocks if x is not lead]
    out = []
    for b in blocks:""", 1)

io.open(P, 'w', encoding='utf-8').write(s)

A = '/home/user/Ee/.work/tsp_q_anchors.py'
a = io.open(A, encoding='utf-8').read()
a = a.replace("""    34: ['контекстный'],
}""",
"""    34: ['контекстный'],
    1:  ['ластовкин'],
    13: ['индивидуальные'],
    15: ['индивидуальные', 'контекстный'],
    19: ['тактика_действий', 'контекстный'],
    21: ['ластовкин'],
    27: ['контекстный'],
    28: ['действия сотрудников при наступлен'],
}""", 1)
io.open(A, 'w', encoding='utf-8').write(a)
print('ok')
