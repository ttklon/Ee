# -*- coding: utf-8 -*-
"""Двухпроходный отбор: сначала предложения с попаданием в тему вопроса,
затем (если не хватает объёма) — только по якорям."""
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

# 1. более аккуратные основы темы
s = s.replace("        stem = w[:max(5, len(w) - 2)]", "        stem = w[:6]", 1)

# 2. двухпроходный отбор
old = """    cand.sort(key=lambda x: (-x[0], x[1], x[2], x[3]))
    picked, total, keys = [], 0, []"""
new = """    cand.sort(key=lambda x: (-x[0], x[1], x[2], x[3]))
    if top:
        strong = [c for c in cand if any(w in c[4] for w in top)]
        weak = [c for c in cand if c not in strong]
        if sum(len(c[5].split()) for c in strong) >= budget * 0.7:
            cand = strong + weak[:0]
        else:
            cand = strong + weak
    picked, total, keys = [], 0, []"""
assert old in s
s = s.replace(old, new, 1)

# 3. мусор из заданий и подрисуночных подписей
s = s.replace("""            if re.search(r'Вопрос\\u00a0?№|Назовите|ответьте|В теоретической части|'
                         r'Учебные вопросы|Контрольные вопросы', t):
                continue""",
"""            if re.search(r'Вопрос\\u00a0?№|Назовите|ответьте|В теоретической части|'
                         r'Учебные вопросы|Контрольные вопросы|Задание\\s*№|Приложение\\s*№|'
                         r'\\bРис\\.|Примечание|[а-яё]\\s+Рис\\b', t):
                continue
            if re.match(r'^[бвгдежз]\\)', t) or re.search(r'\\bвариант\\s*№', t):
                continue""", 1)

io.open(P, 'w', encoding='utf-8').write(s)
print('ok')
