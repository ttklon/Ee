# -*- coding: utf-8 -*-
"""Чистка подписей/рубрик и выбор лида-определения."""
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

# 1. отбрасываем «безглагольные» подписи и служебные рубрики
s = s.replace("""            if len(re.findall(r'\\b[А-ЯЁ]\\b', t)) >= 3:
                continue""",
"""            if len(re.findall(r'\\b[А-ЯЁ]\\b', t)) >= 3:
                continue
            if not re.search(r'\\b\\w+(?:ется|ются|ать|ять|ить|еть|ет|ит|ют|ал|ил|ли|"
                             r'ует|ится|ается)\\b', t):
                continue""", 1)

# 2. убираем «РАЗДЕЛ IV» в начале абзаца
s = s.replace("""    t = re.sub(r'^\\s*\\d{1,3}\\s+(?=[А-ЯЁа-яё])', '', t)""",
"""    t = re.sub(r'^\\s*\\d{1,3}\\s+(?=[А-ЯЁа-яё])', '', t)
    t = re.sub(r'^\\s*(?:РАЗДЕЛ|ГЛАВА|ТЕМА)\\s+[IVXLC\\d]+[.:]?\\s*', '', t)""", 1)

io.open(P, 'w', encoding='utf-8').write(s)
print('ok')
