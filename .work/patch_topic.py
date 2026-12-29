# -*- coding: utf-8 -*-
import io

P = '/home/user/Ee/.work/build_tsp6.py'
s = io.open(P, encoding='utf-8').read()

GEN = ('назначение порядок определение понятие виды вид работа работы содержание '
       'содержания задачи основные общие особенности характеристика сущность черты '
       'этапы этап правила меры средства способы способ система режим основа основы '
       'требования практические задания действия действие применение применения '
       'использование проведение проведения подготовка организация организации место '
       'роль значение перечень классификация состав структура элементы общая общий '
       'специальная специальной тактика тактики тактическая тактические войсковой '
       'боевой боевые боя')

lines = [
    '',
    "GEN_Q = set('''" + GEN + "'''.split())",
    '',
    '',
    'def topic_of(num):',
    '    q = B3.QUESTIONS[num].lower().replace(chr(0x451), chr(0x435))',
    '    out = []',
    r"    for w in re.findall(r'[а-яеa-z0-9\-]{5,}', q):",
    '        if w in GEN_Q or w in STOP:',
    '            continue',
    '        stem = w[:max(5, len(w) - 2)]',
    '        if stem not in out:',
    '            out.append(stem)',
    '    return out',
    '',
]
block = '\n'.join(lines)

s = s.replace('USED_KEYS = []\n_SENTS = None', block + 'USED_KEYS = []\n_SENTS = None', 1)
s = s.replace("""        ah = sum(1 for a in anch if a in low)
        if not ah:
            continue
        sj = sum(1 for w in subj if w in low)
        score = 3 * ah + 2 * sj - 0.4 * prio""",
"""        ah = sum(1 for a in anch if a in low)
        if not ah:
            continue
        th = sum(1 for w in top if w in low)
        if top and not th:
            continue
        sj = sum(1 for w in subj if w in low)
        score = 3 * ah + 3 * th + sj - 0.4 * prio""", 1)
s = s.replace("""    anch = anchors_of(num)
    subj = subject_of(num) or set(anch)
    hints""", """    anch = anchors_of(num)
    subj = subject_of(num) or set(anch)
    top = topic_of(num)
    hints""", 1)

io.open(P, 'w', encoding='utf-8').write(s)
print('patched', 'topic_of' in s)
