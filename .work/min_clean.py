# -*- coding: utf-8 -*-
"""Минимальная вычитка готового docx: дубли, артефакты, сиротские пункты."""
import re, sys
from docx import Document

RUB = ('Понятие и определение', 'Назначение и задачи', 'Виды и классификация',
       'Порядок и этапы действий', 'Особенности и требования',
       'Дополнительно по источникам', 'Дополнительно по теме')


# абзацы, не относящиеся к своему вопросу (проверены глазами)
OFF_TOPIC = {
    2: ['Звуковые проявления'],
    13: ['ПОГЛОЩЕННАЯ ДОЗА'],
    28: ['Принцип развивающего', 'вырабатывание самостоятельности'],
    29: ['По левой и правой стороне ножа'],
    38: ['Публичное оскорбление сотрудника полиции'],
    43: ['Чтению топографических карт, планов', 'Разработка плана начинается'],
    46: ['Детям дошкольного возраста необходимо пришить'],
    51: ['Ведение профилактической работы с различными группами'],
}


def main(path):
    doc = Document(path)
    removed = 0
    seen = set()
    keep_next = False
    protected = set()
    for par in list(doc.paragraphs):
        t = (par.text or '').strip()
        if t in RUB:
            keep_next = (t == 'Понятие и определение')
            continue
        if keep_next:          # выноска-определение не дедуплицируется
            keep_next = False
            protected.add(t[:60])
            k0 = re.sub(r'\W+', '', t.lower())[:100]
            seen.add(k0)
            seen.add(t[:60].lower())
            continue
        if len(t.split()) < 8:
            continue
        if re.search(r'(:|—|–)\s*;', t) or '=' in t or '\u2192' in t:
            par._element.getparent().remove(par._element); removed += 1; continue
        k = re.sub(r'\W+', '', t.lower())[:100]
        pre = t[:60].lower()
        if k in seen or pre in seen:
            par._element.getparent().remove(par._element); removed += 1; continue
        seen.add(k)
        seen.add(pre)
    # почти одинаковые абзацы (совпадает начало)
    ps = [x for x in doc.paragraphs if len((x.text or '').split()) >= 8]
    heads = {}
    for x in ps:
        t = (x.text or '').strip()
        if t[:60] in protected:
            heads.setdefault(re.sub(r'\W+', '', t.lower())[:45], x)
            continue
        h = re.sub(r'\W+', '', t.lower())[:45]
        if h in heads and len(t.split()) < len(heads[h].text.split()):
            x._element.getparent().remove(x._element)
            removed += 1
        else:
            heads.setdefault(h, x)

    # известные вставки не по теме
    cur = 0
    for par in list(doc.paragraphs):
        t = (par.text or '').strip().lstrip('▪ ').strip()
        m = re.match(r'^Вопрос\s+(\d+)\.', (par.text or '').strip())
        if m:
            cur = int(m.group(1))
            continue
        if cur in OFF_TOPIC and any(p in t for p in OFF_TOPIC[cur]):
            par._element.getparent().remove(par._element)
            removed += 1

    # сиротские пункты
    ps = list(doc.paragraphs)
    for i in range(len(ps) - 2):
        if (ps[i].text or '').strip() in RUB:
            nxt = (ps[i + 1].text or '').strip()
            aft = (ps[i + 2].text or '').strip()
            if nxt.startswith('▪') and len(nxt.split()) < 6 and (
                    aft in RUB or aft.startswith('НПА:') or
                    re.match(r'^Вопрос\s+\d+\.', aft)):
                ps[i + 1]._element.getparent().remove(ps[i + 1]._element); removed += 1
    # пустые рубрики
    ps = list(doc.paragraphs)
    for i, par in enumerate(ps):
        if (par.text or '').strip() in RUB:
            nxt = (ps[i + 1].text or '').strip() if i + 1 < len(ps) else ''
            if not nxt or nxt in RUB or re.match(r'^(Вопрос\s+\d+\.|НПА:|Нормативные)', nxt):
                par._element.getparent().remove(par._element); removed += 1
    doc.save(path)
    words = sum(len(p.text.split()) for p in Document(path).paragraphs)
    print('удалено абзацев:', removed, '| слов:', words,
          '| часов:', round(words / 115 / 60, 2))


if __name__ == '__main__':
    main(sys.argv[1] if len(sys.argv) > 1 else 'ТСП. Ответы на 52 вопроса — по источникам.docx')
