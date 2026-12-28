# -*- coding: utf-8 -*-
"""Постраничный индекс загруженных PDF: поиск фрагментов под вопрос."""
import glob
import os
import re

import pymupdf

SRC = 'Источники/Тактико-специальная подготовка'
CACHE = '.work/pages'
BOILER = ('кафедра тактико', 'учебные вопросы', 'литература:', 'isbn', 'http', 'iprbookshop',
          'барнаульский юридический', 'дата обращения', 'консультантплюс', 'электронно-библиотечная')


def _pages_from_pdf(path):
    doc = pymupdf.open(path)
    out = []
    for i, page in enumerate(doc, 1):
        t = page.get_text('text')
        t = re.sub(r'-\n(?=[а-яё])', '', t, flags=re.I)
        t = re.sub(r'[ \t]+', ' ', t)
        t = ' '.join(line.strip() for line in t.split('\n') if line.strip())
        if len(t.split()) >= 25:
            out.append((i, t))
    doc.close()
    return out


def build():
    os.makedirs(CACHE, exist_ok=True)
    index = {}
    for path in sorted(glob.glob(os.path.join(SRC, '*.pdf'))):
        name = os.path.basename(path)
        cache = os.path.join(CACHE, re.sub(r'[^\w\-]+', '_', name)[:80] + '.txt')
        pages = None
        if os.path.exists(cache):
            pages = []
            for line in open(cache, encoding='utf-8'):
                if '\t' in line:
                    n, t = line.split('\t', 1)
                    pages.append((int(n), t.rstrip('\n')))
        else:
            try:
                pages = _pages_from_pdf(path)
            except Exception:
                pages = []
            with open(cache, 'w', encoding='utf-8') as fh:
                for n, t in pages:
                    fh.write(f'{n}\t{t}\n')
        index[name] = pages
    return index


def stem(w):
    return w[:6]


STOP = set('''также этого этом этой которые который которая которое будут может можно только через
между после перед когда более менее очень чтобы того своих своей всех всего всей ими ними
него неё ещё является являются необходимо следует данных данные данном этапа таким образом
по на из от до за под над при без для как или если но что это его ее их мы вы вы он она они'''.split())


def stems(text):
    return {stem(w) for w in re.findall(r'[а-яёa-z]{5,}', text.lower()) if w not in STOP}


SENT = re.compile(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z«"(])')


def passages(page_text, size=4):
    """Последовательные группы предложений со страницы."""
    sents = [s.strip() for s in SENT.split(page_text) if len(s.split()) >= 6]
    out = []
    i = 0
    while i < len(sents):
        buf, words = [], 0
        j = i
        while j < len(sents) and words < 110:
            buf.append(sents[j])
            words += len(sents[j].split())
            j += 1
        if 45 <= words <= 190:
            out.append(' '.join(buf))
        i = max(i + 1, j - 1) if words > 190 else j
    return out


class Source:
    def __init__(self):
        self.index = build()
        self.items = []           # (файл, страница, текст, стемы)
        for name, pages in self.index.items():
            low = name.lower()
            if any(b in low for b in BOILER):
                continue
            if re.search(r'(учебник|пособие|метод|мр |заречнев|ластовкин|ускоренн|такT)', low):
                prio = 0
            elif re.match(r'(тема|презентация)', low):
                prio = 1
            else:
                prio = 2
            for n, text in pages:
                for p in passages(text):
                    self.items.append((prio, name, n, p, stems(p)))

    def pick(self, kw, anchors, need_words, used, min_hits=4, files=None):
        scored = []
        for prio, name, n, text, st in self.items:
            key = text[:70]
            if key in used:
                continue
            if files:
                low = name.lower().replace('ё', 'е')
                if not any(f in low for f in files):
                    continue
            if anchors and sum(1 for a in anchors if a in text.lower()) < max(1, min(2, len(anchors) // 3)):
                continue
            hits = len(st & kw)
            if hits < min_hits:
                continue
            scored.append((-(hits - prio * 0.8), name, n, text, key))
        scored.sort()
        out, total = [], 0
        for _, name, n, text, key in scored:
            if total >= need_words and out:
                break
            out.append((name, n, text))
            used.add(key)
            total += len(text.split())
        return out
