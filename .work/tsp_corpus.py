# -*- coding: utf-8 -*-
"""Выборка абзацев из загруженных источников по ключевым словам вопроса."""
import glob
import os
import re

DIR = '.work/src_tsp'
BOILER = ('кафедра', 'учебные вопросы', 'литература', 'isbn', 'http', 'барнаульский',
          'дата обращения', 'библиографический', 'содержание', 'оглавление', 'iprbookshop',
          'электронно-библиотечная', 'консультантплюс')

STOP = set('''также этого этом этой которые который которая которое будут может можно
только через между после передогда когда более менее менее очень чтобы этого того
своих своих своей своей всех всего всей ими ними него неё ещё является являются
необходимо следует данных данные данном данного этом эта эти тот том тем при для как
или если но что это его ее их мы вы он она они по на из от до за под над при без'''.split())


def _clean(text):
    text = re.sub(r'-\n(?=[а-яё])', '', text, flags=re.I)   # переносы
    text = re.sub(r'[ \t]+', ' ', text)
    text = re.sub(r'\n\s*\d{1,3}\s*\n', '\n\n', text)        # страницы
    return text


def _ok(p):
    low = p.lower()
    if any(b in low for b in BOILER):
        return False
    letters = sum(c.isalpha() for c in p)
    if letters / max(1, len(p)) < 0.7:
        return False
    return True


def paragraphs():
    """Список (приоритет_файла, абзац)."""
    out = []
    for path in sorted(glob.glob(os.path.join(DIR, '*.txt'))):
        name = os.path.basename(path)
        if name.startswith('index'):
            continue
        if re.search(r'(Учебник|пособие|Пособие|Метод|МР|Тактические|контекстный|Ускоренная)', name, re.I):
            prio = 0
        elif re.match(r'(Тема|тема|Презентация)', name):
            prio = 1
        else:
            prio = 1
        raw = _clean(open(path, encoding='utf-8', errors='ignore').read())
        for block in re.split(r'\n\s*\n', raw):
            text = ' '.join(l.strip() for l in block.split('\n') if l.strip())
            text = re.sub(r'^[•\-\u2022\s]+', '', text).strip()
            if len(text.split()) < 50 or not _ok(text):
                continue
            if not text[:1].isupper():
                continue
            tail = text.rstrip()[-25:]
            if '.' not in tail:
                continue
            if text.count(';') + text.count(' - ') > len(text.split()) / 8:
                continue
            # рубим длинные блоки на части по 100 слов
            words = text.split()
            for i in range(0, len(words), 100):
                chunk = ' '.join(words[i:i + 100]).strip()
                if len(chunk.split()) >= 45:
                    out.append((prio, chunk))
    return out


def stem(w):
    return w[:6]


def stems(text):
    out = set()
    for w in re.findall(r'[а-яёa-z]{5,}', text.lower()):
        if w not in STOP:
            out.add(stem(w))
    return out


def keywords(*texts):
    kw = set()
    for t in texts:
        kw |= stems(t)
    return kw


class Picker:
    def __init__(self):
        self.paras = paragraphs()
        self.used = set()

    def pick(self, kw, limit_words, need, min_score=3):
        """Возвращает абзацы по релевантности, пока не набрано need слов."""
        scored = []
        for prio, p in self.paras:
            key = p[:60]
            if key in self.used:
                continue
            words = stems(p)
            score = len(words & kw)
            if score >= min_score:
                scored.append((-score + prio * 1.5, prio, p, key))
        scored.sort()
        out = []
        total = 0
        for _, _, p, key in scored:
            if total >= need:
                break
            out.append(p)
            self.used.add(key)
            total += len(p.split())
        return out


class WindowPicker:
    """Непрерывные окна по ~450 слов: читаются как связный текст."""

    def __init__(self):
        paras = paragraphs()
        self.windows = []
        i = 0
        while i < len(paras):
            words, j, buf = 0, i, []
            while j < len(paras) and words < 450:
                buf.append(paras[j][1])
                words += len(paras[j][1].split())
                j += 1
            if words >= 300:
                self.windows.append(' '.join(buf))
            i = j
        self.used = set()

    def pick(self, anchors, kw, min_score=6):
        best = None
        for w in self.windows:
            low = w.lower()
            hits = sum(1 for a in anchors if a in low)
            if hits < max(1, len(anchors) // 2):
                continue
            score = len(stems(w) & kw)
            if score < min_score:
                continue
            key = w[:60]
            if key in self.used:
                continue
            cand = (score, hits, w, key)
            if best is None or cand[:2] > best[:2]:
                best = cand
        if not best:
            return None
        self.used.add(best[3])
        return best[2]
