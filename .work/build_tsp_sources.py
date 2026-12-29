# -*- coding: utf-8 -*-
"""Сборка двух файлов по ТСП на материале загруженных PDF (с указанием источников)."""
import re
import shutil
import sys

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

sys.path.insert(0, '.work')
import tsp_anchors as A
import tsp_pdf_index as P

TPL = 'Криминалистика краткий зачёт.docx'
THEMES = {1: 'ТОПОГРАФИЯ, КАРТА, ОРИЕНТИРОВАНИЕ',
          11: 'ЧРЕЗВЫЧАЙНЫЕ СИТУАЦИИ, ОРУЖИЕ МАССОВОГО ПОРАЖЕНИЯ, ГРАЖДАНСКАЯ ОБОРОНА',
          21: 'ППС, ОБЩЕВОЙСКОВОЙ БОЙ, УПРАВЛЕНИЕ',
          31: 'СПЕЦИАЛЬНАЯ ОПЕРАЦИЯ',
          39: 'МАССОВЫЕ БЕСПОРЯДКИ И МАССОВЫЕ МЕРОПРИЯТИЯ',
          42: 'ТОПОГРАФИЯ: РЕЛЬЕФ, АЗИМУТЫ, ОРИЕНТИРОВАНИЕ',
          46: 'ОРУЖИЕ МАССОВОГО ПОРАЖЕНИЯ И ГРАЖДАНСКАЯ ОБОРОНА',
          48: 'ОБЩЕВОЙСКОВОЙ БОЙ',
          50: 'ЗАЛОЖНИКИ И УПРАВЛЕНИЕ ОПЕРАЦИЕЙ'}

QUESTIONS = {}
for line in open('.work/tsp_questions.txt', encoding='utf-8'):
    n, t = line.strip().split('|', 1)
    QUESTIONS[int(n)] = t

KONS = {}
KONS_FULL = {}
for b in re.split(r'\n(?=\d+\|)', open('.work/konspekt_src.txt', encoding='utf-8').read().strip()):
    lines = [l for l in b.strip().split('\n') if l.strip()]
    n = int(lines[0].split('|')[0])
    lead = ''
    rest = lines[1:]
    if rest and not rest[0].startswith('- '):
        lead = rest[0].strip()
        rest = rest[1:]
    KONS[n] = lead
    KONS_FULL[n] = lead + ' ' + ' '.join(x[2:].strip() for x in rest if x.startswith('- '))

REPO = {}
import glob  # noqa: E402
for f in sorted(glob.glob('answers/Тактико-специальная подготовка/batch-*.md')):
    cur = None
    for line in open(f, encoding='utf-8'):
        m = re.match(r'#\s*Вопрос\s+(\d+)\.', line)
        if m:
            cur = int(m.group(1))
            REPO[cur] = []
        elif cur is not None and line.strip():
            REPO[cur].append(line.rstrip())

MAP = {1: [25, 68], 2: [70, 69], 3: [61, 48, 71], 4: [20, 42, 75], 5: [62, 65], 6: [78, 45],
       7: [69, 70], 8: [74, 46, 67], 9: [23, 63], 10: [79, 80], 11: [], 12: [90], 13: [91],
       14: [], 15: [81, 83], 16: [82, 84], 17: [92], 18: [93], 19: [85], 20: [87, 88, 89],
       21: [], 22: [], 23: [], 24: [], 25: [104], 26: [], 27: [9, 37], 28: [43, 19], 29: [36],
       30: [20, 42], 31: [3], 32: [5, 39], 33: [11], 34: [2, 6, 8, 10, 12, 27, 28, 38, 40],
       35: [19, 43, 34], 36: [34], 37: [7, 36], 38: [26, 57, 58, 59, 60],
       39: [18, 52, 53, 54, 55, 56], 40: [14, 16, 22], 41: [17, 21, 41], 42: [66, 67],
       43: [45, 76], 44: [44, 64], 45: [71, 72], 46: [86], 47: [89], 48: [94, 95, 96, 100],
       49: [97, 99, 101, 102], 50: [1, 13, 15], 51: [29, 30, 31, 47], 52: [49, 73, 77]}

SRC = P.Source()


# ------------------------------------------------------------------ docx
def make_doc(out, title, subtitle, target, min_words, note_text, limit=None):
    shutil.copyfile(TPL, '/tmp/_t.docx')
    doc = Document('/tmp/_t.docx')
    body = doc.element.body
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    sectPr = body.find(W + 'sectPr')
    for child in list(body):
        if not child.tag.endswith('}sectPr'):
            body.remove(child)

    def _p(inner):
        el = parse_xml(f'<w:p {nsdecls("w")}>{inner}</w:p>')
        sectPr.addprevious(el)
        return el

    def title_p(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def sub(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="360" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def theme(t):
        _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def h1(t):
        _p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def lead(t):
        _p('<w:pPr><w:widowControl/>'
           '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="auto"/></w:pBdr>'
           '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def para(t):
        if t[:1].islower():                    # фрагмент начинается с середины фразы
            t = '… ' + t
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def srcline(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="60" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    title_p(title)
    sub(subtitle)
    used = set()
    total = 0
    from_pdf = 0
    stats = []
    for num in range(1, 53):
        if num in THEMES:
            theme(THEMES[num])
        h1(f'Вопрос {num}. {QUESTIONS[num]}')
        kw = P.stems(QUESTIONS[num] + ' ' + KONS_FULL.get(num, '') + ' ' +
                     ' '.join(A.ANCHORS.get(num, [])))
        strong = A.STRONG.get(num, [])
        files = A.FILES.get(num)
        picks = SRC.pick(kw, A.ANCHORS[num], target * 2, used, min_hits=3, files=files)
        if limit:                          # конспект: одна цитата нужной плотности
            best = None
            for f, pg, tx in picks:
                wds = len(tx.split())
                if 120 <= wds <= 200:
                    best = (f, pg, tx); break
            if best is None and picks:
                best = max(picks, key=lambda x: len(x[2].split()))
            picks = [best] if best else []
        picks = [(f, pg, tx) for f, pg, tx in picks
                 if not strong or any(s in tx.lower() for s in strong)]
        rel = relevant(num, picks, 2)
        if len(rel) >= 3 or (rel and sum(len(x[2].split()) for x in rel) >= min_words):
            picks = rel
        else:
            rel = relevant(num, picks, 1)
            if rel:
                picks = rel
        if sum(len(x[2].split()) for x in picks) < min_words:          # поиск только по термину
            extra = SRC.pick(kw, None, target, used, min_hits=3, files=files)
            extra = [(f, pg, tx) for f, pg, tx in extra
                     if not strong or any(s in tx.lower() for s in strong)]
            picks += extra
            picks.sort(key=lambda x: (-score(num, x[2]), x[0], x[1]))
        picks.sort(key=lambda x: (-score(num, x[2]), x[0], x[1]))
        got = 0
        files = {}
        for name, page, text in picks:
            text = clean_passage(text)
            if not text:
                continue
            para(text)
            w = len(text.split())
            got += w
            from_pdf += w
            files.setdefault(short(name), []).append(page)
            if limit:                      # конспект: ровно одна цитата на вопрос
                break
            if got >= target * 1.25:
                break
        if limit and got > limit * 1.35:   # конспект: одна плотная цитата
            pass
        if got == 0:                       # аварийный добор строго по термину
            strong2 = [s for s in strong]
            spare = []
            for prio, name, page, text, st in SRC.items:
                if text[:70] in used:
                    continue
                if strong2 and not any(s in text.lower() for s in strong2):
                    continue
                if files and not any(f in name.lower().replace('ё', 'е') for f in files):
                    continue
                spare.append((prio, name, page, text))
            spare.sort(key=lambda x: (x[0], -len(x[3].split())))
            for prio, name, page, text in spare[:(1 if limit else 4)]:
                text = clean_passage(text, light=True)
                if not text:
                    continue
                para(text)
                w = len(text.split())
                got += w
                from_pdf += w
                files_used.setdefault(short(name), []).append(page) if False else None
                files.setdefault(short(name), []).append(page)
                used.add(text[:70])
        for relax in (1, 0):               # добор до объёма: ослабляем фильтры
            if got >= target * 0.9:
                break
            more = SRC.pick(kw, None if relax == 0 else A.ANCHORS[num],
                            target * 2, used, min_hits=2,
                            files=None if relax == 0 else files)
            more = [(f, pg, tx) for f, pg, tx in more
                    if not strong or any(s in tx.lower() for s in strong)]
            if relax:
                more = relevant(num, more, 1)
            for f, pg, tx in more:
                text = clean_passage(tx)
                if not text or got >= target * 1.15:
                    continue
                para(text)
                w = len(text.split())
                got += w
                from_pdf += w
                files.setdefault(short(f), []).append(pg)
                used.add(text[:70])
        if got < min_words and not limit:
            add = []
            for n2 in MAP[num]:
                for line in REPO.get(n2, []):
                    if line.startswith('##'):
                        continue
                    t = line.strip().replace('**', '')
                    if len(t.split()) >= 8:
                        add.append(t)
                    if got + sum(len(x.split()) for x in add) >= min_words:
                        break
            if add:                       # чистим обрывки и склеиваем пункты списков
                fixed, buf = [], []
                for t in add:
                    if re.match(r'^(\d{1,2}[.)]|[-–•])\s', t):
                        buf.append(re.sub(r'^(\d{1,2}[.)]|[-–•])\s+', '', t).rstrip(';.'))
                        continue
                    if buf:
                        fixed.append('; '.join(buf) + '.')
                        buf = []
                    if t[:1].islower():
                        m2 = re.search(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z«])', t)
                        if not m2:
                            continue
                        t = t[m2.end():]
                    fixed.append(t)
                if buf:
                    fixed.append('; '.join(buf) + '.')
                add = [t for t in fixed if len(t.split()) >= 8]
            if add:
                for t in add:
                    para(t)
                    w = len(t.split())
                    total += w
                    got += w
                srcline('Дополнено из файла ответов репозитория (краткие ответы 1–104).')
        if files:
            parts = []
            for f, pgs in files.items():
                pgs = sorted(set(pgs))
                parts.append(f'{f}, с. {pages_str(pgs)}')
            srcline('Источники: ' + '; '.join(parts) + '.')
        total += got
        stats.append((num, got))

    note(note_text)
    doc.save(out)
    return total, from_pdf, stats


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def short(name):
    return re.sub(r'\.pdf$', '', name, flags=re.I)


def pages_str(pgs):
    out, start, prev = [], pgs[0], pgs[0]
    for p in pgs[1:]:
        if p == prev + 1:
            prev = p
            continue
        out.append(str(start) if start == prev else f'{start}–{prev}')
        start = prev = p
    out.append(str(start) if start == prev else f'{start}–{prev}')
    return ', '.join(out)


STOP = {'подготовк', 'вопрос', 'назначен', 'работ', 'порядок', 'основ', 'проведен',
        'действ', 'общ', 'также', 'котор', 'средств', 'характер'}


def topic_stems(num):
    out = []
    for st in P.stems(QUESTIONS[num]):
        if len(st) >= 6 and st not in STOP and st not in out:
            out.append(st)
    return out


def score(num, tx):
    low = tx.lower()
    ts = topic_stems(num)
    anch = A.ANCHORS.get(num, [])
    return 3 * sum(1 for a in anch if a in low) + sum(1 for st in ts if st in low)


def relevant(num, picks, need=2):
    ts = topic_stems(num)
    if not ts:
        return picks
    rare = [st for st in ts if len(st) >= 8]      # самые «узкие» термины вопроса
    anch = A.ANCHORS.get(num, [])
    keep = []
    for x in picks:
        low = x[2].lower()
        hit = sum(1 for st in ts if st in low)
        ok = hit >= need and (not rare or any(st in low for st in rare))
        if ok and anch and not any(a in low for a in anch):
            ok = False
        if ok:
            keep.append(x)
    return keep


def clean_passage(t, light=False):
    t = re.sub(r'\s+', ' ', t).strip()
    t = re.sub(r'^(\d{1,3})\s+', '', t)                    # номер страницы в начале
    t = re.sub(r'\s+-\s+', ' — ', t)
    t = re.sub(r'^[-–—•\s]+', '', t)
    t = re.sub(r'\s+([,.;:)])', r'\1', t)
    t = re.sub(r'\(\s+', '(', t)
    if len(re.findall(r'(?:^|\s)\d{1,2}\.\s', t)) >= 3:      # нумерованный список → перечень
        t = re.sub(r'(?:^|\s)\d{1,2}\.\s+', '; ', t).lstrip('; ').strip()
    low = t.lower()
    digits = sum(c.isdigit() for c in t) / max(1, len(t))
    if digits > 0.055 or re.search(r'\d{2}[.:]\d{2}\s+\d', t):
        return ''                           # таблица / ведомость
    if light:
        return t if len(t.split()) >= 40 else ''
    if low.startswith(('введение', 'приложение', 'таблица', 'схема', 'рис.')):
        return ''
    letters = [c for c in t if c.isalpha()]
    if letters and sum(c.isupper() for c in letters) / len(letters) > 0.3:
        return ''
    low = t.lower()
    digits = sum(c.isdigit() for c in t) / max(1, len(t))
    if digits > 0.055 or re.search(r'\d{2}[.:]\d{2}\s+\d', t):
        return ''                           # таблица / ведомость
    if len(re.findall(r'\b(19|20)\d{2}\.', t)) >= 2 or re.search(r'под (общей )?ред\.', low):
        return ''                           # библиографический список
    bad = ('кафедра тактико', 'учебные вопросы', 'литература', 'isbn', 'http', 'библиотечн',
           'дата обращения', 'консультантплюс', 'оглавление', 'содержание')
    if any(b in low for b in bad):
        return ''
    if t[:1].islower():                     # обрубок в начале фрагмента
        m = re.search(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z«])', t)
        if m:
            t = t[m.end():]
        else:
            return ''
    if not re.search(r'[.!?»)]$', t):        # обрубок в конце
        idx = t.rfind('. ')
        if idx > len(t) * 0.5:
            t = t[:idx + 1]
        else:
            return ''
    if len(t.split()) < 40:
        return ''
    return t


def note(t):
    el = parse_xml(
        f'<w:p {nsdecls("w")}><w:pPr><w:widowControl/>'
        '<w:spacing w:before="240" w:after="120" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
        f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr>'
        f'<w:t xml:space="preserve">{esc(t)}</w:t></w:r></w:p>')
    body = None
    return el


if __name__ == '__main__':
    mode = sys.argv[1] if len(sys.argv) > 1 else 'read'
    if mode == 'read':
        tot, pdf, stats = make_doc(
            'ТСП. Вопросы к зачёту — 52 ответа по источникам.docx',
            'Тактико-специальная подготовка',
            'Ответы на 52 вопроса к зачёту — по загруженным источникам, с указанием файла и страниц',
            880, 500,
            'Файл собран на материале загруженных источников: учебник «Специальная тактика», '
            'пособия по топографической подготовке и защите от оружия массового поражения, '
            'презентации кафедры тактико-специальной подготовки (темы 1–19), методические '
            'рекомендации и памятки. У каждого вопроса указаны файл и страницы. Где материала '
            'источников не хватало, ответ дополнен из кратких ответов 1–104 и это отмечено.')
    else:
        tot, pdf, stats = make_doc(
            'ТСП. Конспект к зачёту — 52 вопроса (по источникам).docx',
            'Тактико-специальная подготовка',
            'Конспект к зачёту — 52 вопроса по загруженным источникам',
            80, 60,
            'Конспект составлен по загруженным источникам, у каждого вопроса указаны файл '
            'и страницы.', limit=112)
    print('файл:', mode, '| слов:', tot, '| из PDF:', pdf,
          f'({pdf/max(1,tot)*100:.0f}%)',
          '| часов чтения:', round(tot / 115 / 60, 2))
    thin = [s for s in stats if s[1] < 300]
    print('вопросов с объёмом < 300 слов:', thin[:10], '...' if len(thin) > 10 else '')
