# -*- coding: utf-8 -*-
"""Сборка файлов по ТСП: PDF (с указанием файла и страниц) + добор из файла ответов.

Оформление: жирный (термин-определение и подписи), курсив (названия актов,
ссылки на источник), подчёркивание (опорные термины вопроса), абзацы по 60–90 слов.
"""
import re
import shutil
import sys

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

sys.path.insert(0, '.work')
import tsp_anchors as A
import tsp_pdf_index as P
import build_tsp_sources as B

TPL = B.TPL
QUESTIONS, THEMES, REPO = B.QUESTIONS, B.THEMES, B.REPO
MAP = dict(B.MAP)
MAP.update({11: [84, 86], 14: [90], 21: [79, 80], 22: [94, 100], 23: [95], 24: [104, 53],
            26: [94, 100]})
SRC = B.SRC


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def short_name(name):
    """Имя файла без .pdf и лишних пробелов: «Тема 15 , с. 19» → «Тема 15, с. 19»."""
    t = re.sub(r'\.pdf$', '', name, flags=re.I)
    t = re.sub(r'\s+', ' ', t).strip()
    t = re.sub(r'\s+([,.;])', r'\1', t)
    return t


VOCAB = {}
for _it in SRC.items:
    for _w in re.findall(r'[а-яё]{4,}', _it[3].lower().replace('ё', 'е')):
        VOCAB[_w] = VOCAB.get(_w, 0) + 1


def known(word):
    return VOCAB.get(word.lower().replace('ё', 'е'), 0) >= 3


def fix_text(t):
    """Убирает артефакты извлечения: мягкие переносы, разрывы слов, мусорные знаки."""
    t = t.replace('\u00ad', '').replace('\ufffd', '').replace('/’', '')
    t = re.sub(r'[|~^]', ' ', t)
    # символы из приватной области (шрифтовые «тире» и «буллеты» из PDF)
    t = re.sub(r'[\ue000-\uf8ff]', ' ', t)
    t = re.sub(r'^(Введение|Глава\s+\d+|Тема\s+\d+|Раздел\s+\d+|Часть\s+\d+)\s+', '', t)
    # перенос на границе строки: «госу- дарства» → «государства», иначе убираем пробел после дефиса
    def _hy(m):
        joined = m.group(1) + m.group(2)
        return joined if known(joined) else m.group(1) + '-' + m.group(2)
    t = re.sub(r'([а-яёА-ЯЁ])-\s+([а-яё]{2,})', _hy, t)
    # разорванное слово без дефиса: «сани тарно» → «санитарно»
    def _split(m):
        a, b = m.group(1), m.group(2)
        if VOCAB.get(b, 0) <= 2 and known(a + b):
            return a + b
        return m.group(0)
    t = re.sub(r'\b([а-яё]{4,})\s([а-яё]{2,5})\b', _split, t)
    t = re.sub(r'\s+', ' ', t)
    t = re.sub(r'\s+([,.;:!?»])', r'\1', t)
    t = re.sub(r'\(\s+', '(', t)
    t = re.sub(r'\.{2,}', '.', t)
    t = re.sub(r'\.\s*;', '.', t)
    for _ in range(2):                       # «Подготовка карты … Подготовка карты …»
        t = re.sub(r'^(.{12,90}?)\s+\1', r'\1', t)
    t = re.sub(r';\s*\.', ';', t)
    t = re.sub(r'\s*:\s*', ': ', t)
    # «от — 400 до 400 С» → «от −40 до +40 °C»
    t = re.sub(r'от\s*[—–-]\s*(\d{2,3})\s*до\s*[—–+]?\s*(\d{2,3})\s*[СC]\b',
               lambda m: f'от −{m.group(1)} до +{m.group(2)} °C', t)
    t = re.sub(r':\s+([а-яё])', lambda m: ': ' + m.group(1), t)
    t = re.sub(r'\s+', ' ', t).strip()
    return t


def polish(t):
    """Оставляет только законченные предложения: без обрывков в начале и в конце."""
    t = fix_text(t)
    if not t:
        return ''
    t = re.sub(r'^[—–•]\s+', '', t).strip()
    if re.match(r'^(№|п\.\s|\d+\)|\d+\.\s)', t):   # нумерация без начала фразы
        m = re.search(r'(?<=[.;:!?])\s+(?=[А-ЯЁA-Z«])', t)
        if m and m.end() < len(t) * 0.75:
            t = t[m.end():]
        else:
            return ''
    if not re.match(r'[А-ЯЁA-Z0-9«(]', t):          # начинается с середины фразы
        m = re.search(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z«])', t)
        if not m or m.end() > len(t) * 0.7:
            return ''
        t = fix_text(t[m.end():])
    if not re.search(r'[.!?»);]$', t):                # обрывается на полуслове
        idx = max(t.rfind('. '), t.rfind('; '), t.rfind('.'))
        if idx < len(t) * 0.35:
            return ''
        t = t[:idx + 1]
    return t.strip()


BAD = ('кафедра тактико', 'учебные вопросы', 'isbn', 'http', 'библиотечн',
       'дата обращения', 'консультантплюс', 'оглавление', 'содержание', 'смотрите также')


def clean(tx):
    """Чистка фрагмента PDF: артефакты, служебные блоки, обрывки фраз."""
    t = B.clean_passage(tx, light=True)
    if not t:
        return ''
    low = t.lower()
    if any(b in low for b in BAD):
        return ''
    if len(re.findall(r'\b(19|20)\d{2}\.', t)) >= 2 or re.search(r'под (общей )?ред\.', low):
        return ''
    if sum(c.isdigit() for c in t) / max(1, len(t)) > 0.055:
        return ''
    if 'приложение №' in low:               # приложения и образцы бланков
        return ''
    if any(b in low for b in ('введение', 'таблица', 'схема', 'рис.')) and len(t.split()) < 60:
        return ''
    return polish(t)


def norm_word(w):
    return w.lower().replace('ё', 'е')


# --------------------------------------------------------------- выделения
def build_spans(text, num):
    """Возвращает неперекрывающиеся (start, end, kind): b — жирный, i — курсив, u — подчёркивание."""
    spans = []

    def free(a, b):
        return all(b <= s or a >= e for s, e, _ in spans)

    anchors = sorted({norm_word(a) for a in A.ANCHORS.get(num, [])}, key=len, reverse=True)

    # курсив: названия актов и цитаты в кавычках-ёлочках
    for m in re.finditer(r'«[^»]{6,120}»', text):
        inner = m.group(0)[1:-1]
        if sum(c.isalpha() for c in inner) < 5:      # «0,1», «1» — не название
            continue
        if free(m.start(), m.end()):
            spans.append((m.start(), m.end(), 'i'))

    # жирный: определение в начале абзаца («Термин — это …» / «Термин – …»)
    m = re.search(r'(?:^|(?<=\. ))([А-ЯЁ][^.;:!?]{2,70}?)\s+[—–]\s+(?:это\s+)?(?=[а-яё])', text)
    if m and free(m.start(), m.end()):
        spans.append((m.start(), m.end(), 'b'))

    # подчёркивание: опорные термины вопроса (не больше трёх на абзац)
    used = 0
    for m in re.finditer(r'[А-Яа-яЁёA-Za-z][А-Яа-яЁёA-Za-z\-]{3,}', text):
        if used >= 2:
            break
        w = norm_word(m.group(0))
        hit = len(w) >= 5 and any(w.startswith(a) for a in anchors if len(a) >= 5)
        if hit and free(m.start(), m.end()):
            spans.append((m.start(), m.end(), 'u'))
            used += 1
    return sorted(spans)


def runs_xml(text, num, base_rpr=''):
    spans = build_spans(text, num)
    out, pos = [], 0
    for s, e, kind in spans:
        if s < pos:
            continue
        if s > pos:
            out.append(f'<w:r><w:rPr>{base_rpr}</w:rPr>'
                       f'<w:t xml:space="preserve">{esc(text[pos:s])}</w:t></w:r>')
        rpr = base_rpr + {'b': '<w:b/>', 'i': '<w:i/>', 'u': '<w:u w:val="single"/>'}[kind]
        out.append(f'<w:r><w:rPr>{rpr}</w:rPr>'
                   f'<w:t xml:space="preserve">{esc(text[s:e])}</w:t></w:r>')
        pos = e
    if pos < len(text):
        out.append(f'<w:r><w:rPr>{base_rpr}</w:rPr>'
                   f'<w:t xml:space="preserve">{esc(text[pos:])}</w:t></w:r>')
    return ''.join(out)


# --------------------------------------------------------------- абзацы
def as_items(text):
    """Если фрагмент — перечисление через тире, возвращает (вводная фраза, пункты)."""
    marks = list(re.finditer(r'(?:^|(?<=[.;:!?]))\s*—\s+', text))
    if len(marks) < 3:
        m = re.match(r'^(.*?:)\s*(.+)$', text, flags=re.S)
        if m and m.group(2).count(';') >= 2 and len(text.split()) >= 45:
            items = [x.strip(' ,;:.') for x in m.group(2).split(';') if x.strip(' ,;:.')]
            if len(items) >= 3 and all(len(x.split()) <= 40 for x in items):
                items = [x + (';' if i < len(items) - 1 else '.') for i, x in enumerate(items)]
                return m.group(1), items
        return None
    lead = text[:marks[0].start()].strip()
    items = [x.strip(' ;.') for x in re.split(r'\s*—\s+', text[marks[0].start():])]
    items = [x.strip(' ,;:.') for x in items if x.strip(' ,;:.')]
    if not re.search(r'[.;:!?»)]\s*$', text):       # последний пункт обрезан — убираем
        items = items[:-1]
    if len(items) < 3 or any(len(x.split()) > 40 for x in items):
        return None
    items = [x + (';' if i < len(items) - 1 else '.') for i, x in enumerate(items)]
    return lead, items


def chunk(text, max_words=85):
    sents = [s for s in re.split(r'(?<=[.!?])\s+', text.strip()) if s]
    out, cur = [], ''
    for s in sents:
        if cur and len((cur + ' ' + s).split()) > max_words:
            out.append(cur)
            cur = s
        else:
            cur = (cur + ' ' + s).strip()
    if cur:
        out.append(cur)
    merged = []
    for c in out:
        if merged and len(c.split()) < 35:
            merged[-1] = merged[-1] + ' ' + c
        else:
            merged.append(c)
    return merged


def trim_to(text, n):
    """Обрезает текст по границе предложения до n слов."""
    if n <= 0:
        return ''
    if len(text.split()) <= n:
        return text
    sents = [x for x in re.split(r'(?<=[.!?])\s+', text) if x]
    out = ''
    for x in sents:
        if len((out + ' ' + x).split()) > n:
            break
        out = (out + ' ' + x).strip()
    return out or ''


# --------------------------------------------------------------- репозиторий
def repo_blocks_ids(ids, want):
    lines, out, buf = [], [], []
    for n2 in ids:
        for line in REPO.get(n2, []):
            if line.startswith('#'):
                continue
            t = line.strip().replace('**', '').strip()
            if t:
                lines.append(t)
    for t in lines:
        if re.match(r'^(\d{1,2}[.)]|[-–•])\s', t):
            buf.append(re.sub(r'^(\d{1,2}[.)]|[-–•])\s+', '', t).rstrip(';.'))
            continue
        if buf:
            out.append('; '.join(buf) + '.')
            buf = []
        if t[:1].islower():
            m2 = re.search(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z«])', t)
            if not m2:
                continue
            t = t[m2.end():]
        if len(t.split()) >= 8:
            out.append(t)
    if buf:
        out.append('; '.join(buf) + '.')
    res, w = [], 0
    for t in out:
        if w >= want:
            break
        res.append(t)
        w += len(t.split())
    return res


def repo_blocks(num, want):
    """Абзацы из файла кратких ответов по ручной карте соответствий."""
    if want <= 0:
        return []
    return repo_blocks_ids(MAP.get(num, []), want)


def auto_answer_ids(num, top=2):
    """Если ручной карты нет — ищем ответы репозитория по опорным терминам вопроса."""
    keys = [norm_word(a) for a in A.ANCHORS.get(num, [])]
    keys += [st for st in B.topic_stems(num) if len(st) >= 6]
    must = [k for k in keys if len(k) >= 8]          # узкий термин обязателен
    if not keys:
        return []
    scored = []
    for aid, lines in REPO.items():
        low = ' '.join(lines).lower().replace('ё', 'е')
        sc = sum(low.count(k) for k in keys)
        if must and not any(k in low for k in must):
            continue
        if sc >= 2:
            scored.append((sc, aid))
    scored.sort(reverse=True)
    return [aid for _, aid in scored[:top]]


# --------------------------------------------------------------- документ
def make_doc(out, title, subtitle, q_pdf, q_repo, note_text, cap_pdf=None, cap_repo=None,
             chunk_words=85):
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

    IND = '<w:ind w:left="0" w:firstLine="709"/>'

    def title_p(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def sub(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def theme(t):
        _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def h1(t):
        _p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def label(t):
        """Подпись блока: жирный курсив, с отступом."""
        _p('<w:pPr><w:widowControl/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:i/><w:sz w:val="24"/></w:rPr>'
           f'<w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def tidy(t):
        t = re.sub(r'^[—–•\-\s]+', '', t)
        t = re.sub(r'\s+', ' ', t).strip()
        t = re.sub(r'\s+', ' ', t)
        t = re.sub(r'\s+([,.;:!?»])', r'\1', t)
        if not t:
            return ''
        if re.match(r'^(№|п\.\s|\d+\)|\d+\.\s|\))', t):
            m = re.search(r'(?<=[.;:!?])\s+(?=[А-ЯЁA-Z«])', t)
            if not (m and m.end() < len(t) * 0.8):
                return ''
            t = fix_text(t[m.end():])
        if t[:1].islower():
            t = t[0].upper() + t[1:]
        return t

    def render_text(text, num, ref, allow):
        """Выводит фрагмент: перечисление — списком, иначе абзацами по 60–90 слов."""
        parsed = as_items(text)
        used = 0
        if parsed:
            lead, items = parsed
            if len(lead.split()) >= 4 and used < allow:
                it = tidy(lead.rstrip(' ,;') + ('' if lead.endswith(':') else ':'))
                if it and rich(it, num):
                    used += len(it.split())
            for k, item in enumerate(items):
                if used >= allow:
                    break
                it = tidy(item)
                if not it:
                    continue
                if rich(it, num, ref if k == len(items) - 1 else '', bullet=True):
                    used += len(it.split())
            return used
        for part in chunk(text, chunk_words):
            if used >= allow:
                break
            part = trim_to(part, allow - used)
            it = tidy(part)
            if not it:
                break
            if rich(it, num, ref):
                used += len(it.split())
        return used

    seen = set()

    def rich(t, num, ref='', bullet=False):
        """Абзац с выделениями и (необязательно) курсивной ссылкой на источник в конце."""
        tail = ''
        if ref:
            tail = (f'<w:r><w:rPr><w:i/><w:sz w:val="20"/></w:rPr>'
                    f'<w:t xml:space="preserve"> [{esc(ref)}]</w:t></w:r>')
        indent = IND if not bullet else '<w:ind w:left="709" w:firstLine="0"/>'
        head = '' if not bullet else ('<w:r><w:rPr><w:b/></w:rPr>'
                                      '<w:t xml:space="preserve">• </w:t></w:r>')
        key = re.sub(r'\W+', '', t.lower())[:80]
        if not bullet and key and key in seen:      # повтор того же фрагмента
            return False
        seen.add(key)
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           f'{indent}<w:jc w:val="both"/></w:pPr>' + head + runs_xml(t, num) + tail)
        return True

    def srcline(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="60" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

    def emit(t, num, ref=''):
        """Абзац или, если это перечень, вводная фраза + пункты списка."""
        parsed = as_items(t)
        if not parsed:
            if t.rstrip().endswith(':'):
                cut = t.rstrip().rstrip(':')
                idx = cut.rfind('. ')
                t = cut[:idx + 1] if idx > len(cut) * 0.5 else ''
                if not t:
                    return
            rich(t, num, ref)
            return
        lead, items = parsed
        if len(lead.split()) >= 4:
            rich(lead.rstrip(' ,;') + ('' if lead.endswith(':') else ':'), num)
        for k, item in enumerate(items):
            rich(item[0].upper() + item[1:] if item else item, num,
                 ref if k == len(items) - 1 else '', bullet=True)

    title_p(title)
    sub(subtitle)
    used = set()
    total = pdf_words = repo_words = 0
    stats = []
    for num in range(1, 53):
        if num in THEMES:
            theme(THEMES[num])
        h1(f'Вопрос {num}. {QUESTIONS[num]}')
        kw = P.stems(QUESTIONS[num] + ' ' + B.KONS_FULL.get(num, '') + ' ' +
                     ' '.join(A.ANCHORS.get(num, [])))
        strong = A.STRONG.get(num, [])
        files = A.FILES.get(num)
        picks = SRC.pick(kw, A.ANCHORS[num], q_pdf * 2.2, used, min_hits=3, files=files)
        picks = [(f, pg, tx) for f, pg, tx in picks
                 if not strong or any(s in tx.lower() for s in strong)]
        rel = B.relevant(num, picks, 2)
        if len(rel) >= 3 or (rel and sum(len(x[2].split()) for x in rel) >= q_pdf * 0.6):
            picks = rel
        else:
            rel = B.relevant(num, picks, 1)
            if rel:
                picks = rel
        picks.sort(key=lambda x: (-B.score(num, x[2]), x[0], x[1]))

        got, used_files = 0, {}
        cap = cap_pdf or q_pdf
        pdf_label_done = False
        for f, pg, tx in picks:
            if got >= cap:
                break
            text = clean(tx)
            if not text:
                continue
            if not pdf_label_done:
                label('По загруженным источникам')
                pdf_label_done = True
            w = render_text(text, num, f'{short_name(f)}, с. {pg}', cap - got)
            if not w:
                continue
            got += w
            pdf_words += w
            total += w
            used_files.setdefault(short_name(f), []).append(pg)
            used.add(tx[:70])

        if got < q_pdf * 0.6:                 # добор цитат с ослабленными фильтрами
            more = SRC.pick(kw, None, q_pdf, used, min_hits=2, files=None)
            for f, pg, tx in more:
                if got >= q_pdf:
                    break
                text = clean(tx)
                if not text:
                    continue
                if not pdf_label_done:
                    label('По загруженным источникам')
                    pdf_label_done = True
                w = render_text(text, num, f'{short_name(f)}, с. {pg}', q_pdf - got)
                got += w
                pdf_words += w
                total += w
                used_files.setdefault(short_name(f), []).append(pg)
                used.add(tx[:70])

        ids = MAP.get(num, [])
        if not ids:
            ids = auto_answer_ids(num)
        blocks = repo_blocks(num, cap_repo or q_repo) if MAP.get(num) else repo_blocks_ids(ids, cap_repo or q_repo)
        if blocks:
            nums = ', '.join(str(x) for x in ids)
            label(f'Дополнение по файлу кратких ответов (№ {nums})')
            rep_got = 0
            for t in blocks:
                t = polish(t) or ''
                if not t:
                    continue
                w = render_text(t, num, '', (cap_repo or q_repo) - rep_got)
                rep_got += w
                repo_words += w
                total += w
                if rep_got >= (cap_repo or q_repo):
                    break

        parts = []
        for f, pgs in used_files.items():
            parts.append(f'{f}, с. {B.pages_str(sorted(set(pgs)))}')
        if parts:
            srcline('Источники: ' + '; '.join(parts) + '.')
        else:
            srcline('Источники: файл кратких ответов репозитория (см. блок «Дополнение»).')
        stats.append((num, got + sum(len(b.split()) for b in blocks)))

    B.note(note_text)
    doc.save(out)
    return total, pdf_words, repo_words, stats


if __name__ == '__main__':
    mode = sys.argv[1] if len(sys.argv) > 1 else 'read'
    if mode == 'read':
        tot, pdf, rep, stats = make_doc(
            'ТСП. Вопросы к зачёту — 52 ответа по источникам.docx',
            'Тактико-специальная подготовка',
            'Ответы на 52 вопроса к зачёту: цитаты из загруженных PDF с указанием файла и страниц, '
            'добор по файлу кратких ответов',
            585, 290,
            'Ответ собран из двух слоёв. Первый слой — дословные фрагменты загруженных PDF '
            '(презентации кафедры, учебник «Специальная тактика», пособия по топографии и защите '
            'от оружия массового поражения, памятки и методические рекомендации); у каждого абзаца '
            'в квадратных скобках указан файл и страница, в конце вопроса — сводная строка '
            '«Источники». Второй слой — блок «Дополнение по файлу кратких ответов», он добавлен там, '
            'где PDF покрывают тему не полностью. Оформление: полужирным выделены термины-определения '
            'и подписи блоков, курсивом — названия актов и ссылки на источник, подчёркиванием — '
            'опорные термины вопроса. Фрагменты, не образующие законченного предложения, '
            'в файл не включались.')
    else:
        tot, pdf, rep, stats = make_doc(
            'ТСП. Конспект к зачёту — 52 вопроса (по источникам).docx',
            'Тактико-специальная подготовка',
            'Конспект к зачёту: 52 вопроса по загруженным источникам',
            90, 60,
            'Конспект составлен по загруженным источникам: у каждого вопроса — сжатая цитата с '
            'указанием файла и страницы и короткое дополнение по файлу кратких ответов. '
            'Полужирный — термины-определения и подписи, курсив — акты и ссылки на источник, '
            'подчёркивание — опорные термины вопроса.',
            cap_pdf=64, cap_repo=46, chunk_words=60)
    print('файл:', mode, '| слов:', tot, '| из PDF:', pdf, f'({pdf/max(1,tot)*100:.0f}%)',
          '| из файла ответов:', rep, f'({rep/max(1,tot)*100:.0f}%)',
          '| часов:', round(tot / 115 / 60, 2))
    thin = [s for s in stats if s[1] < 300]
    print('вопросов < 300 слов:', len(thin), thin[:8])
