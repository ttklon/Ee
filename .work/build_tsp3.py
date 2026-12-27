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
QUESTIONS, THEMES, MAP, REPO = B.QUESTIONS, B.THEMES, B.MAP, B.REPO
SRC = B.SRC


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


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
def repo_blocks(num, want):
    """Абзацы из файла кратких ответов репозитория (без обрывков и списков)."""
    if want <= 0:
        return []
    lines, out, buf = [], [], []
    for n2 in MAP.get(num, []):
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

    def rich(t, num, ref=''):
        """Абзац с выделениями и (необязательно) курсивной ссылкой на источник в конце."""
        if t[:1].islower():
            t = '… ' + t
        tail = ''
        if ref:
            tail = (f'<w:r><w:rPr><w:i/><w:sz w:val="20"/></w:rPr>'
                    f'<w:t xml:space="preserve"> [{esc(ref)}]</w:t></w:r>')
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           f'{IND}<w:jc w:val="both"/></w:pPr>' + runs_xml(t, num) + tail)

    def srcline(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="60" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>')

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
        label('По загруженным источникам')
        for f, pg, tx in picks:
            if got >= cap:
                break
            text = B.clean_passage(tx)
            if not text:
                continue
            for part in chunk(text, chunk_words):
                if got >= cap:
                    break
                part = trim_to(part, cap - got)
                if not part:
                    break
                rich(part, num, f'{B.short(f)}, с. {pg}')
                w = len(part.split())
                got += w
                pdf_words += w
                total += w
            used_files.setdefault(B.short(f), []).append(pg)
            used.add(tx[:70])

        if got < q_pdf * 0.6:                 # добор цитат с ослабленными фильтрами
            more = SRC.pick(kw, None, q_pdf, used, min_hits=2, files=None)
            for f, pg, tx in more:
                if got >= q_pdf:
                    break
                text = B.clean_passage(tx, light=True)
                if not text:
                    continue
                for part in chunk(text, 85):
                    part = trim_to(part, q_pdf - got)
                    if not part:
                        break
                    rich(part, num, f'{B.short(f)}, с. {pg}')
                    w = len(part.split())
                    got += w
                    pdf_words += w
                    total += w
                used_files.setdefault(B.short(f), []).append(pg)
                used.add(tx[:70])

        blocks = repo_blocks(num, cap_repo or q_repo)
        if blocks:
            nums = ', '.join(str(x) for x in MAP.get(num, []))
            label(f'Дополнение по файлу кратких ответов (№ {nums})')
            rep_got = 0
            for t in blocks:
                for part in chunk(t, chunk_words + 10):
                    if rep_got >= (cap_repo or q_repo):
                        break
                    part = trim_to(part, (cap_repo or q_repo) - rep_got)
                    if not part:
                        break
                    rich(part, num)
                    w = len(part.split())
                    rep_got += w
                    repo_words += w
                    total += w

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
            635, 315,
            'Ответ собран из двух слоёв. Первый слой — дословные фрагменты загруженных PDF '
            '(презентации кафедры, учебник «Специальная тактика», пособия по топографии и защите '
            'от оружия массового поражения, памятки и методические рекомендации); у каждого абзаца '
            'в квадратных скобках указан файл и страница, в конце вопроса — сводная строка '
            '«Источники». Второй слой — блок «Дополнение по файлу кратких ответов», он добавлен там, '
            'где PDF покрывают тему не полностью. Оформление: полужирным выделены термины-определения '
            'и подписи блоков, курсивом — названия актов и ссылки на источник, подчёркиванием — '
            'опорные термины вопроса.')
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
            cap_pdf=78, cap_repo=58, chunk_words=70)
    print('файл:', mode, '| слов:', tot, '| из PDF:', pdf, f'({pdf/max(1,tot)*100:.0f}%)',
          '| из файла ответов:', rep, f'({rep/max(1,tot)*100:.0f}%)',
          '| часов:', round(tot / 115 / 60, 2))
    thin = [s for s in stats if s[1] < 300]
    print('вопросов < 300 слов:', len(thin), thin[:8])
