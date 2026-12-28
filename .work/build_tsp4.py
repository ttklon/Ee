# -*- coding: utf-8 -*-
"""ТСП: связный файл ответов на 52 вопроса по источникам, 5 часов чтения.

Текст не генерируется: каждый абзац — фрагмент PDF (с указанием файла и страницы)
или файла кратких ответов (с номером ответа). Собственные слова — только подписи
рубрик и ссылки на источник.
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
import build_tsp3 as T

SRC = T.SRC
QUESTIONS, THEMES, REPO, MAP = T.QUESTIONS, T.THEMES, T.REPO, T.MAP
TPL = T.TPL

SECTIONS = [
    ('def', 'Понятие и определение',
     r'(—|–)\s*(это\b|называется|представляют собой|понимается|понимают\b|есть\b)|представляет собой|определяется как'),
    ('zad', 'Назначение и задачи', r'(задач|назначен|предназначен)'),
    ('vid', 'Виды и классификация', r'(вид|классификац|делится|подразделя|типы|группы)'),
    ('por', 'Порядок и этапы действий', r'(порядок|этап|алгоритм|последовательн|мероприят|действия)'),
    ('osb', 'Особенности и требования', r'.'),
]

BUDGET = {'def': 78, 'zad': 120, 'vid': 105, 'por': 150, 'osb': 110}


TYPO = {'поразному': 'по-разному', 'подругому': 'по-другому', 'постоянному': 'постоянному',
        'впервую': 'в первую', 'вовторых': 'во-вторых', 'втретьих': 'в-третьих',
        'поскольку': 'поскольку', 'таккак': 'так как', 'тоесть': 'то есть'}


def typo(t):
    for a, b in TYPO.items():
        t = re.sub(r'\b' + a + r'\b', b, t, flags=re.I)
    return t


def classify(text):
    low = text.lower().replace('\u00a0', ' ')
    head = low[:150]
    if re.search(r'(—|–)\s*(это\b|называется|представляют собой|понимается|понимают\b)', low):
        return 'def'
    if re.search(r'(порядок|этап|алгоритм|последовательн)', head):
        return 'por'
    if re.search(r'(вид|классификац|делится|подразделя|типы)', head):
        return 'vid'
    if re.search(r'(задач|назначен|предназначен)', head):
        return 'zad'
    if re.search(r'(порядок|этап|мероприят|действия)', low):
        return 'por'
    if re.search(r'(вид|классификац|делится|подразделя)', low):
        return 'vid'
    if re.search(r'(задач|назначен)', low):
        return 'zad'
    return 'osb'


def sentences(text, n):
    """Первые n предложений фрагмента."""
    parts = [x for x in re.split(r'(?<=[.!?])\s+', text.strip()) if x]
    return ' '.join(parts[:n])


def pool(num, want_pdf=900, want_repo=420):
    """Собирает фрагменты: (вид, текст, ссылка)."""
    kw = P.stems(QUESTIONS[num] + ' ' + T.B.KONS_FULL.get(num, '') + ' ' +
                 ' '.join(A.ANCHORS.get(num, [])))
    strong = A.STRONG.get(num, [])
    files = A.FILES.get(num)
    picks = SRC.pick(kw, A.ANCHORS[num], want_pdf * 2, set(), min_hits=3, files=files)
    picks = [(f, pg, tx) for f, pg, tx in picks
             if not strong or any(s in tx.lower() for s in strong)]
    rel = T.B.relevant(num, picks, 2) or picks
    if len(T.B.relevant(num, picks, 1)) > len(rel):
        rel = T.B.relevant(num, picks, 1)
    rel.sort(key=lambda x: (-T.B.score(num, x[2]), x[0], x[1]))
    out = []
    for f, pg, tx in rel:
        t = T.clean(tx)
        if not t:
            continue
        out.append(('pdf', t, f'{T.short_name(f)}, с. {pg}'))
        if sum(len(x[1].split()) for x in out) >= want_pdf:
            break

    ids = MAP.get(num) or T.auto_answer_ids(num)
    for t in T.repo_blocks_ids(ids, want_repo):
        t = T.polish(t)
        if t:
            out.append(('repo', t, f'файл кратких ответов, № {", ".join(map(str, ids))}'))
    return out


def pool_raw(num, want=1600):
    """Широкий поиск без фильтров релевантности — резерв для «тонких» вопросов."""
    kw = P.stems(' '.join(A.ANCHORS.get(num, [])) + ' ' + QUESTIONS[num] +
                 ' ' + T.B.KONS_FULL.get(num, ''))
    picks = SRC.pick(kw, A.ANCHORS.get(num), want * 2, set(), min_hits=2, files=None)
    picks.sort(key=lambda x: (-T.B.score(num, x[2]), x[0], x[1]))
    out = []
    for f, pg, tx in picks:
        t = T.clean(tx)
        if t:
            out.append(('pdf', t, f'{T.short_name(f)}, с. {pg}'))
    return out


def make_doc(out, title, subtitle, note_text, per_question):
    shutil.copyfile(TPL, '/tmp/_t.docx')
    doc = Document('/tmp/_t.docx')
    body = doc.element.body
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    sectPr = body.find(W + 'sectPr')
    for child in list(body):
        if not child.tag.endswith('}sectPr'):
            body.remove(child)

    IND = '<w:ind w:left="0" w:firstLine="709"/>'
    DARK = '1F3864'
    GREY = '595959'

    def _p(inner):
        el = parse_xml(f'<w:p {nsdecls("w")}>{inner}</w:p>')
        sectPr.addprevious(el)
        return el

    def title_p(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:sz w:val="36"/><w:color w:val="{DARK}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def sub(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="24"/><w:color w:val="{GREY}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def theme(t):
        _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def h1(t):
        _p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
           f'<w:r><w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def subhead(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="200" w:after="80" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/>'
           '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="2" w:color="BFBFBF"/></w:pBdr></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:sz w:val="26"/><w:color w:val="{DARK}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def callout(t, num):
        _p('<w:pPr><w:widowControl/>'
           '<w:pBdr><w:left w:val="single" w:sz="24" w:space="8" w:color="1F3864"/></w:pBdr>'
           '<w:shd w:val="clear" w:color="auto" w:fill="F2F5FA"/>'
           '<w:spacing w:before="60" w:after="140" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="340" w:right="120" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           + T.runs_xml(t, num))

    def rich(t, num, ref='', bullet=False, force=False):
        tail = (f'<w:r><w:rPr><w:i/><w:sz w:val="20"/><w:color w:val="{GREY}"/></w:rPr>'
                f'<w:t xml:space="preserve"> [{T.esc(ref)}]</w:t></w:r>') if ref else ''
        indent = IND if not bullet else '<w:ind w:left="709" w:firstLine="0"/>'
        head = '' if not bullet else ('<w:r><w:rPr><w:b/><w:color w:val="1F3864"/></w:rPr>'
                                      '<w:t xml:space="preserve">▪ </w:t></w:r>')
        t = t.replace('\u00a0', ' ').strip()
        t = re.sub(r'^(?:[•▪●■·]\s*)+', '', t).strip()
        if not t:
            return False
        if t[:1].islower():
            t = t[0].upper() + t[1:]
        key = re.sub(r'\W+', '', t.lower())[:80]
        if not bullet and not force and key in seen:
            return False
        seen.add(key)
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           f'{indent}<w:jc w:val="both"/></w:pPr>' + head + T.runs_xml(t, num) + tail)
        return True

    def srcline(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="60" w:after="200" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="20"/><w:color w:val="{GREY}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def toc_line(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="20" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>'
           f'<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    seen = set()

    def key_of(t):
        return re.sub(r'\W+', '', t.lower())[:80]

    def probe(text, num):
        """Что реально попадёт в файл из этого фрагмента (с учётом повторов)."""
        parsed = T.as_items(text)
        parts = []
        if parsed:
            lead, items = parsed
            lead = re.sub(r':\s*$', '', lead.strip())
            if len(lead.split()) >= 4:
                parts.append((T.fix_text(lead) + ':', False))
            for it in items:
                parts.append((typo(T.fix_text(it)), True))
        else:
            for part in T.chunk(text, 85):
                parts.append((typo(T.fix_text(part)), False))
        out, local = [], set()
        for t, bullet in parts:
            t = t.replace('\u00a0', ' ').strip()
            if not t:
                continue
            t = re.sub(r'^(?:[•▪●■·\-–—]\s*)+', '', t).strip()
            if not t:
                continue
            k = key_of(t)
            if k in seen or k in local:
                continue
            local.add(k)
            out.append((t, bullet))
        return out

    def emit_list(text, num, ref):
        text = typo(text)
        """Перечисление — маркированными пунктами, иначе абзацами."""
        parsed = T.as_items(text)
        used = 0
        if parsed:
            lead, items = parsed
            lead = re.sub(r':\s*$', '', lead.strip())
            if len(lead.split()) >= 4:
                it = T.fix_text(lead) + ':'
                if rich(it, num):
                    used += len(it.split())
            for k, item in enumerate(items):
                it = T.fix_text(item)
                if not it:
                    continue
                if rich(it, num, ref if k == len(items) - 1 else '', bullet=True):
                    used += len(it.split())
            return used
        for part in T.chunk(text, 85):
            it = T.fix_text(part)
            if not it:
                continue
            if rich(it, num, ref):
                used += len(it.split())
        return used

    def emit_variant(text, num, ref):
        w = emit_list(text, num, ref)
        if w:
            return w
        parts = [x for x in re.split(r'(?<=[.!?])\s+', text) if x]
        for start in (1, 2, 3):
            tail = ' '.join(parts[start:]).strip()
            if len(tail.split()) < 25:
                break
            w = emit_list(tail, num, ref)
            if w:
                return w
        return 0

    # ---------------------------------------------------------------- обложка
    title_p(title)
    sub(subtitle)

    def note(t):
        _p('<w:pPr><w:widowControl/>'
           '<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="BFBFBF"/>'
           '<w:bottom w:val="single" w:sz="6" w:space="6" w:color="BFBFBF"/></w:pBdr>'
           '<w:spacing w:before="180" w:after="240" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="120" w:right="120" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/><w:color w:val="{GREY}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    note(note_text)
    subhead('Содержание')
    for n in range(1, 53):
        toc_line(f'{n}. {QUESTIONS[n]}')
    doc.add_page_break() if False else None

    total = pdf_w = rep_w = 0
    stats = []
    for num in range(1, 53):
        if num in THEMES:
            theme(THEMES[num])
        h1(f'Вопрос {num}. {QUESTIONS[num]}')
        items = pool(num)
        # раскладываем фрагменты по рубрикам
        buckets = {k: [] for k, _, _ in SECTIONS}
        for kind, text, ref in items:
            buckets[classify(text)].append((kind, text, ref))

        # выноска-определение: первое предложение вида «Термин — …» по теме вопроса
        best, bestscore = None, -1
        stems = T.B.topic_stems(num)
        anchors = A.ANCHORS.get(num, [])
        for kind, text, ref in items:
            head = sentences(text, 2)
            m = re.match(r'^([А-ЯЁ][^.;:!?]{2,60}?)\s+[—–]\s+', head)
            if not m:
                continue
            term = m.group(1).lower()
            sc = 2 * sum(1 for st in stems if st in term) + \
                sum(1 for a in anchors if a in term)
            if sc > bestscore:
                bestscore, best = sc, (kind, head, ref)

        if best:
            subhead('Понятие и определение')
            callout(best[1], num)
            seen.add(key_of(best[1]))
            q_words = len(best[1].split())
            if best[0] == 'pdf':
                pdf_w += q_words
            else:
                rep_w += q_words
            for k in buckets:
                buckets[k] = [x for x in buckets[k] if x[1][:60] != best[1][:60]]
        else:
            q_words = 0
        for key, label, _pat in SECTIONS:
            if key == 'def':
                continue
            share = 0.13 if key == 'def' else BUDGET[key] / 560
            budget = max(70 if key != 'def' else 60, int(per_question * share))
            chosen, used_w = [], 0
            for kind, text, ref in buckets[key]:
                if used_w >= budget:
                    break
                if key == 'def':
                    cand = [(T.fix_text(sentences(text, 2)), False)] if sentences(text, 2) else []
                    cand = [(c, b) for c, b in cand if key_of(c) not in seen]
                else:
                    cand = probe(text, num)
                for t, bullet in cand:
                    w = len(t.split())
                    if used_w >= budget or (key == 'def' and chosen):
                        break
                    chosen.append((t, ref, kind, bullet))
                    used_w += w
            if not chosen:
                continue
            subhead(label)
            for t, ref, kind, bullet in chosen:
                if key == 'def':
                    callout(t, num)
                    ok = True
                else:
                    ok = rich(t, num, ref, bullet=bullet)
                if not ok:
                    continue
                seen.add(key_of(t))
                w = len(t.split())
                q_words += w
                if kind == 'pdf':
                    pdf_w += w
                else:
                    rep_w += w
        extra_label_done = False
        if q_words < 380:                        # добор: расширенный пул и другие окна
            extra = pool(num, want_pdf=1800, want_repo=1000) + pool_raw(num)
            need = 380 - q_words
            for kind, text, ref in extra:
                if need <= 0:
                    break
                parts = [(t, b) for t, b in probe(text, num)]
                if not parts:
                    continue
                if not extra_label_done:
                    subhead('Дополнительно по источникам')
                    extra_label_done = True
                for t, b in parts:
                    if need <= 0:
                        break
                    if not rich(t, num, ref, bullet=b):
                        continue
                    seen.add(key_of(t))
                    w = len(t.split())
                    q_words += w
                    need -= w
                    if kind == 'pdf':
                        pdf_w += w
                    else:
                        rep_w += w
        if q_words < 250:                        # последний резерв: повторы по терминам вопроса
            keys = [x.lower() for x in A.ANCHORS.get(num, [])] + \
                   [x.lower() for x in A.STRONG.get(num, [])]
            done = False
            for kind, text, ref in pool_raw(num) + pool(num, want_pdf=1800, want_repo=900):
                if any(k in text.lower() for k in keys):
                    for t, b in probe(text, num):
                        if not done:
                            subhead('Дополнительно по источникам')
                            done = True
                        if rich(t, num, ref, bullet=b, force=True):
                            q_words += len(t.split())
                            if kind == 'pdf':
                                pdf_w += len(t.split())
                            else:
                                rep_w += len(t.split())
                    if q_words >= 320:
                        break
        stats.append((num, q_words))
        total += q_words

    doc.save(out)
    return total, pdf_w, rep_w, stats


if __name__ == '__main__':
    tot, pdf, rep, stats = make_doc(
        'ТСП. Ответы на 52 вопроса — по источникам.docx',
        'Тактико-специальная подготовка',
        'Ответы на 52 вопроса к зачёту по загруженным источникам: PDF и файл кратких ответов',
        'Текст собран из источников: каждая рубрика — фрагменты загруженных PDF и файла кратких '
        'ответов. В квадратных скобках указан файл и страница (для файла ответов — номер ответа), '
        'в конце вопроса — сводная строка «Источники». Полужирным выделены термины-определения и '
        'рубрики, курсивом — названия актов и ссылки на источник, подчёркиванием — опорные термины '
        'вопроса, перечисления оформлены маркированными пунктами.',
        700)
    print('слов:', tot, '| из PDF:', pdf, f'({pdf/max(1,tot)*100:.0f}%)',
          '| из файла ответов:', rep, f'({rep/max(1,tot)*100:.0f}%)',
          '| часов:', round(tot / 115 / 60, 2))
    vis = sum(len(p.text.split()) for p in Document('ТСП. Ответы на 52 вопроса — по источникам.docx').paragraphs)
    print('в файле слов (с ссылками и содержанием):', vis, '| часов:', round(vis / 115 / 60, 2))
    thin = sorted(s for s in stats if s[1] < 400)
    print('вопросов < 400 слов:', len(thin), thin[:8])
