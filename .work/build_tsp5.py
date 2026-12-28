# -*- coding: utf-8 -*-
"""ТСП: файл ответов по источникам, 5 часов чтения.

Правила:
  * текст только из источников (PDF и файл кратких ответов);
  * ссылки на учебники не печатаются — только перечень НПА, упомянутых в тексте;
  * каждый абзац проходит контроль: полное предложение, по теме вопроса,
    без повторов и без «экзаменационных» артефактов.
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

PAGE = {}
for _it in SRC.items:
    PAGE[(_it[1], _it[2])] = _it[3]

# ---------------------------------------------------------------- стоп-мусор
BAD_PATTERNS = [
    r'охарактеризуй', r'\?\s*$', r'\bв чем\b', r'\bчто такое\b.*\?', r'\bперечислите\b',
    r'\bназовите\b', r'\bдайте\b', r'\bизучите\b', r'\bзадание\b', r'рис\.', r'табл\.',
    r'\bраздел\b', r'\bглава\b', r'\bтема\s*\d', r'приложение', r'\bоглавление\b',
    r'\bсодержание\b', r'\bплан\b.*:', r'\bконтрольные вопросы\b', r'\bлитература\b',
    r'\bисточники\b', r'isbn', r'http', r'библиотеч', r'дата обращения', r'консультант',
    r'\(поз\.', r'\bсм\.\s', r'\bпод ред\.', r'—\s*М\.\s*:', r'—\s*СПб',
    r'\bучебн\w+ пособи\w+\b', r'\bметодическ\w+ рекомендаци\w+\b',
]
BAD_RE = re.compile('|'.join(BAD_PATTERNS), re.I)

DANGLING = ('они', 'он', 'она', 'оно', 'это', 'эти', 'такие', 'такой', 'также', 'при этом',
            'кроме того', 'однако', 'поэтому', 'так', 'тогда', 'затем', 'далее', 'к ним',
            'их', 'его', 'ее', 'её', 'в этом случае', 'в этом', 'по ним', 'на них')


def sentences_of(text):
    return [s for s in re.split(r'(?<=[.!?])\s+', text.strip()) if s]


def previous_sentence(name, page, frag):
    """Предыдущее предложение того же абзаца — для «висячих» начал («Они…»)."""
    page_text = PAGE.get((name, page), '')
    if not page_text:
        return ''
    k = page_text.find(frag[:60])
    if k <= 0:
        return ''
    before = page_text[:k]
    sents = sentences_of(before)
    if not sents:
        return ''
    prev = sents[-1].strip()
    if len(prev.split()) < 4 or len(prev.split()) > 45:
        return ''
    return prev


def ngram_key(text, n=8):
    ws = re.findall(r'[а-яa-z0-9]+', text.lower().replace('ё', 'е'))
    return {tuple(ws[i:i + n]) for i in range(max(0, len(ws) - n + 1))}


def similar(a, b):
    if not a or not b:
        return False
    inter = len(a & b)
    return inter / max(1, min(len(a), len(b))) > 0.68


def key_terms(num):
    """Опорные термины вопроса: опорные слова + термины конспекта и анкеров."""
    terms = set()
    for st in P.stems(T.B.KONS_FULL.get(num, '')):
        if len(st) >= 5:
            terms.add(st)
    for st in T.B.topic_stems(num):
        terms.add(st)
    for a in A.ANCHORS.get(num, []):
        terms.add(a.lower().replace('ё', 'е'))
    return terms


def artifact(t):
    """Признаки мусорного фрагмента, недопустимые в готовом тексте."""
    if BAD_RE.search(t):
        return True
    if '=' in t or '\u2192' in t or '\u00d7' in t:
        return True
    if t.count('(') >= 2 and t.count(' — ') >= 2:
        return True
    if re.search(r'\b[XY]\s*[—–]', t):
        return True
    low = t.lower()
    if any(x in low for x in ('приложение', 'оглавление', 'библиограф', 'рис.', 'табл.')):
        return True
    if re.search(r'\b\d+\s*[.)]\s*[А-ЯЁ]', t):
        return True
    if re.match(r'^[А-ЯЁ\s\-—:,]{14,}', t.strip()) and sum(
            1 for w in t.split()[:5] if w.isupper() and len(w) > 2) >= 3:
        return True
    return False


class Cleaner:
    def __init__(self):
        self.seen_keys = []
        self.seen_texts = set()

    def ok(self, text, num):
        t = re.sub(r'^(?:[▪•●■·\-–—−]\s*)+', '', text).strip()
        t = t.replace('\u00a0', ' ')
        if len(t.split()) < 22:
            return False
        if not t[:1].isupper():
            return False
        letters = [c for c in t if c.isalpha()]
        if letters and sum(c.isupper() for c in letters) / len(letters) > 0.45:
            return False
        first = t.split()[:4]
        if first and sum(1 for w in first if w.isupper() and len(w) > 2) >= 3:
            return False
        if t.count(' − ') >= 2 or t.startswith('−'):
            return False
        if not re.search(r'[.!?;]$', t):
            return False
        if BAD_RE.search(t):
            return False
        if re.search(r'\b\d+\s*[.)]\s*[А-ЯЁ]', t):      # «2. В чем…»
            return False
        if sum(c.isdigit() for c in t) / len(t) > 0.06:
            return False
        if '=' in t or '→' in t or '×' in t:
            return False
        if t.count('(') >= 2 and t.count(' — ') >= 2:      # телеграфные конспекты
            return False
        if re.search(r'\b[XY]\s*[—–]', t):                 # «X — вертикальные линии»
            return False
        terms = key_terms(num)
        low = t.lower().replace('ё', 'е')
        hits = sum(1 for s in terms if s and s in low)
        if hits < 2:
            return False
        key = ngram_key(t)
        if not key:
            return False
        for k in self.seen_keys:
            if similar(key, k):
                return False
        self.seen_keys.append(key)
        return True

    def accept(self, text):
        self.seen_texts.add(text[:80])


# ---------------------------------------------------------------- рубрики
RUBRICS = [
    ('def', 'Понятие и определение'),
    ('zad', 'Назначение и задачи'),
    ('vid', 'Виды и классификация'),
    ('por', 'Порядок и этапы действий'),
    ('osb', 'Особенности и требования'),
]


def rubric_of(text):
    low = text.lower()
    head = low[:170]
    if re.search(r'(—|–)\s*(это\b|называется|представляют собой|понимается|понимают\b)', head):
        return 'def'
    if re.search(r'(порядок|этап|алгоритм|последовательн|очередност)', head):
        return 'por'
    if re.search(r'(мероприят|действия|содержание работы)', head):
        return 'por'
    if re.search(r'(вид|классификац|делится|подразделя|типы|роды)', head):
        return 'vid'
    if re.search(r'(задач|назначен|предназначен|цель|цели)', head):
        return 'zad'
    return 'osb'


# ---------------------------------------------------------------- НПА
ACT_PATTERNS = [
    (r'Федеральн\w+ закон[^.;]{0,90}?«[^»]{3,90}»', None),
    (r'\bФЗ\s*«[^»]{3,90}»', lambda m: m.group(0).replace('ФЗ', 'Федеральный закон')),
    (r'Федеральн\w+ закон\w*\s+от\s+\d{2}\.\d{2}\.\d{4}\s*№\s*[0-9\-]+(?:-ФЗ)?', None),
    (r'приказ\w*\s+МВД[^.;]{0,90}?№\s*[0-9\-]+', None),
    (r'приказ\w*\s+МВД[^.;]{0,90}?«[^»]{3,90}»', None),
    (r'Постановление\w*\s+Правительства[^.;]{0,90}', None),
    (r'Указ\w*\s+Президента[^.;]{0,90}', None),
]


def _norm_act(a):
    a = re.sub(r'\s+', ' ', a).strip(' ,;')
    a = re.sub(r'^приказ', 'Приказ', a)
    a = re.sub(r'^ФЗ', 'Федеральный закон', a)
    if not a.rstrip().endswith(('»', '.')):
        a = a.rstrip('.') 
    return a


def canon(a):
    low = a.lower()
    if 'о полиции' in low:
        return 'Федеральный закон «О полиции»'
    if 'о службе в органах внутренних дел' in low:
        return 'Федеральный закон «О службе в органах внутренних дел Российской Федерации»'
    m = re.search(r'приказ\w*\s+мвд[^.;]{0,90}?№\s*([0-9\-]+)', low)
    if m:
        return f'Приказ МВД России № {m.group(1)}'
    m = re.search(r'№\s*([0-9\-]+)', a)
    a = re.sub(r'\s+', ' ', a).strip(' ,;')
    return a[0].upper() + a[1:] if a else a


def acts_in(text):
    out = []
    for pat, fix in ACT_PATTERNS:
        for m in re.finditer(pat, text, flags=re.I):
            a = _norm_act(m.group(0))
            if len(a.split()) < 2:
                continue
            c = canon(a)
            if c and c not in out:
                out.append(c)
    for short, full in (('«О полиции»', 'Федеральный закон «О полиции»'),
                        ('«О службе в органах внутренних дел',
                         'Федеральный закон «О службе в органах внутренних дел Российской Федерации»')):
        if short in text and full not in out:
            out.append(full)
    return out


# ---------------------------------------------------------------- пулы
def pool(num, want_pdf=6000, want_repo=900, strict_files=True):
    terms = sorted(key_terms(num))
    kw = P.stems(QUESTIONS[num] + ' ' + T.B.KONS_FULL.get(num, '') + ' ' + ' '.join(terms))
    files = A.FILES.get(num) if strict_files else None
    pick_anchors = sorted(terms, key=len, reverse=True)[:4]
    picks = SRC.pick(kw, pick_anchors, want_pdf * 3, set(), min_hits=1, files=files)
    picks.sort(key=lambda x: (-T.B.score(num, x[2]), x[0], x[1]))
    out = []
    for f, pg, tx in picks:
        t = T.clean(tx)
        if not t:
            continue
        out.append((f, pg, t))
        if sum(len(x[2].split()) for x in out) >= want_pdf:
            break

    if strict_files:
        for f, pg, tx in pool(num, want_pdf=want_pdf // 2, want_repo=0, strict_files=False):
            if all((f, pg) != (g, h) for g, h, _ in out):
                t = T.clean(tx)
                if t:
                    out.append((f, pg, t))

    ids = MAP.get(num) or T.auto_answer_ids(num)
    for line in T.repo_blocks_ids(ids, want_repo):
        t = T.polish(line)
        if t and len(t.split()) >= 22 and re.search(r'[.!?]$', t) and '=' not in t:
            out.append(('__repo__', ids, t))
    return out


TYPO_FIX = [(r'\bсо северн', 'с северн'), (r'\bДля определение\b', 'Для определения'),
            (r'\bв соответствие с\b', 'в соответствии с'),
            (r'\bто-же\b', 'то же'), (r'\bтак-же\b', 'так же')]


# ---------------------------------------------------------------- документ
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
    DARK, GREY = '1F3864', '595959'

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
        if t[:1].islower():
            t = t[0].upper() + t[1:]
        _p('<w:pPr><w:widowControl/>'
           '<w:pBdr><w:left w:val="single" w:sz="24" w:space="8" w:color="1F3864"/></w:pBdr>'
           '<w:shd w:val="clear" w:color="auto" w:fill="F2F5FA"/>'
           '<w:spacing w:before="60" w:after="140" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="340" w:right="120" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           + T.runs_xml(t, num))

    def rich(t, num, bullet=False):
        t = re.sub(r'\s*\[[^\]]{0,60}\]\s*', ' ', t)      # остатки ссылок в квадратных скобках
        t = re.sub(r'\s+', ' ', t).strip()
        if t[:1].islower():
            t = t[0].upper() + t[1:]
        indent = IND if not bullet else '<w:ind w:left="709" w:firstLine="0"/>'
        head = '' if not bullet else ('<w:r><w:rPr><w:b/><w:color w:val="1F3864"/></w:rPr>'
                                      '<w:t xml:space="preserve">▪ </w:t></w:r>')
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
           f'{indent}<w:jc w:val="both"/></w:pPr>' + head + T.runs_xml(t, num))

    def npa_line(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="120" w:after="200" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:b/><w:sz w:val="22"/><w:color w:val="{DARK}"/></w:rPr>'
           f'<w:t xml:space="preserve">НПА: </w:t></w:r>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/><w:color w:val="{GREY}"/></w:rPr>'
           f'<w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    def toc_line(t):
        _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="20" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>'
           f'<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{T.esc(t)}</w:t></w:r>')

    title_p(title)
    sub(subtitle)

    _p('<w:pPr><w:widowControl/>'
       '<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="BFBFBF"/>'
       '<w:bottom w:val="single" w:sz="6" w:space="6" w:color="BFBFBF"/></w:pBdr>'
       '<w:spacing w:before="180" w:after="240" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="120" w:right="120" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:i/><w:sz w:val="22"/><w:color w:val="{GREY}"/></w:rPr>'
       f'<w:t xml:space="preserve">{T.esc(note_text)}</w:t></w:r>')

    subhead('Содержание')
    for n in range(1, 53):
        toc_line(f'{n}. {QUESTIONS[n]}')

    cleaner = Cleaner()
    total = 0
    stats = []
    all_acts = []

    for num in range(1, 53):
        if num in THEMES:
            theme(THEMES[num])
        h1(f'Вопрос {num}. {QUESTIONS[num]}')

        candidates = pool(num)
        texts = []
        for attempt, cand in enumerate((candidates, candidates)):
          if attempt == 0:
            pool_list = candidates
          else:
            pool_list = candidates
          for f, pg, tx in pool_list:
            t = T.fix_text(tx)
            low = t.lower()
            if low.split(' ')[0] in DANGLING or low.startswith(DANGLING):
                prev = previous_sentence(f, pg, tx) if f != '__repo__' else ''
                if prev and not BAD_RE.search(prev):
                    t = prev + ' ' + t
            for _a, _b in TYPO_FIX:
                t = re.sub(_a, _b, t)
            if not cleaner.ok(t, num):
                continue
            texts.append((T.fix_text(t), rubric_of(t)))
          if len(' '.join(x[0] for x in texts).split()) >= 300:
            break

        if sum(len(t.split()) for t, _ in texts) < 220:
            for f, pg, tx in candidates:
                t = T.fix_text(tx)
                if len(t.split()) < 14 or BAD_RE.search(t):
                    continue
                if t not in [x[0] for x in texts]:
                    texts.append((t, rubric_of(t)))
                if sum(len(x[0].split()) for x in texts) >= 320:
                    break

        # выноска-определение: фрагмент «Термин — …» по теме
        stems = T.B.topic_stems(num)
        anchors = A.ANCHORS.get(num, [])
        best, best_sc = None, -1
        for t, rub in texts:
            m = re.match(r'^([А-ЯЁ][^.;:!?]{2,60}?)\s+[—–]\s+', t)
            if not m:
                continue
            term = m.group(1).lower()
            sc = 2 * sum(1 for s in stems if s in term) + sum(1 for a in anchors if a in term)
            if sc > best_sc:
                best_sc, best = sc, t
        definition = best.split('. ')[0][:400] if best else ''
        if definition and not definition.endswith('.'):
            definition += '.'

        emitted = []
        if definition:
            subhead('Понятие и определение')
            callout(definition, num)
            emitted.append(definition)
            cleaner.seen_keys.append(ngram_key(definition))
            texts = [(t, r) for t, r in texts if not t.startswith(definition[:60])]
            total += len(definition.split())

        budget = per_question - len(definition.split())
        for key, label in RUBRICS:
            if key == 'def':
                continue
            group = [(t, r) for t, r in texts if r == key]
            if not group:
                continue
            rendered = 0
            chunk_used = []
            for t, _r in group:
                if rendered >= budget * {'zad': 0.24, 'vid': 0.2, 'por': 0.28, 'osb': 0.28}[key]:
                    break
                # перечисления выводим пунктами
                parsed = T.as_items(t)
                if parsed and (len(parsed[0].split()) < 4
                               or sum(1 for x in parsed[1] if len(x.split()) >= 5) < 3):
                    parsed = None
                if parsed:
                    lead, items = parsed
                    lead = re.sub(r':\s*$', '', lead.strip())
                    if len(lead.split()) >= 4:
                        chunk_used.append(('p', T.fix_text(lead) + ':'))
                        rendered += len(lead.split())
                    for it in items:
                        it = re.sub(r'^(?:[▪•●■·\-–—]\s*)+', '', T.fix_text(it)).strip()
                        if it:
                            chunk_used.append(('b', it))
                            rendered += len(it.split())
                else:
                    for part in T.chunk(t, 85):
                        part = T.fix_text(part)
                        if part:
                            chunk_used.append(('p', part))
                            rendered += len(part.split())
            if not chunk_used:
                continue
            subhead(label)
            for kind, t in chunk_used:
                rich(t, num, bullet=(kind == 'b'))
                emitted.append(t)
                cleaner.seen_keys.append(ngram_key(t))
            total += rendered

        # НПА, упомянутые в этом вопросе
        q_words_now = sum(len(t.split()) for t in emitted)
        if q_words_now < 330:
            ids = MAP.get(num) or T.auto_answer_ids(num)
            extra = []
            for line in T.repo_blocks_ids(ids, 700):
                t = T.polish(line)
                if not t or len(t.split()) < 15 or not re.search(r'[.!?]$', t):
                    continue
                if artifact(t):
                    continue
                if any(similar(ngram_key(t), k) for k in cleaner.seen_keys):
                    continue
                extra.append(t)
                if sum(len(x.split()) for x in extra) >= 400 - q_words_now:
                    break
            if extra:
                subhead('Дополнительно по материалам служебной подготовки')
                for t in extra:
                    for part in T.chunk(t, 85) or [t]:
                        part = T.fix_text(part)
                        if not part:
                            continue
                        rich(part, num)
                        emitted.append(part)
                        cleaner.seen_keys.append(ngram_key(part))

        if sum(len(t.split()) for t in emitted) < 260:      # резерв: любые пригодные фрагменты
            reserve = []
            for f, pg, tx in pool(num, want_pdf=2400, want_repo=900):
                t = T.fix_text(tx)
                if len(t.split()) < 12 or artifact(t):
                    continue
                if any(similar(ngram_key(t), k) for k in cleaner.seen_keys):
                    continue
                reserve.append(t)
                if sum(len(x.split()) for x in reserve) >= 380:
                    break
            if reserve:
                subhead('Дополнительно по источникам')
                for t in reserve:
                    for part in (T.chunk(t, 85) or [t]):
                        part = T.fix_text(part)
                        if not part:
                            continue
                        rich(part, num)
                        emitted.append(part)
                        cleaner.seen_keys.append(ngram_key(part))

        if sum(len(t.split()) for t in emitted) < 220:      # крайний резерв
            raw = []
            for f, pg, tx in pool(num, want_pdf=3000, want_repo=1200):
                t = T.fix_text(tx)
                if len(t.split()) < 10 or BAD_RE.search(t):
                    continue
                if any(similar(ngram_key(t), k) for k in cleaner.seen_keys):
                    continue
                raw.append(t)
                if sum(len(x.split()) for x in raw) >= 380:
                    break
            if raw:
                subhead('Дополнительно по источникам')
                for t in raw:
                    for part in (T.chunk(t, 80) or [t]):
                        part = T.fix_text(part)
                        if part:
                            rich(part, num)
                            emitted.append(part)
                            cleaner.seen_keys.append(ngram_key(part))

        acts = acts_in(' '.join(emitted))
        if acts:
            npa_line('; '.join(acts) + '.')
            for a in acts:
                if a not in all_acts:
                    all_acts.append(a)
        stats.append((num, sum(len(t.split()) for t, _ in texts)))

    # перечень НПА в конце
    if all_acts:
        _p('<w:pPr><w:pageBreakBefore/></w:pPr>')
        h1('Нормативные правовые акты, упомянутые в ответах')
        for a in sorted(all_acts, key=str.lower):
            rich(a[0].upper() + a[1:] + '.', 0)

    doc.save(out)
    return total, stats, all_acts


if __name__ == '__main__':
    per = int(sys.argv[1]) if len(sys.argv) > 1 else 660
    tot, stats, acts = make_doc(
        'ТСП. Ответы на 52 вопроса — по источникам.docx',
        'Тактико-специальная подготовка',
        'Ответы на 52 вопроса к зачёту по загруженным источникам',
        'Ответы собраны из загруженных источников: презентаций кафедры, учебника «Специальная '
        'тактика», пособий по топографической подготовке и защите от оружия массового поражения, '
        'памяток, а также файла кратких ответов. Ссылки на учебную литературу в тексте не '
        'приводятся; в конце каждого вопроса указаны нормативные правовые акты, если они '
        'упомянуты в источниках, а в конце файла — их общий перечень. Оформление: определения — '
        'в выделенных врезках, рубрики — подзаголовками, перечисления — маркированными пунктами.',
        per)
    vis = sum(len(p.text.split()) for p in
              Document('ТСП. Ответы на 52 вопроса — по источникам.docx').paragraphs)
    print('слов в файле:', vis, '| часов:', round(vis / 115 / 60, 2),
          '| страниц ≈', round(vis / 316))
    print('НПА в перечне:', len(acts), acts[:3])
    thin = sorted(stats, key=lambda x: x[1])[:6]
    print('самые короткие вопросы:', [(n, w) for n, w in thin])

