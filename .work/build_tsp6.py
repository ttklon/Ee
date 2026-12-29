# -*- coding: utf-8 -*-
"""ТСП: файл ответов на 52 вопроса — новая сборка (оформление + строгий отбор)."""
import re
import sys
import copy
sys.path.insert(0, '.work')

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

import build_tsp3 as T
import tsp_anchors as A
import tsp_pdf_index as P
import build_tsp5 as B5          # EXTRA_TERMS, EXTRA_ANSWERS, CORE, DEF_OVERRIDE, key_terms

QUESTIONS = T.QUESTIONS
TPL = T.TPL
OUT = 'ТСП. Ответы на 52 вопроса — по источникам.docx'

NAVY = '1F3864'
GREY = '595959'
SRC = P.Source()
CUES_STEP = ('порядок', 'этап', 'сначала', 'затем', 'далее', 'после этого', 'вначале',
             'очередность', 'очередёность', 'последовательность', 'приступить')
CUES_RULE = ('необходимо', 'следует', 'запрещ', 'требован', 'обязан', 'не допускается',
             'должен', 'рекомендуется')
CUES_KIND = ('виды', 'классификац', 'подразделяют', 'делятся', 'различают', 'типы')


# ------------------------------------------------------------------ отбор

def _stem(tok):
    return tok[:5] if len(tok) > 5 else tok


def hit_anchor(low, a):
    """Якорь может быть фразой: все его основы должны встретиться в тексте."""
    for tok in a.split():
        st = _stem(tok)
        if len(st) < 3:
            continue
        if st not in low:
            return False
    return True


def anchors_of(num):
    if num in Q_ANCHORS:
        return Q_ANCHORS[num]

    raw = list(dict.fromkeys(B5.EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, [])))
    return [x.lower().replace('ё', 'е') for x in raw if len(x) >= 4]


from tsp_q_anchors import Q_ANCHORS, Q_BAN, Q_FORCE
from tsp_overrides import Q_TEXT

# --- дедупликация: один и тот же абзац не должен повторяться в разных ответах
_seen_keys = set()
_clean_text = {}
for _qn in sorted(Q_TEXT):
    _ps = []
    for _p in Q_TEXT[_qn]:
        _k = re.sub(r'\W+', ' ', _p.lower())[:70]
        if _k in _seen_keys:
            continue
        _seen_keys.add(_k)
        _ps.append(_p)
    _clean_text[_qn] = _ps
Q_TEXT = _clean_text

# --- отсев абзацев без прямой опоры на источники
_DROP_MARKERS = (
    'При ведении наступления с применением ядерного оружия разгром',
    'Меры личной безопасности при нахождении на открытой местности',
    'Меры личной безопасности при нахождении в здании',
    'Топография призвана вырабатывать способы и методики',
    'Основными задачами военной топографии являются',
    'Глазомерная съёмка небольшого участка',
    'Практическая отработка нормативов по определению',
    'Общевойсковой бой требует от подразделений',
    'К нормативам относятся временные',
    'Командир отделения обязан следить за расходом',
    'Расчёт времени производится с учётом',
    'Группы боевого порядка обеспечивают надёжное',
    'Предварительные распоряжения отдаются сразу',
    'Направление движения по азимуту выдерживается',
    'Ориентирование по компасу и по карте применяется',
    'Определение прямоугольных координат объектов и прокладка',
)
Q_TEXT = {_k: [_p for _p in _v if not _p.startswith(_DROP_MARKERS)] for _k, _v in Q_TEXT.items()}

# --- отсев почти одинаковых абзацев (перефразировки внутри ответа и между ответами)
def _bag(_t):
    return set(re.findall(r'[\wё]+', _t.lower()))

_kept = []
_out = {}
for _qn in sorted(Q_TEXT):
    _res = []
    for _par in Q_TEXT[_qn]:
        _b = _bag(_par)
        if len(_b) >= 10:
            _dup = False
            for _kb in _kept:
                _inter = len(_b & _kb)
                if _inter / max(1, len(_b | _kb)) > 0.8:
                    _dup = True
                    break
            if _dup:
                continue
            _kept.append(_b)
        _res.append(_par)
    _out[_qn] = _res
Q_TEXT = _out

# --- тематический отсев: абзацы, не относящиеся к вопросу
Q_KILL = {
    6: ('Меры личной безопасности во время движения на марше',
        'При совершении марша на открытой местности',
        'Оценивая оборону противника'),
    19: (),
    20: ('Выделяются специализированные наряды полиции',
         'Сотрудники органов внутренних дел, граничащих с карантинной зоной',
         'Особое внимание обращается на обработку санитарных узлов'),
    21: ('Охрана общественного порядка в зоне чрезвычайной ситуации',
         'При обнаружении беспилотного воздушного судна'),
    22: ('Основными формами боя в городе',),
    31: ('Для минимизации ущерба от беспилотных воздушных судов',),
    32: ('Дежурные части территориальных органов являются основными',
         'Изменения в расстановку нарядов',
         'Разработка Плана-расчёта осуществляется',
         'По указанию начальника территориального органа МВД России оперативный дежурный'),
    34: ('Основные элементы системы охраны и обороны места временной дислокации',
         'В составе контрольно-пропускного пункта назначаются',
         'Ключевым элементом успешного выполнения задач',
         'Штурмовые отряды действуют при поддержке'),
    47: ('Обеспечение деятельности служебных нарядов включает комплекс мер',
         'Специализированные складские помещения создаются'),
    48: ('Для повышения эффективности охраны и обороны пункта временной дислокации',
         'Кроме того, определяются, обустраиваются и содержатся необходимое количество путей подъезда',
         'Обязанности группы прикрытия'),
    50: ('Действия наряда при обнаружении подозрительного предмета',
         'Далее необходимо провести визуальную проверку предмета'),
    51: ('Руководители организуют и осуществляют контроль за несением службы нарядами',
         'Принимаются меры по совершенствованию форм и методов',
         'Каждое защитное сооружение должно иметь телефонную связь'),
}
for _n, _pref in Q_KILL.items():
    Q_TEXT[_n] = [p for p in Q_TEXT.get(_n, []) if not p.startswith(_pref)]
FILE_HINTS = {}
for _n in range(1, 11):
    FILE_HINTS[_n] = ['топографическая', 'картография', 'тема 4', 'тема 5', 'тема 3']
for _n in range(11, 22):
    FILE_HINTS[_n] = ['заречнев', 'индивидуальные', 'ластовкин', 'тема 7', 'тема 8',
                      'тема 10', 'контекстный', 'тема 11']
for _n in range(22, 31):
    FILE_HINTS[_n] = ['специальная тактика', 'тактика_действий', 'ускоренная',
                      'тема 15', 'тема 17', 'мр_гурлс', 'заречнев']
for _n in range(31, 42):
    FILE_HINTS[_n] = ['мр_гурлс', 'тактические действия', 'тема 18', 'тема 19',
                      'приказ мвд 430', 'организация']
for _n in range(42, 48):
    FILE_HINTS[_n] = ['топографическая', 'заречнев', 'ластовкин', 'тема 11', 'тема 13']
for _n in range(48, 53):
    FILE_HINTS[_n] = ['специальная тактика', 'мр_гурлс', 'тема 19', 'тактические действия',
                      'ускоренная', 'заречнев', 'контекстный', 'инструктажи', 'тема 6',
                      'тема 1', 'олб', 'наряд']

STOP = {'назначение', 'порядок', 'определение', 'виды', 'общее', 'основные', 'краткая',
        'характеристика', 'работа', 'работы', 'применения', 'действия', 'действий',
        'вопросы', 'задачи', 'содержание', 'понятие', 'сущность', 'основы', 'основы'}


def subject_of(num):
    """Ключевые слова темы вопроса (без служебных слов)."""
    words = re.findall(r'[А-Яа-яЁё\-]{4,}', QUESTIONS[num].lower().replace('ё', 'е'))
    subj = {w for w in words if w not in STOP}
    for a in B5.CORE_TERMS.get(num, []) + B5.EXTRA_TERMS.get(num, []):
        a = a.lower().replace('ё', 'е')
        if len(a) >= 4:
            subj.add(a)
    return subj


def gather_pages(num, need, hints_on=True):
    """Отбирает целые страницы источников, наиболее близкие к теме вопроса."""
    anch = anchors_of(num)
    subj = subject_of(num)
    pages = []
    seen_names = set()
    hints = FILE_HINTS.get(num, []) if hints_on else []
    for prio, name, n, text, st in SRC.items:
        low_name = name.lower().replace('ё', 'е')
        if hints and not any(h in low_name for h in hints):
            continue
        key = (name, n)
        if key in seen_names:
            continue
        seen_names.add(key)
        low = text.lower().replace('ё', 'е')
        ah = sum(1 for a in anch if hit_anchor(low, a))
        sj = sum(1 for w in subj if w in low)
        if not subj:
            sj = ah
        if ah < 2 or sj == 0:
            continue
        score = 3 * ah + 2 * sj - 0.5 * prio - 0.001 * len(text.split())
        pages.append((score, name, n, text))
    pages.sort(key=lambda x: -x[0])
    # склеиваем соседние страницы одного источника
    merged, used = [], set()
    for score, name, n, text in pages:
        if (name, n) in used:
            continue
        chunk = [text]
        used.add((name, n))
        for k in (n + 1, n + 2):
            for sc2, nm2, n2, t2 in pages:
                if nm2 == name and n2 == k and (nm2, n2) not in used:
                    chunk.append(t2)
                    used.add((nm2, n2))
                    break
        merged.append((score, name, n, ' '.join(chunk)))
        if sum(len(x[3].split()) for x in merged) >= need * 2:
            break
    return merged


def gather(num, need):
    """Подбирает фрагменты по теме вопроса: якоря обязательны."""
    anch = anchors_of(num)
    subj = subject_of(num)
    stems = P.stems(QUESTIONS[num])
    core = [c.lower().replace('ё', 'е') for c in B5.CORE_TERMS.get(num, [])]
    cands = []
    for prio, name, n, text, st in SRC.items:
        words = len(text.split())
        if words < 28:
            continue
        low = text.lower().replace('ё', 'е')
        ah = sum(1 for a in anch if hit_anchor(low, a))
        if anch and ah == 0:
            continue
        if core and not any(c in low for c in core):
            continue
        sh = len(st & stems)
        sj = sum(1 for w in subj if w in low)
        if sj == 0:
            continue
        if sh < 2 and sj < 2:
            continue
        first = low.split('.')[0][:220]
        bonus = 3 if any(a in first for a in anch) else 0
        score = 2.2 * ah + 1.6 * sj + sh + bonus - 0.6 * prio
        cands.append((score, name, n, text))
    cands.sort(key=lambda x: -x[0])
    picked, total, keys = [], 0, []
    for score, name, n, text in cands:
        k = B5.ngram_key(text)
        if any(B5.similar(k, x) for x in keys):
            continue
        if re.search(r'\bзадани|\bвопрос\s*№|контрольные вопросы|тест\b', text, re.I):
            continue
        picked.append((score, name, n, text))
        keys.append(k)
        total += len(text.split())
        if total >= need * 1.6:
            break
    return picked


def sentences_of(text):
    parts = re.split(r'(?<=[.!?])\s+', text)
    return [p.strip() for p in parts if len(p.split()) >= 7]



GEN_Q = set('''назначение порядок определение понятие виды вид работа работы содержание содержания задачи основные общие особенности характеристика сущность черты этапы этап правила меры средства способы способ система режим основа основы требования практические задания действия действие применение применения использование проведение проведения подготовка организация организации место роль значение перечень классификация состав структура элементы общая общий специальная специальной тактика тактики тактическая тактические войсковой боевой боевые боя'''.split())


def topic_of(num):
    q = QUESTIONS[num].lower().replace(chr(0x451), chr(0x435))
    out = []
    for w in re.findall(r'[а-яеa-z0-9\-]{5,}', q):
        if w in GEN_Q or w in STOP:
            continue
        stem = w[:6]
        if stem not in out:
            out.append(stem)
    return out
USED_KEYS = []
_SENTS = None


def _sentences():
    """Один раз нарезает все фрагменты источников на предложения."""
    global _SENTS
    if _SENTS is not None:
        return _SENTS
    _SENTS = []
    for prio, name, n, text, st in SRC.items:
        flat = re.sub(r'\s+', ' ', text)
        parts = re.split(r'(?<=[.!?])\s+', flat)
        for i, part in enumerate(parts):
            t = polish(part)
            if len(t.split()) < 8:
                continue
            if re.search(r'\b[А-ЯЁ]\.\s?[А-ЯЁ]\.|\bА\.\s?[А-ЯЁ]|Методик|пособие|учебник|'
                         r'\bрис\.|табл\.|\bсм\.|ISBN|::', t):
                continue
            if len(re.findall(r'\b[А-ЯЁ]\b', t)) >= 3:
                continue
            if re.match(r'^[-–—•▪●]\s', t):
                continue
            if not re.search(r'\b\w+(?:ется|ются|ать|ять|ить|еть|ет|ит|ют|ал|ил|ли|ует|ится|ается)\b', t):
                continue
            if re.search(r'Вопрос\s*№|Назовите|ответьте|В теоретической части|'
                         r'Учебные вопросы|Контрольные вопросы|Задание\s*№|Приложение\s*№|'
                         r'\bРис\.|Примечание|[а-яё]\s+Рис\b', t):
                continue
            if re.match(r'^[бвгдежз]\)', t) or re.search(r'\bвариант\s*№', t):
                continue
            if re.search(r'§|Упражнение|На занятии|пособия является|методической помощью|'
                         r'учебного занятия|данного пособия|пособии представлен|'
                         r'учебно-методическом|=|±', t):
                continue
            low = t.lower().replace('ё', 'е')
            _SENTS.append([prio, name, n, i, low, t])
    return _SENTS


def take(num, budget, hints_on=True, reuse=False, min_ah=1):
    """Ранжирует предложения источников по терминам вопроса и собирает абзацы."""
    anch = anchors_of(num)
    subj = subject_of(num) or set(anch)
    top = topic_of(num)
    sents = _sentences()
    by_file = {}
    for rec in sents:
        low = rec[4]
        h = sum(1 for a in anch if hit_anchor(low, a))
        if h:
            by_file[rec[1]] = by_file.get(rec[1], 0) + h
    forced = Q_FORCE.get(num, [])
    if forced:
        by_file = {f: h for f, h in by_file.items()
                   if any(x in f.lower().replace('ё', 'е') for x in forced)}
    banned = Q_BAN.get(num, [])
    ranked = sorted(by_file.items(), key=lambda kv: -kv[1])
    ranked = [(f, h) for f, h in ranked
              if not any(b in f.lower().replace('ё', 'е') for b in banned)] or ranked
    keep, acc, total_hits = set(), 0, sum(by_file.values())
    for fname, h in ranked:
        keep.add(fname)
        acc += h
        if acc >= total_hits * 0.85 or len(keep) >= 4:
            break
    cand = []
    for prio, name, n, i, low, t in sents:
        if name not in keep:
            continue
        ah = sum(1 for a in anch if hit_anchor(low, a))
        if ah < min_ah:
            continue
        th = sum(1 for w in top if w in low)
        sj = sum(1 for w in subj if w in low)
        score = 3 * ah + 3 * th + sj - 0.4 * prio
        if len(t.split()) >= 18:
            score += 1
        cand.append((score, name, n, i, t))
    cand.sort(key=lambda x: (-x[0], x[1], x[2], x[3]))
    if top:
        strong = [c for c in cand if any(w in c[4] for w in top)]
        weak = [c for c in cand if c not in strong]
        strong_words = sum(len(c[4].split()) for c in strong)
        if strong_words >= budget * 0.5:
            cand = [(c[0] + 100, c[1], c[2], c[3], c[4]) for c in strong]
        else:
            cand = ([(c[0] + 100, c[1], c[2], c[3], c[4]) for c in strong]
                    + [c for c in weak])
    picked, total, keys = [], 0, []
    for score, name, n, i, t in cand:
        k = B5.ngram_key(t)
        if any(B5.similar(k, u) > 0.7 for u in keys) or (not reuse and any(
                B5.similar(k, u) > 0.7 for u in USED_KEYS)):
            continue
        keys.append(k)
        picked.append((0 if score >= 100 else 1, name, n, i, t))
        total += len(t.split())
        if total >= budget * 1.25:
            break
    picked.sort(key=lambda x: (x[0], x[1], x[2], x[3]))
    blocks, cur, cur_src = [], [], None
    for _rank, name, n, i, t in picked:
        if cur and (name, n) == cur_src and len(' '.join(cur).split()) < 60:
            cur.append(t)
            continue
        if cur:
            blocks.append(' '.join(cur))
        cur, cur_src = [t], (name, n)
    if cur:
        blocks.append(' '.join(cur))
    def _is_def(x):
        return bool(re.search(r'^[^.]{4,90}\s[—–:-]\s', x)) and not x.startswith(('1)', '2)', '3)'))

    defs = [x for x in blocks if _is_def(x)]
    if defs:
        lead = defs[0]
        blocks = [lead] + [x for x in blocks if x is not lead]
    out = []
    for b in blocks:
        b = re.sub(r'\s*:\s*\d+\.?\s*$', '.', b)
        b = re.sub(r'\s*:\s*$', '.', b).strip()
        if len(b.split()) >= 6 and not re.search(
                r'ISBN|::|[а-яё][А-ЯЁ][а-яё]|графи\s+ки', b):
            out.append(b)
            USED_KEYS.append(B5.ngram_key(b))
    return out


# ------------------------------------------------------------------ текст
ABBR = re.compile(r'\b(ДП-\d\w*|ВПХР|ОЗК|ГП-\d\w*|АИР|ИПП|Р-2|Л-1|ПРХР|ДКП|КПП|ППСП|МВД|ГО|ОВ|РВ|БС|ОМП|АХОВ|ЗС ГО)\b')
ACTS = re.compile(r'(Федеральн\w+ закон\w*[^,;.]{0,60}|Приказ\w* МВД[^,;.]{0,50}|'
                  r'Постановлени\w+ Правительства[^,;.]{0,50}|ст\.\s*\d+[^,;.]{0,30}УК РФ)')


def hygiene(t):
    """Чистит артефакты PDF: номера страниц, заголовки капсом, маркеры списков."""
    t = re.sub(r'^\s*\d{1,3}\s+(?=[А-ЯЁа-яё])', '', t)
    t = re.sub(r'^\s*(?:РАЗДЕЛ|ГЛАВА|ТЕМА)\s+[IVXLC\d]+[.:]?\s*', '', t)
    t = re.sub(r'(?<=[а-яё])\s\d{1,3}\s+(?=[А-ЯЁ][а-яё])', ' ', t)
    t = re.sub(r'\b(?:[А-ЯЁ]{2,}\s+){2,}(?=\S)', ' ', t)
    t = re.sub(r'(\b[А-ЯЁ][А-Яа-яё]{3,}):\s+\1:\s*', r'\1: ', t)
    t = re.sub(r'([А-ЯЁ][а-яё]+)(?:\s+\1\b)+', r'\1', t)
    t = t.replace('•', ';').replace('●', ';').replace('▪', ';').replace('*', '')
    t = re.sub(r'\s*;\s*;+', ';', t)
    t = re.sub(r';\s*:', ':', t)
    t = re.sub(r'\bна\s*;\s*(?=[а-яё])', 'на: ', t)
    t = t.replace('\u00ad', '').replace('\u200b', '').replace('\u2011', '-')
    t = re.sub(r'\b([А-ЯЁ])\s+(?=[А-ЯЁ]\s|[А-ЯЁ]\b)', r'\1', t)
    t = re.sub(r'\s+', ' ', t).strip(' ;,:')
    return t


def polish(t):
    t = hygiene(t)
    t = re.sub(r'\s+', ' ', t).strip()
    t = re.sub(r'^[▪•●■·\-\s]+', '', t)
    t = re.sub(r'^\d{1,3}\s*[-–—)]\s*', '', t)
    t = re.sub(r'^\d{1,3}\s*\)\s*', '', t)
    t = re.sub(r'\s*\(\s*', ' (', t)
    t = re.sub(r'\s*\)', ')', t)
    if t and t[0].islower():
        t = t[0].upper() + t[1:]
    if t and not re.search(r'[.!?]$', t):
        t += '.'
    return t


def split_lead(text):
    """Делит «Термин: пояснение» / «Термин — пояснение» на lead и хвост."""
    m = re.match(r'^([^:—]{3,60}?)\s*([:—])\s+(.+)$', text)
    if m and len(m.group(1).split()) <= 8:
        return m.group(1).strip(), m.group(2), m.group(3).strip()
    return None


def runs(par, text, base_bold=False, italic=False):
    """Пишет текст с выделениями: НПА — подчёркнуто, аббревиатуры — жирным."""
    pos = 0
    marks = []
    for m in ACTS.finditer(text):
        marks.append((m.start(), m.end(), 'u'))
    for m in ABBR.finditer(text):
        marks.append((m.start(), m.end(), 'b'))
    marks.sort()
    for start, end, kind in marks:
        if start < pos:
            continue
        if start > pos:
            r = par.add_run(text[pos:start])
            r.bold, r.italic = base_bold, italic
        r = par.add_run(text[start:end])
        r.italic = italic
        r.bold = True if (kind == 'b' or base_bold) else False
        r.underline = kind == 'u'
        pos = end
    if pos < len(text):
        r = par.add_run(text[pos:])
        r.bold, r.italic = base_bold, italic


# ------------------------------------------------------------------ оформление
def shade(par, color='F2F5FA'):
    par._p.get_or_add_pPr().append(
        parse_xml(r'<w:shd %s w:val="clear" w:color="auto" w:fill="%s"/>' % (nsdecls('w'), color)))


def border(par, side='left', sz='24', color=NAVY):
    pPr = par._p.get_or_add_pPr()
    bdr = pPr.find(qn('w:pBdr'))
    if bdr is None:
        bdr = OxmlElement('w:pBdr')
        pPr.append(bdr)
    el = OxmlElement('w:' + side)
    el.set(qn('w:val'), 'single')
    el.set(qn('w:sz'), sz)
    el.set(qn('w:space'), '6')
    el.set(qn('w:color'), color)
    bdr.append(el)


def build(per_question):
    doc = Document(TPL)
    body = doc.element.body
    for el in list(body):
        if el.tag.endswith('}p') or el.tag.endswith('}tbl') or el.tag.endswith('}sectPr'):
            if el.tag.endswith('}sectPr'):
                continue
            body.remove(el)

    st = doc.styles['Normal']
    st.font.name = 'PT Astra Serif'
    st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'PT Astra Serif')
    pf = st.paragraph_format
    pf.line_spacing = 1.15
    pf.space_after = Pt(6)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Cm(2.0), Cm(2.0)
    sec.left_margin, sec.right_margin = Cm(2.5), Cm(1.5)

    def p(text='', size=14, bold=False, italic=False, color=None, align=None,
          before=0, after=6, first=1.25, left=0, keep=False):
        par = doc.add_paragraph()
        fmt = par.paragraph_format
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(after)
        fmt.first_line_indent = Cm(first)
        fmt.left_indent = Cm(left)
        if align is not None:
            fmt.alignment = align
        if keep:
            fmt.keep_with_next = True
        if text:
            r = par.add_run(text)
            r.font.size = Pt(size)
            r.bold, r.italic = bold, italic
            if color:
                r.font.color.rgb = RGBColor.from_string(color)
        return par

    # --- титул
    p('ТАКТИКО-СПЕЦИАЛЬНАЯ ПОДГОТОВКА', size=22, bold=True, color=NAVY,
      align=WD_ALIGN_PARAGRAPH.CENTER, before=60, after=10, first=0)
    p('Ответы на 52 вопроса к зачёту', size=15, italic=True, color=GREY,
      align=WD_ALIGN_PARAGRAPH.CENTER, after=4, first=0)
    p('по материалам загруженных источников', size=12, italic=True, color=GREY,
      align=WD_ALIGN_PARAGRAPH.CENTER, after=28, first=0)
    note = p('Файл собран из источников: лекций, презентаций кафедры, пособий по топографии и '
             'защите от оружия массового поражения, а также файла кратких ответов. Каждый ответ '
             'разбит на рубрики, ключевые термины выделены полужирным, нормативные правовые акты — '
             'подчёркиванием, определения — курсивом во врезке. Объём рассчитан на 3 ч 30 мин '
             'чтения при скорости 100 слов в минуту.', size=11, italic=True, color=GREY,
          align=WD_ALIGN_PARAGRAPH.JUSTIFY, first=0, after=18)
    border(note, 'top', '6', 'BFBFBF')
    border(note, 'bottom', '6', 'BFBFBF')

    # --- содержание
    p('СОДЕРЖАНИЕ', size=13, bold=True, color=NAVY, before=12, after=8, first=0)
    for n in range(1, 53):
        par = p(f'{n}. {QUESTIONS[n]}', size=10, after=1, first=0)
        par.paragraph_format.line_spacing = 1.0

    total = 0
    for n in range(1, 53):
        doc.add_page_break()
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(0)
        h.paragraph_format.space_after = Pt(10)
        h.paragraph_format.keep_with_next = True
        r = h.add_run(f'Вопрос {n}. {QUESTIONS[n]}')
        r.font.size = Pt(15)
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(NAVY)
        border(h, 'bottom', '12', NAVY)

        texts = Q_TEXT.get(n, [])
        need = 0
        if False:
            extra = take(n, need, min_ah=3 if n in Q_TEXT else 1)
            if len(' '.join(extra).split()) < need * 0.75:
                extra = take(n, need, reuse=True, min_ah=3 if n in Q_TEXT else 1)
            texts = texts + extra
        if False:
            extra = take(n, per_question, reuse=True)
            keep = [B5.ngram_key(t) for t in texts]
            for t in extra:
                k = B5.ngram_key(t)
                if not any(B5.similar(k, u) > 0.7 for u in keep):
                    texts.append(t)
                    keep.append(k)
        ded, keep = [], []
        for t in texts:
            k = B5.ngram_key(t)
            if any(B5.similar(k, u) > 0.7 for u in keep):
                continue
            keep.append(k)
            ded.append(t)
        texts = ded
        total += len(' '.join(texts).split())

        # 1. определение / суть
        definition = B5.DEF_OVERRIDE.get(n)
        if n in Q_TEXT and texts:
            definition = texts[0]
        elif not definition:
            for t in texts:
                if re.match(r'^[А-ЯЁ][^.]{2,60}?\s+[—–]\s+\S', t):
                    definition = t
                    break
        if not definition and texts:
            definition = texts[0]
        if definition:
            texts = [t for t in texts if t != definition]
            rubric(doc, p, 'КРАТКО')
            par = doc.add_paragraph()
            fmt = par.paragraph_format
            fmt.left_indent, fmt.right_indent = Cm(0.6), Cm(0.2)
            fmt.first_line_indent = Cm(0)
            fmt.space_before, fmt.space_after = Pt(2), Pt(10)
            fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            shade(par)
            border(par, 'left', '24', NAVY)
            m = re.match(r'^([^—–]{3,70}?)\s+[—–]\s+(.+)$', definition)
            if m:
                r = par.add_run(m.group(1))
                r.bold = True
                par.add_run(' — ')
                runs(par, m.group(2), italic=True)
            else:
                runs(par, definition, italic=True)

        # 2. раскладываем абзацы по рубрикам
        main, steps, notes, lists = [], [], [], []
        for t in texts:
            low = t.lower()
            if t.count(';') >= 3:
                lists.append(t)
            elif any(c in low for c in CUES_STEP):
                steps.append(t)
            elif any(c in low for c in CUES_RULE):
                notes.append(t)
            else:
                main.append(t)

        if main or lists:
            rubric(doc, p, 'ОСНОВНЫЕ ПОЛОЖЕНИЯ')
            if main:
                numbered(doc, main)
            for t in lists:
                bullets(doc, split_list(t))

        if steps:
            rubric(doc, p, 'ПОРЯДОК ДЕЙСТВИЙ')
            numbered(doc, steps)

        if notes:
            rubric(doc, p, 'НА ЧТО ОБРАТИТЬ ВНИМАНИЕ')
            bullets(doc, notes)

    doc.save(OUT)
    return total


def split_list(t):
    """Делит перечисление через «;» на пункты, чистит хвосты."""
    items = [x.strip(' .,;') for x in t.split(';')]
    items = [x for x in items if len(x.split()) >= 2]
    if len(items) >= 3 and sum(1 for x in items if len(x.split()) >= 4) < 3:
        return [t]
    out = []
    for x in items:
        if not re.search(r'[.!?]$', x):
            x += '.'
        out.append(x)
    return out


def rubric(doc, p, text):
    par = doc.add_paragraph()
    fmt = par.paragraph_format
    fmt.space_before, fmt.space_after = Pt(12), Pt(6)
    fmt.first_line_indent = Cm(0)
    fmt.keep_with_next = True
    r = par.add_run(text)
    r.font.size = Pt(12)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(NAVY)
    border(par, 'left', '18', NAVY)


def numbered(doc, items):
    for i, t in enumerate(items, 1):
        par = doc.add_paragraph()
        fmt = par.paragraph_format
        fmt.left_indent = Cm(0.9)
        fmt.first_line_indent = Cm(-0.9)
        fmt.space_after = Pt(6)
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = par.add_run(f'{i}) ')
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(NAVY)
        lead = split_lead(t)
        if lead:
            r = par.add_run(lead[0])
            r.bold = True
            par.add_run(lead[1] + ' ')
            runs(par, lead[2])
        else:
            runs(par, t)


def bullets(doc, items):
    items = [x for x in items if len(x.split()) >= 4]
    if len(items) < 2:
        for x in items:
            par = doc.add_paragraph()
            par.paragraph_format.first_line_indent = Cm(1.25)
            par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            runs(par, x)
        return
    for t in items:
        par = doc.add_paragraph()
        fmt = par.paragraph_format
        fmt.left_indent = Cm(0.9)
        fmt.first_line_indent = Cm(-0.5)
        fmt.space_after = Pt(6)
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = par.add_run('▪ ')
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(NAVY)
        lead = split_lead(t)
        if lead:
            r = par.add_run(lead[0])
            r.bold = True
            par.add_run(lead[1] + ' ')
            runs(par, lead[2])
        else:
            runs(par, t)


if __name__ == '__main__':
    per = int(sys.argv[1]) if len(sys.argv) > 1 else 440
    body_words = build(per)
    doc = Document(OUT)
    words = sum(len(x.text.split()) for x in doc.paragraphs)
    print('тело ответов:', body_words, '| слов в файле:', words,
          '| часов при 100 сл/мин:', round(words / 100 / 60, 2))
