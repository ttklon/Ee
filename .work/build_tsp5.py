# -*- coding: utf-8 -*-
"""ТСП: файл ответов по источникам, 5 часов чтения.

Правила:
  * текст только из источников (PDF и файл кратких ответов);
  * ссылки на учебники не печатаются — только перечень НПА, упомянутых в тексте;
  * каждый абзац проходит контроль: полное предложение, по теме вопроса,
    без повторов и без «экзаменационных» артефактов.
"""
import re
import json
import os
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


# Точечные поисковые термины для вопросов, по которым раньше не хватало материала
EXTRA_TERMS = {
    2: ['подготовка карты', 'склеивание', 'подъем карты', 'подъём карты', 'складывание',
        'ознакомление с картой', 'рабочая карта', 'наклейка', 'подтушевка', 'зарамка', 'подтушевки'],
    36: ['боевой приказ', 'приказ', 'замысел', 'боевой', 'взаимодействие', 'уяснение задачи'],
    3: ['масштаб', 'численный масштаб', 'именованный масштаб', 'линейный масштаб',
        'топографическая карта', 'номенклатура', 'точность масштаба'],
    12: ['дп-5', 'дп-5б', 'дп-5в', 'радиометр', 'рентгенметр', 'мощность дозы',
         'поддиапазон', 'экран', 'блок детектирования'],
    21: ['сигнал', 'оповещение', 'воздушная тревога', 'радиационная опасность',
         'химическая тревога', 'отбой', 'угроза нападения'],
    43: ['азимут', 'магнитный азимут', 'движение по азимуту', 'обход препятствия',
         'ориентир', 'визир'],
    48: ['оборона', 'наступление', 'система огня', 'инженерное оборудование',
         'окоп', 'позиция', 'боевой порядок'],
    9: ['компас', 'адрианова', 'магнитная стрелка', 'лимб', 'визир', 'азимут', 'ориентирование'],
    4: ['координаты', 'географические координаты', 'прямоугольные координаты', 'широта', 'долгота', 'километровая сетка'],
    41: ['массовые беспорядки', 'группа рассредоточения', 'группа изъятия', 'оцепление', 'боевой порядок'],
    45: ['номенклатура', 'открытая местность', 'закрытая местность', 'лист карты', 'масштабный ряд'],
    47: ['дезактивация', 'дегазация', 'дезинфекция', 'специальная обработка', 'раствор'],
    51: ['управление', 'оперативный штаб', 'решение', 'расчёт времени', 'этапы', 'система управления'],
    52: ['ориентирование карты', 'ориентирование на местности', 'азимут', 'ориентир', 'движение по маршруту'],
}
DEF_OVERRIDE = {
    2: 'Подготовка карты к работе включает в себя ознакомление с картой, склеивание '
       'ее листов (в случае, если карта включает комплект листов), подъем карты и складывание.',
    13: 'Войсковой прибор химической разведки ВПХР предназначен для определения отравляющих '
        'веществ типа Ви-Икс, зарин, зоман, иприт, фосген, синильная кислота и хлорциан.',
    18: 'Общевойсковые фильтрующие противогазы (далее по тексту — противогазы) предназначены '
        'для защиты органов дыхания, лица и глаз от ОВ, РП, БА.',
    12: 'ДП-5Б (ДП-5В) — измеритель мощности дозы (радиометр-рентгенометр) для измерения '
        'уровней гамма-излучения (мощности экспозиционной дозы — мР/ч, Р/ч) и радиоактивного '
        'заражения (поверхности — одежда, техника, местность) по гамма-излучению.',
    36: 'Боевой приказ (боевое распоряжение) — основной управленческий документ '
        'руководителя операции, доводящий решение до исполнителей: конкретные задачи '
        'подразделениям (группам), порядок и сроки действий, взаимодействие и обеспечение.',
    43: 'Магнитным азимутом направления называется горизонтальный угол, измеряемый по ходу '
        'часовой стрелки (от 0 до 360°) от северного направления магнитного меридиана до '
        'определяемого направления.',
    45: 'В основу разграфки и обозначения листов топографических карт Российской Федерации '
        'положен лист карты масштаба 1:1 000 000.',
    47: 'Дезактивация является частью специальной обработки, может быть частичной и полной.',
    35: 'Решение руководителя специальной операции оформляется графически на карте (схеме) '
        'местности и представляет собой расчетно-обоснованный документ, утверждаемый '
        'старшим начальником.',
}
EXTRA_FILES = {
    12: ['заречнев'],
}
CORE_TERMS = {
    2: ['склеивание', 'подтушевка', 'подъем', 'подъём', 'складывание', 'карты',
        'зарамка', 'номенклатур'],
    12: ['дп-5', 'поддиапазон', 'зонд', 'блок детектирования', 'рентгенметр'],
    47: ['дезактивац', 'дегазац', 'дезинфекц', 'специальная обработка'],
    18: ['противогаз', 'шлем-маска', 'фильтрующ', 'респиратор', 'лицевая часть',
         'ГП-7', 'ГП-5'],
}
EXTRA_ANSWERS = {2: [92, 93], 3: [71, 62, 48], 12: [90], 21: [84, 86],
                 43: [45, 76], 48: [96, 97, 99], 36: [34, 35, 60]}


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
    for t in EXTRA_TERMS.get(num, []):
        terms.add(t.lower().replace('ё', 'е'))
    return terms


_WEAP = re.compile(r'Пистолет-пулемет|Электрошоковое устройство|Аэрозольный распылитель|'
                   r'досмотровый металлоискатель|Бинокль|Карабин|травматический|'
                   r'сковывания движения|бесконтактного обнаружения|экспресс-анализа наличия следов|'
                   r'Радиометр-дозиметр', re.I)


def artifact(t):
    """Признаки мусорного фрагмента, недопустимые в готовом тексте."""
    if len(t.split()) < 40 and _WEAP.search(t):
        return True

    if re.search(r'(?::|—|–)\s*;', t):
        return True
    if BAD_RE.search(t):
        return True
    if '=' in t or '\u2192' in t or '\u00d7' in t:
        return True
    if t.count('(') >= 2 and t.count(' — ') >= 2 and not re.match(
            r'^(ДП-\d|ВПХР|ДП-22|ИД-1|ВПХР)', t):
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
        _kw = [k for k in key_terms(num) if len(k) >= 6]
        _low = t.lower().replace('ё', 'е')
        _ex = [x for x in CORE_TERMS.get(num, [x for x in EXTRA_TERMS.get(num, []) if len(x) >= 4])]
        if _kw and sum(1 for k in _kw if k in _low) < 2:
            if not any(x.lower().replace('ё', 'е') in _low for x in _ex):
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


_KNOWN_FZ = {
    '3': 'Федеральный закон «О полиции»',
    '35': 'Федеральный закон «О противодействии терроризму»',
    '54': 'Федеральный закон «О собраниях, митингах, демонстрациях, шествиях и пикетированиях»',
    '68': 'Федеральный закон «О защите населения и территорий от чрезвычайных ситуаций природного и техногенного характера»',
    '342': 'Федеральный закон «О службе в органах внутренних дел Российской Федерации»',
    '226': 'Федеральный закон «О противодействии экстремистской деятельности»',
    '150': 'Федеральный закон «Об оперативно-розыскной деятельности»',
}


def canon(a):
    low = a.lower()
    mfz = re.search(r'№\s*(\d{1,3})\s*-?\s*фз', low) or re.search(r'№\s*(\d{1,3})\s*-?\.?$', low)
    if mfz and mfz.group(1) in _KNOWN_FZ and 'закон' in low:
        return _KNOWN_FZ[mfz.group(1)]
    if 'о полиции' in low:
        return 'Федеральный закон «О полиции»'
    if 'о службе в органах внутренних дел' in low:
        return 'Федеральный закон «О службе в органах внутренних дел Российской Федерации»'
    m = re.search(r'приказ\w*\s+мвд[^.;]{0,90}?№\s*([0-9\-]+)', low)
    if m:
        return f'Приказ МВД России № {m.group(1)}'
    m = re.search(r'№\s*([0-9\-]+)', a)
    a = re.sub(r'«[А-ЯЁ]{1,3}\s+', '«', a)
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

# --- краткие ответы (docx, 104 вопроса) как дополнительный источник ----------
def _docx_blocks():
    import os
    from docx import Document as _Doc
    path = os.path.join('answers', 'Тактико-специальная подготовка',
                        'Тактико-специальная подготовка. Краткие ответы 1–104.docx')
    if not os.path.exists(path):
        return []
    doc = _Doc(path)
    out, cur, buf = [], None, []
    for par in doc.paragraphs:
        t = (par.text or '').strip()
        if not t:
            continue
        if par.style.name == 'Heading 1' and t.lower().startswith('вопрос'):
            if cur:
                out.append(cur + (buf,))
            num = re.match(r'Вопрос\s*(\d+)', t)
            cur = (int(num.group(1)) if num else 0, t)
            buf = []
            continue
        if par.style.name == 'Heading 2':
            continue
        if cur is not None:
            buf.append(t)
    if cur:
        out.append(cur + (buf,))
    return out


USE_DOCX = False
DOCX_BLOCKS = _docx_blocks()


def docx_blocks_for(num, cap=700):
    """Фрагменты кратких ответов, тематически близкие к вопросу."""
    if not DOCX_BLOCKS:
        return []
    from difflib import SequenceMatcher
    base = (QUESTIONS.get(num, '') + ' ' + T.B.KONS_FULL.get(num, '')).lower()
    base_st = P.stems(base)
    scored = []
    for bn, title, paras in DOCX_BLOCKS:
        tt = title.lower().split('.', 1)[-1]
        st = P.stems(tt)
        if not st:
            continue
        ov = len(st & base_st) / max(1, len(st))
        sc = ov + SequenceMatcher(None, tt[:60], base[:60]).ratio() * 0.5
        scored.append((sc, bn, tt, paras))
    scored.sort(reverse=True)
    out = []
    for sc, bn, tt, paras in scored[:2]:
        if sc < 0.45:
            break
        _kw = [k for k in key_terms(num) if len(k) >= 5]
        for t in paras:
            t = T.polish(t)
            _lt = t.lower().replace('ё', 'е')
            if t and len(t.split()) >= 12 and any(k in _lt for k in _kw):
                out.append(('__docx__', bn, t))
            if sum(len(x[2].split()) for x in out) >= cap:
                return out
    return out

def pool(num, want_pdf=6000, want_repo=900, strict_files=True):
    terms = sorted(key_terms(num))
    kw = P.stems(QUESTIONS[num] + ' ' + T.B.KONS_FULL.get(num, '') + ' ' + ' '.join(terms))
    if num in EXTRA_FILES and strict_files:
        files = EXTRA_FILES[num]
    else:
        files = None if (num in EXTRA_TERMS and strict_files) else (A.FILES.get(num) if strict_files else None)
    single = [t for t in terms if ' ' not in t and len(t) >= 5]
    pick_anchors = sorted(single, key=len, reverse=True)[:4]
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

    if strict_files and num not in EXTRA_FILES:
        for f, pg, tx in pool(num, want_pdf=want_pdf // 2, want_repo=0, strict_files=False):
            if all((f, pg) != (g, h) for g, h, _ in out):
                t = T.clean(tx)
                if t:
                    out.append((f, pg, t))

    ids = list(dict.fromkeys(list(MAP.get(num, [])) + EXTRA_ANSWERS.get(num, [])))
    if not ids:
        ids = T.auto_answer_ids(num)
    for line in T.repo_blocks_ids(ids, want_repo):
        t = T.polish(line)
        if t and len(t.split()) >= 22 and re.search(r'[.!?]$', t) and '=' not in t:
            out.append(('__repo__', ids, t))
    if USE_DOCX:
        out.extend(docx_blocks_for(num, want_repo))
    return out


TYPO_FIX = [(r'\b([А-ЯЁ]{2,})- (\d)', r'\1-\2'),
            (r'(?<=[а-яёА-ЯЁ])\s+-(?=[а-яёА-ЯЁ])', '-'),
            (r'(?<=[а-яё])(?=\d)', ' '),
            (r'(\S)\s—\s\d+\s+', r'\1 '),
            (r'\bдля,\s+', 'для '),
            (r'\bоб служиван', 'обслуживан'), (r'\bукры ваем', 'укрываем'),
            (r'\bоб служива', 'обслужива'), (r'\bснаря жен', 'снаряжен'), (r'\bсо северн', 'с северн'), (r'\bДля определение\b', 'Для определения'),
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
        t = repair_text(t)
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
    emitted_all = set()
    total = 0
    stats = []
    all_acts = []

    for num in range(1, 53):
        if num in THEMES:
            theme(THEMES[num])
        h1(f'Вопрос {num}. {QUESTIONS[num]}')

        candidates = pool(num)
        texts = []
        relaxed = num in EXTRA_TERMS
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
            if relaxed:
                tt = re.sub(r'^(?:[▪•●■·\-–—−]\s*)+', '', t).strip()
                low2 = tt.lower().replace('ё', 'е')
                hits2 = sum(1 for q in key_terms(num) if len(q) >= 6 and q in low2)
                _ex2 = [x for x in CORE_TERMS.get(num, [x for x in EXTRA_TERMS.get(num, []) if len(x) >= 4])]
                if any(x.lower().replace('ё', 'е') in low2 for x in _ex2):
                    hits2 = max(hits2, 2)
                anch2 = EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, [])
                anch_hit = any(a.lower().replace('ё', 'е') in low2 for a in anch2 if a)
                if num in EXTRA_FILES:
                    okk = (len(tt.split()) >= 16 and tt[:1].isupper()
                           and re.search(r'[.!?;]$', tt) and not artifact(tt))
                else:
                    okk = (len(tt.split()) >= 18 and tt[:1].isupper()
                           and re.search(r'[.!?;]$', tt) and not artifact(tt)
                           and hits2 >= 2 and anch_hit)
            else:
                okk = cleaner.ok(t, num)
            if not okk:
                continue
            texts.append((T.fix_text(t), rubric_of(t)))
          if len(' '.join(x[0] for x in texts).split()) >= 300:
            break

        if sum(len(t.split()) for t, _ in texts) < 220:
            anch3 = (EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, []))
            for f, pg, tx in candidates:
                t = T.fix_text(tx)
                if len(t.split()) < 14 or BAD_RE.search(t):
                    continue
                if re.match(r'^[А-ЯЁ][а-яё]*(ть|ать|ить|еть|ыть|уть)\b', t) and '—' in t:
                    continue
                _l3 = t.lower().replace('ё', 'е')
                if not any(a.lower().replace('ё', 'е') in _l3 for a in anch3 if a):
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
        if best_sc < 1:
            best = None
        if not best:
            for t, rub in texts:
                head = ' '.join(re.split(r'(?<=[.!?])\s+', t)[:2])
                _kw2 = [k for k in key_terms(num) if len(k) >= 6]
                _h2 = head.lower().replace('ё', 'е')
                if re.search(r'\s—\s|называется|представляет собой|понимается', head) and (
                        not _kw2 or any(k in _h2 for k in _kw2)):
                    best = head
                    break
        definition = DEF_OVERRIDE.get(num, '')
        if best and not definition:
            parts = [x for x in re.split(r'(?<=[.!?])\s+', best) if x]
            definition = parts[0] if parts else ''
            if re.search(r'\b(ст|п|рис|табл|г|гг|д|др|им|напр|тыс|млн|руб)\.$', definition.lower()):
                definition = ' '.join(parts[:2])
            definition = definition[:420].strip()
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
                        if it and not artifact(it) and not re.search(r'(:|—|–)\s*;', it):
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
                kk = re.sub(r'\W+', '', t.lower())[:80]
                if kk in emitted_all:
                    continue
                emitted_all.add(kk)
                rich(t, num, bullet=(kind == 'b'))
                emitted.append(t)
                cleaner.seen_keys.append(ngram_key(t))
            total += rendered

        # второй, более мягкий добор по теме (для «тонких» вопросов)
        need_res2 = 400 if num in EXTRA_TERMS else 300
        if sum(len(t.split()) for t in emitted) < need_res2:
            anch6 = (EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, []))
            reserve2 = []
            for f, pg, tx in pool(num, want_pdf=3000, want_repo=1200):
                t = T.fix_text(tx)
                _l6 = t.lower().replace('\u0451', '\u0435')
                if len(t.split()) < 14 or artifact(t):
                    continue
                if anch6 and not any(a.lower().replace('\u0451', '\u0435') in _l6 for a in anch6 if a):
                    continue
                if sum(1 for q in key_terms(num) if len(q) >= 5 and q in _l6) < 2:
                    continue
                if any(similar(ngram_key(t), k) for k in cleaner.seen_keys):
                    continue
                kk6 = re.sub(r'\W+', '', t.lower())[:80]
                if kk6 in emitted_all:
                    continue
                reserve2.append(t)
                if sum(len(x.split()) for x in reserve2) >= 460:
                    break
            if reserve2:
                subhead('Дополнительно по теме')
                for t in reserve2:
                    for part in (T.chunk(t, 85) or [t]):
                        part = T.fix_text(part)
                        kk = re.sub(r'\W+', '', part.lower())[:80]
                        if not part or kk in emitted_all:
                            continue
                        emitted_all.add(kk)
                        rich(part, num)
                        emitted.append(part)
                        cleaner.seen_keys.append(ngram_key(part))
                        total += len(part.split())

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
                _l4 = t.lower().replace('ё', 'е')
                _anch = (EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, []))
                if _anch and not any(a.lower().replace('ё', 'е') in _l4 for a in _anch if a):
                    continue
                if sum(1 for q in key_terms(num) if len(q) >= 5 and q in _l4) < 2:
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

        need_res = 400 if num in EXTRA_TERMS else 260
        if sum(len(t.split()) for t in emitted) < need_res:   # резерв: любые пригодные фрагменты
            reserve = []
            for f, pg, tx in pool(num, want_pdf=2400, want_repo=900):
                t = T.fix_text(tx)
                if len(t.split()) < 12 or artifact(t):
                    continue
                _l5 = t.lower().replace('ё', 'е')
                _anch5 = (EXTRA_TERMS.get(num, []) + A.ANCHORS.get(num, []))
                if _anch5 and not any(a.lower().replace('ё', 'е') in _l5 for a in _anch5 if a):
                    continue
                if sum(1 for q in key_terms(num) if q and q in _l5) < 2:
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
                        kk = re.sub(r'\W+', '', part.lower())[:80]
                        if not part or kk in emitted_all:
                            continue
                        emitted_all.add(kk)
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

        if num in EXTRA_TERMS and sum(len(t.split()) for t in emitted) < 430:
            for f, pg, tx in pool(num, want_pdf=4000, want_repo=1200):
                parts = [x for x in re.split(r'(?<=[.!?])\s+', T.fix_text(tx)) if x]
                for start in (1, 2, 3):
                    win = ' '.join(parts[start:start + 4]).strip()
                    if len(win.split()) < 25 or artifact(win):
                        continue
                    win = T.fix_text(win)
                    kk = re.sub(r'\W+', '', win.lower())[:80]
                    if kk in emitted_all or not win[:1].isupper():
                        continue
                    emitted_all.add(kk)
                    rich(win, num)
                    emitted.append(win)
                    cleaner.seen_keys.append(ngram_key(win))
                if sum(len(t.split()) for t in emitted) >= 430:
                    break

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
        good = [x for x in all_acts if len(x) <= 140 and re.match(
            r'^(Федеральный закон|Приказ|Постановление Правительства|Указ Президента|'
            r'Уголовный кодекс|Кодекс|Конституция|Закон)', x)
            and ('«' not in x or re.search(r'«(О|Об)\s', x))]
        for a in sorted(good, key=str.lower):
            rich(a[0].upper() + a[1:] + '.', 0)

    doc.save(out)
    return total, stats, all_acts



def cleanup_doc(path):
    """Финальная вычитка: повторы, абзацы не по теме, сиротские пункты."""
    from docx import Document as _D
    RUB = ('Понятие и определение', 'Назначение и задачи', 'Виды и классификация',
           'Порядок и этапы действий', 'Особенности и требования',
           'Дополнительно по источникам', 'Дополнительно по теме')
    doc = _D(path)
    removed = 0

    def kill(par):
        nonlocal removed
        try:
            par._element.getparent().remove(par._element)
            removed += 1
        except Exception:
            pass

    # A. повторы, мусорные вставки, абзацы без опоры на термины вопроса
    cur, seen = 0, set()
    for par in list(doc.paragraphs):
        txt = (par.text or '').strip()
        m = re.match(r'^Вопрос\s+(\d+)\.', txt)
        if m:
            cur = int(m.group(1))
            continue
        if len(txt.split()) < 8:
            continue
        if artifact(txt):
            kill(par)
            continue
        if re.search(r'(:|—|–)\s*;', txt):
            kill(par)
            continue
        key = re.sub(r'\W+', '', txt.lower())[:100]
        if key in seen:
            kill(par)
            continue
        seen.add(key)
        if cur and txt not in RUB:
            kw = [k for k in key_terms(cur) if len(k) >= 5]
            low = txt.lower().replace('ё', 'е')
            if kw and not any(k in low for k in kw):
                kill(par)

    # B. жёсткая тематическая зачистка (только для «толстых» разделов)
    sizes, _c = {}, 0
    for par in doc.paragraphs:
        t2 = (par.text or '').strip()
        m2 = re.match(r'^Вопрос\s+(\d+)\.', t2)
        if m2:
            _c = int(m2.group(1))
            sizes.setdefault(_c, 0)
        elif _c:
            sizes[_c] = sizes.get(_c, 0) + len(t2.split())
    cur, lead, keep_next, last_rub = 0, '', False, ''
    for par in list(doc.paragraphs):
        txt = (par.text or '').strip()
        m = re.match(r'^Вопрос\s+(\d+)\.', txt)
        if m:
            cur = int(m.group(1))
            lead, keep_next, last_rub = '', False, ''
            continue
        if txt in RUB:
            last_rub = txt
            if txt == 'Понятие и определение':
                keep_next = True
            continue
        if keep_next:            # выноска-определение сохраняется всегда
            keep_next = False
            continue
        if (os.environ.get('NOCORE') == '1' or cur not in CORE_TERMS or cur in (2,)
                or len(txt.split()) < 4
                or txt.startswith('НПА:')
                or (sizes.get(cur, 0) < 700 and cur not in (18,))):
            continue
        core = [c.lower().replace('ё', 'е') for c in CORE_TERMS[cur]]
        body = (lead + ' ' + txt) if txt.startswith('▪') else txt
        if not txt.startswith('▪'):
            lead = txt if txt.endswith(':') else ''
        low = body.lower().replace('ё', 'е')
        if any(c in low for c in core):
            continue
        kill(par)

    # D. финальная проверка по обязательным словам вопроса
    cur, keep_next = 0, False
    for par in list(doc.paragraphs):
        txt = (par.text or '').strip()
        m = re.match(r'^Вопрос\s+(\d+)\.', txt)
        if m:
            cur = int(m.group(1))
            keep_next = False
            continue
        if txt == 'Понятие и определение':
            keep_next = True
            continue
        if keep_next or len(txt.split()) < 8:
            keep_next = False
            continue
        toks = FINAL_TOKENS.get(cur)
        if not toks:
            continue
        low = ' '.join(re.split(r'(?<=[.!?])\s+', txt)[:2]).lower().replace('ё', 'е')
        if not any(t in low for t in toks):
            kill(par)

    # C. сиротские пункты и пустые рубрики
    paras = list(doc.paragraphs)
    for k in range(len(paras) - 2):
        if (paras[k].text or '').strip() in RUB:
            nxt = (paras[k + 1].text or '').strip()
            after = (paras[k + 2].text or '').strip()
            if nxt.startswith('▪') and len(nxt.split()) < 6 and (
                    after in RUB or after.startswith('НПА:') or
                    re.match(r'^Вопрос\s+\d+\.', after)):
                kill(paras[k + 1])
    paras = [p for p in doc.paragraphs]
    for k, par in enumerate(paras):
        txt = (par.text or '').strip()
        if txt in RUB or txt == 'Нормативные правовые акты, упомянутые в ответах':
            nxt = (paras[k + 1].text or '').strip() if k + 1 < len(paras) else ''
            if not nxt or nxt in RUB or re.match(
                    r'^(Вопрос\s+\d+\.|НПА:|Нормативные)', nxt):
                kill(par)
    doc.save(path)
    return removed


# ---------------------------------------------------------------- починка текста
FINAL_TOKENS = {
    12: ['дп-5', 'поддиапазон', 'прибор', 'зонд', 'экран', 'детектор', 'индикац', 'питани'],
    18: ['противогаз', 'лицевая часть', 'шлем', 'фильтрующ', 'респиратор', 'гп-7',
         'гп-5', 'фпк', 'трубка'],
}
_VOCAB = None
_STOP_HEAD = {'В', 'Во', 'На', 'По', 'При', 'С', 'Со', 'К', 'Ко', 'О', 'Об', 'От',
              'До', 'Из', 'За', 'Для', 'У', 'Если', 'Так', 'Это', 'Что', 'Как',
              'Не', 'Но', 'И', 'А', 'Согласно', 'Вместо', 'После', 'Перед'}
_STOP_NEXT = {'России', 'Российской', 'Правительства', 'Президента', 'Федерации',
              'Конституционного', 'Положением', 'Верховного', 'Администрации',
              'Государственной', 'Федерального', 'Министерства', 'Министерство'}
_TYPO_WORD = {'ДОЗИМЕРТИРЕСКИЙ': 'дозиметрический', 'ДОЗИМЕТРИЧЕСКИЙ': 'дозиметрический'}


def _vocab():
    global _VOCAB
    if _VOCAB is None:
        try:
            _VOCAB = json.load(open(os.path.join('.work', 'tsp_vocab.json'), encoding='utf-8'))
        except Exception:
            _VOCAB = {}
    return _VOCAB


_REWRITES = [
    (r'Склеивание карты (?=При склеивании)', 'Склеивание карты. '),
    (r'Подъем \(подтушевка\) карты (?=Одним)', 'Подъем (подтушевка) карты. '),
    (r'Дорожная сеть (?=Железные)', 'Дорожная сеть. '),
    (r'Дозиметрические приборы (?=Решение)', 'Дозиметрические приборы. '),
    (r'Подготовка нарядов (?=Лица)', 'Подготовка нарядов. '),
    (r'ЧТЕНИЕ ТОПОГРАФИЧЕСКИХ КАРТ (?=Важным)', 'Чтение топографических карт. '),
    (r'ВПХР Предназначен', 'ВПХР предназначен'),
    (r'ДП \(ДОЗИМЕРТИРЕСКИЙ\) 22В Предназначен',
     'ДП-22В (дозиметрический) предназначен'),
    (r'в мирное и военное время (?=Деятельность)',
     'в мирное и военное время. '),
    (r'комбинезона (?=Норматив по надеванию)', 'комбинезона. '),
    (r'Определение географических координат по карте (?=Примеры)',
     'Определение географических координат по карте. '),
    (r'РАЗГРАФКА И НОМЕНКЛАТУРА ТОПОГРАФИЧЕСКИХ КАРТ (?=Каждый)',
     'Разграфка и номенклатура топографических карт. '),
    (r'^Вопрос\s*№?\s*\d+\s+(?=Порядок)', ''),
    (r'^Вопрос\s*2\s+(?=Задачи тактико-специальной подготовки)',
     'Задачи тактико-специальной подготовки. '),
    (r'^ВВЕДЕНИЕ\s+(?=Топография)', ''),
    (r'«СГ Правительственной', '«О Правительственной'),
    (r'\bПри\s+казом', 'Приказом'),
]
_MERGE_EXPLICIT = {
    'за висят': 'зависят', 'за щиты': 'защиты', 'со стоянии': 'состоянии',
    'по мощь': 'помощь', 'по даваемого': 'подаваемого', 'по падания': 'попадания',
    'пе реводе': 'переводе', 'за валенных': 'заваленных', 'слу чаев': 'случаев',
    'напа дения': 'нападения', 'жи тельства': 'жительства', 'уст ройств': 'устройств',
    'срав нительно': 'сравнительно', 'эксп луатации': 'эксплуатации',
    'испы таний': 'испытаний', 'воз духозаборных': 'воздухозаборных',
    'инже нерных': 'инженерных', 'дей ствий': 'действий', 'защи щают': 'защищают',
    'в первые': 'впервые',
}


def repair_text(t):
    """Разлепляет заголовки и склеивает слова, разорванные вёрсткой PDF."""
    v = _vocab()
    for a, b in _REWRITES:
        t = re.sub(a, b, t)
    for a, b in _MERGE_EXPLICIT.items():
        t = t.replace(a, b)

    def _merge(m):
        a, b = m.group(1), m.group(2)
        joined = (a + b).lower().replace('ё', 'е')
        if v.get(joined, 0) >= 2 and v.get(b.lower(), 0) <= 15:
            return a + b
        return m.group(0)

    return re.sub(r'\b([а-яё]{1,4}) ([а-яё]{4,})\b', _merge, t)


def repair_doc(path):
    """Прогоняет repair_text по абзацам с одним текстовым прогоном."""
    from docx import Document as _D
    doc = _D(path)
    fixed = 0
    for par in doc.paragraphs:
        runs = [r for r in par.runs if r.text]
        if len(runs) != 1:
            continue
        src = runs[0].text
        if len(src.split()) < 6:
            continue
        new = repair_text(src)
        if new != src:
            runs[0].text = new
            fixed += 1
    doc.save(path)
    return fixed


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
    _rm = 0 if os.environ.get('NOCLEAN') == '1' else cleanup_doc('ТСП. Ответы на 52 вопроса — по источникам.docx')
    print('вычищено абзацев:', _rm)
    vis = sum(len(p.text.split()) for p in
              Document('ТСП. Ответы на 52 вопроса — по источникам.docx').paragraphs)
    print('слов в файле:', vis, '| часов:', round(vis / 115 / 60, 2),
          '| страниц ≈', round(vis / 316))
    print('НПА в перечне:', len(acts), acts[:3])
    thin = sorted(stats, key=lambda x: x[1])[:6]
    print('самые короткие вопросы:', [(n, w) for n, w in thin])

