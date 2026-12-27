# -*- coding: utf-8 -*-
"""Файл для чтения по ТСП: 52 вопроса, ~48 300 слов (7 часов при 115 сл/мин)."""
import glob
import re
import shutil
import sys
from xml.sax.saxutils import escape

from docx import Document
sys.path.insert(0, '.work')
from tsp_corpus import Picker, keywords
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

TPL = 'Криминалистика краткий зачёт.docx'
OUT = 'ТСП. Вопросы к зачёту — 52 ответа для чтения.docx'
CAP = int(sys.argv[1]) if len(sys.argv) > 1 else 1500   # максимум слов на вопрос
MIN = int(sys.argv[2]) if len(sys.argv) > 2 else 700     # минимум слов на вопрос
TARGET_HI = int(sys.argv[3]) if len(sys.argv) > 3 else 1000   # цель для вопросов 31–52
FILL = len(sys.argv) > 4 and sys.argv[4] == 'fill'            # добор из PDF (по умолчанию выкл.)

# ---------------------------------------------------------------- источники
MAP = {
 1: [25, 68], 2: [70, 69], 3: [61, 48, 71], 4: [20, 42, 75], 5: [62, 65], 6: [78, 45],
 7: [69, 70], 8: [74, 46, 67], 9: [23, 63], 10: [79, 80], 11: [], 12: [90], 13: [91],
 14: [], 15: [81, 83], 16: [82, 84], 17: [92], 18: [93], 19: [85], 20: [87, 88, 89],
 21: [], 22: [], 23: [], 24: [], 25: [104], 26: [], 27: [9, 37], 28: [43, 19], 29: [36],
 30: [20, 42], 31: [3], 32: [5, 39], 33: [11], 34: [2, 6, 8, 10, 12, 27, 28, 38, 40],
 35: [19, 43, 34], 36: [34], 37: [7, 36], 38: [26, 57, 58, 59, 60], 39: [18, 52, 53, 54, 55, 56],
 40: [14, 16, 22], 41: [17, 21, 41], 42: [66, 67], 43: [45, 76], 44: [44, 64], 45: [71, 72],
 46: [86], 47: [89], 48: [94, 95, 96, 100], 49: [97, 99, 101, 102], 50: [1, 13, 15],
 51: [29, 30, 31, 47], 52: [49, 73, 77],
}

QUESTIONS = {}
for line in open('.work/tsp_questions.txt', encoding='utf-8'):
    if '|' in line:
        n, t = line.rstrip('\n').split('|', 1)
        QUESTIONS[int(n)] = t.strip()

THEMES = {1: 'ТОПОГРАФИЯ, КАРТА, ОРИЕНТИРОВАНИЕ',
          11: 'ЧРЕЗВЫЧАЙНЫЕ СИТУАЦИИ, ОРУЖИЕ МАССОВОГО ПОРАЖЕНИЯ, ГРАЖДАНСКАЯ ОБОРОНА',
          21: 'ППС, ОБЩЕВОЙСКОВОЙ БОЙ, УПРАВЛЕНИЕ',
          31: 'СПЕЦИАЛЬНАЯ ОПЕРАЦИЯ',
          39: 'МАССОВЫЕ БЕСПОРЯДКИ И МАССОВЫЕ МЕРОПРИЯТИЯ',
          42: 'ТОПОГРАФИЯ: РЕЛЬЕФ, АЗИМУТЫ, ОРИЕНТИРОВАНИЕ',
          46: 'ОРУЖИЕ МАССОВОГО ПОРАЖЕНИЯ И ГРАЖДАНСКАЯ ОБОРОНА',
          48: 'ОБЩЕВОЙСКОВОЙ БОЙ',
          50: 'ЗАЛОЖНИКИ И УПРАВЛЕНИЕ ОПЕРАЦИЕЙ'}

# файл ответов репозитория
repo = {}
for f in sorted(glob.glob('answers/Тактико-специальная подготовка/batch-*.md')):
    cur = None
    for line in open(f, encoding='utf-8'):
        m = re.match(r'#\s*Вопрос\s+(\d+)\.', line)
        if m:
            cur = int(m.group(1))
            repo[cur] = []
        elif cur is not None and line.strip():
            repo[cur].append(line.rstrip())

# конспект
kons = {}
for block in re.split(r'\n(?=\d+\|)', open('.work/konspekt_src.txt', encoding='utf-8').read().strip()):
    lines = [l.rstrip() for l in block.strip().split('\n') if l.strip()]
    head = lines[0].split('|')
    num = int(head[0])
    rest = lines[1:]
    lead = ''
    if rest and not rest[0].startswith('- '):
        lead = rest[0].strip()
        rest = rest[1:]
    kons[num] = (lead, [l[2:].strip() for l in rest if l.startswith('- ')])

# новые ответы (для вопросов без текста в файле ответов)
new = {}
for block in re.split(r'\n(?=\d+\|)', open('.work/tsp_new_answers.txt', encoding='utf-8').read().strip()):
    lines = [l.rstrip() for l in block.strip().split('\n') if l.strip()]
    num = int(lines[0].split('|')[0])
    new[num] = [l.strip() for l in lines[1:]]


PROSE3 = {}
for _blk in re.split(r'\n(?=\d+\|)', open('.work/tsp_prose3.txt', encoding='utf-8').read().strip()):
    _lines = [l.rstrip() for l in _blk.strip().split('\n') if l.strip()]
    PROSE3[int(_lines[0].split('|')[0])] = [l.strip() for l in _lines[1:]]

PROSE2 = {}
for _blk in re.split(r'\n(?=\d+\|)', open('.work/tsp_prose2.txt', encoding='utf-8').read().strip()):
    _lines = [l.rstrip() for l in _blk.strip().split('\n') if l.strip()]
    PROSE2[int(_lines[0].split('|')[0])] = [l.strip() for l in _lines[1:]]

PROSE = {}
for _blk in re.split(r'\n(?=\d+\|)', open('.work/tsp_prose.txt', encoding='utf-8').read().strip()):
    _lines = [l.rstrip() for l in _blk.strip().split('\n') if l.strip()]
    PROSE[int(_lines[0].split('|')[0])] = [l.strip() for l in _lines[1:]]


def repo_blocks(ns):
    """Абзацы из файла ответов: ('h', заголовок) и ('p', текст)."""
    out = []
    for n in ns:
        for line in repo.get(n, []):
            if line.startswith('## '):
                out.append(('h', line[3:].strip()))
            elif line.startswith('### '):
                out.append(('i', line[4:].strip()))
            else:
                t = line.strip()
                if t:
                    out.append(('p', t))
    return out


# ---------------------------------------------------------------- документ
shutil.copyfile(TPL, '/tmp/_read.docx')
doc = Document('/tmp/_read.docx')
body = doc.element.body
for child in list(body):
    if child.tag.endswith('}sectPr'):
        continue
    body.remove(child)
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
sectPr = body.find(W + 'sectPr')


def _p(inner):
    el = parse_xml(f'<w:p {nsdecls("w")}>{inner}</w:p>')
    sectPr.addprevious(el)
    return el


def title(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
       f'<w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def subtitle(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="360" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
       f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def theme(t):
    _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def h1(t):
    _p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def lead(t):
    t = t.replace('**', '')
    _p('<w:pPr><w:widowControl/>'
       '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="auto"/></w:pBdr>'
       '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def bullet(t):
    t = t.replace('**', '')
    _p('<w:pPr><w:widowControl/><w:tabs><w:tab w:pos="709" w:val="left"/></w:tabs>'
       '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="709" w:hanging="340"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">–\t{escape(t)}</w:t></w:r>')


def para(t):
    t = t.replace('**', '').replace('napalm', 'напалм').replace('Napalm', 'Напалм')
    _p('<w:pPr><w:widowControl/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def subhead(t):
    _p('<w:pPr><w:widowControl/><w:keepNext/>'
       '<w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def note(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="240" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def wc(s):
    return len(s.split())


title('Тактико-специальная подготовка')
subtitle('Ответы на 52 вопроса к зачёту — для чтения')

total = 0
report = []
PICKER = Picker()
for num in range(1, 53):
    if num in THEMES:
        theme(THEMES[num])
    h1(f'Вопрос {num}. {QUESTIONS[num]}')
    lw = 0
    ld, bl = kons[num]
    if PROSE.get(num):
        paras = PROSE[num]
        lead(paras[0])
        lw += wc(paras[0])
        for t in paras[1:]:
            if lw >= CAP:
                break
            para(t)
            lw += wc(t)
        for t in PROSE2.get(num, []):
            if lw >= CAP:
                break
            para(t)
            lw += wc(t)
        bl = []
    else:
        if ld:
            lead(ld)
            lw += wc(ld)
        for b in bl:
            bullet(b)
            lw += wc(b)

    lead_key = re.sub(r'\W+', '', ld.lower())[:70]
    if PROSE.get(num):
        pass
    elif new.get(num):
        subhead('Содержание вопроса')
        for t in new[num]:
            if lw >= CAP:
                break
            import difflib
            if difflib.SequenceMatcher(None, re.sub(r'\W+', '', t.lower())[:160],
                                       re.sub(r'\W+', '', (ld or '').lower())[:160]).ratio() > 0.7:
                continue   # повтор лида
            para(t)
            lw += wc(t)
    else:
        blocks = repo_blocks(MAP[num])
        cap = CAP if PROSE.get(num) else 100000
        started = False
        for kind, t in blocks:
            if lw >= cap:
                break
            if kind == 'h':
                subhead(t)
                started = True
            elif kind == 'i':
                subhead(t)
            else:
                para(t)
                lw += wc(t)
    for t in PROSE3.get(num, []):
        if lw >= CAP:
            break
        para(t)
        lw += wc(t)

    goal = TARGET_HI if PROSE.get(num) else MIN + 150
    if FILL and lw < goal:
        kw = keywords(QUESTIONS[num], ld, ' '.join(bl), ' '.join(new.get(num, [])),
                      ' '.join(PROSE.get(num, [])))
        picked = PICKER.pick(kw, CAP, goal - lw, min_score=4)
        if picked:
            subhead('Дополнительно по материалам кафедры')
        for t in picked:
            if lw >= goal:
                break
            para(t)
            lw += wc(t)

    total += lw
    report.append((num, lw))

note('Объём: 52 вопроса. Источники: презентации кафедры тактико-специальной подготовки '
     '(темы 1–19), учебник «Специальная тактика», учебные пособия по топографической подготовке '
     'и защите от оружия массового поражения, нормативные акты МВД России, а также краткие ответы '
     'по 104 вопросам. Объём рассчитан на 7 часов чтения со скоростью 115 слов в минуту.')

doc.save(OUT)
print('сохранено:', OUT)
print('всего слов:', total, '| ≈ часов чтения (115 сл/мин):', round(total / 115 / 60, 2))
print('слов в абзацах файла:', sum(wc(p.text) for p in doc.paragraphs))
thin = [r for r in report if r[1] < 700]
print('вопросов с объёмом < 700 слов:', thin)
print('макс/мин:', max(report, key=lambda r: r[1]), min(report, key=lambda r: r[1]))
