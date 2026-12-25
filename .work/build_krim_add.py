# -*- coding: utf-8 -*-
"""Сборка файла «Криминалистика. Дополнительные ответы» в стиле основного файла."""
import re
import shutil
import sys
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

sys.path.insert(0, '.work')
from krim_add_content import ANSWERS, TITLE, SUBTITLE, TARGET  # noqa: E402
from krim_add_extra import EXTRA, EXTRA2, TITLES2, NOTES  # noqa: E402

SRC = 'Криминалистика краткий зачёт.docx'
OUT = 'Криминалистика. Дополнительные ответы.docx'

shutil.copyfile(SRC, '/tmp/_tpl.docx')
doc = Document('/tmp/_tpl.docx')

# --- очищаем тело, оставляя sectPr -------------------------------------
body = doc.element.body
for child in list(body):
    if child.tag.endswith('}sectPr'):
        continue
    body.remove(child)

sectPr = body.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sectPr')


def _para(inner, before_sect=True):
    xml = f'<w:p {nsdecls("w")}>{inner}</w:p>'
    el = parse_xml(xml)
    if before_sect and sectPr is not None:
        sectPr.addprevious(el)
    else:
        body.append(el)
    return el


def runs(text, bold_all=False):
    """Разбор **жирного** в тексте."""
    out = []
    for i, part in enumerate(re.split(r'\*\*', text)):
        if not part:
            continue
        bold = bold_all or (i % 2 == 1)
        rpr = '<w:rPr><w:b/></w:rPr>' if bold else ''
        out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{escape(part)}</w:t></w:r>')
    return ''.join(out)


def title(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def subtitle(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:spacing w:before="0" w:after="360" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def h_caption(text):
    _para('<w:pPr><w:keepNext/><w:widowControl/>'
          '<w:spacing w:before="0" w:after="200" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def toc_item(num, text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:tabs><w:tab w:pos="709" w:val="left"/></w:tabs>'
          '<w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="709" w:hanging="340"/><w:jc w:val="left"/></w:pPr>'
          f'<w:r><w:t xml:space="preserve">{num}.\t{escape(text)}</w:t></w:r>')


def h1(num, text, bid):
    _para('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
          f'<w:bookmarkStart w:id="{bid}" w:name="q{num:03d}"/>'
          f'<w:r><w:t xml:space="preserve">Вопрос {num}. {escape(text)}</w:t></w:r>'
          f'<w:bookmarkEnd w:id="{bid}"/>')


def h2(text):
    _para('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
          f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def lead(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:spacing w:before="40" w:after="160" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/>'
          '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="000000"/></w:pBdr></w:pPr>'
          + runs(text))


def para(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:spacing w:before="40" w:after="120" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="425" w:firstLine="425"/><w:jc w:val="both"/></w:pPr>'
          + runs(text))


def note(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:spacing w:before="120" w:after="120" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="425" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
          f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def bullet(text):
    _para('<w:pPr><w:keepNext w:val="0"/><w:widowControl/>'
          '<w:tabs><w:tab w:pos="709" w:val="left"/></w:tabs>'
          '<w:spacing w:before="0" w:after="60" w:line="240" w:lineRule="auto"/>'
          '<w:ind w:left="709" w:hanging="340"/><w:jc w:val="both"/></w:pPr>'
          '<w:r><w:t>\u2013</w:t><w:tab/></w:r>' + runs(text))


# ---------------------------------------------------------------- сборка
title(TITLE)
subtitle(SUBTITLE)
h_caption('Содержание')
for num, t, _ in ANSWERS:
    toc_item(num, t)

for bid, (num, t, blocks) in enumerate(ANSWERS, start=1):
    h1(num, t, bid)
    extra = EXTRA.get(num, []) + ([('h2', TITLES2[num])] + EXTRA2[num] if EXTRA2.get(num) else [])
    # доп. блоки вставляются перед итоговым абзацем, если ответ им заканчивается
    tail = []
    if extra and blocks and blocks[-1][0] == 'p' and 'итог' not in blocks[-1][1].lower():
        tail = [blocks[-1]]
        blocks = blocks[:-1]
    for kind, text in blocks:
        {'lead': lead, 'h2': h2, 'p': para, 'b': bullet}[kind](text)
    for kind, text in extra:
        {'lead': lead, 'h2': h2, 'p': para, 'b': bullet}[kind](text)
    for kind, text in tail:
        {'lead': lead, 'h2': h2, 'p': para, 'b': bullet}[kind](text)
    if num in NOTES:
        note(NOTES[num])

doc.save(OUT)

# ---------------------------------------------------------------- счёт
d2 = Document(OUT)
cur, words, res = None, 0, []
for p in d2.paragraphs:
    if p.style.name == 'Heading 1':
        if cur is not None:
            res.append((cur, words))
        cur, words = p.text, len(p.text.split())
    elif cur is not None:
        words += len(p.text.split())
if cur is not None:
    res.append((cur, words))

print(f'{"№":>3} слов  мин  | вопрос')
tot = 0
for name, w in res:
    num = re.search(r'Вопрос (\d+)', name).group(1)
    tot += w
    flag = '' if abs(w - TARGET) <= 35 else '  <-- отклоение'
    print(f'{num:>3} {w:>4} {w/130:>5.1f} | {name[:60]}{flag}')
print(f'\nвсего вопросов: {len(res)}, слов: {tot}, время: {tot/130:.1f} мин ({tot/130/60:.2f} ч)')
print(f'среднее на вопрос: {tot/len(res):.0f} слов = {tot/len(res)/130:.1f} мин')
