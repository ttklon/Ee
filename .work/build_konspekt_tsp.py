# -*- coding: utf-8 -*-
"""Конспект по ТСП: 52 вопроса, 1 вопрос ≈ 0,4 страницы А4."""
import re
import shutil
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

SRC_TPL = 'Криминалистика краткий зачёт.docx'
SRC_TXT = '.work/konspekt_src.txt'
OUT = 'ТСП. Конспект к зачёту — 52 вопроса.docx'

TITLE = 'Тактико-специальная подготовка'
SUBTITLE = 'Конспект к зачёту — 52 вопроса'

THEMES = {
    1: 'Топография, карта, ориентирование'.upper(),
    11: 'Чрезвычайные ситуации, оружие массового поражения, гражданская оборона'.upper(),
    21: 'ППС, общевойсковой бой, управление'.upper(),
    31: 'Специальная операция'.upper(),
    39: 'Массовые беспорядки и массовые мероприятия'.upper(),
    42: 'Топография: рельеф, азимуты, ориентирование'.upper(),
    46: 'Оружие массового поражения и гражданская оборона'.upper(),
    48: 'Общевойсковой бой'.upper(),
    # вопрос 50 относится к спецоперации — отдельного заголовка не требует
    50: 'Заложники и управление операцией'.upper(),
}


def parse(path):
    txt = open(path, encoding='utf-8').read().strip()
    blocks = [b for b in re.split(r'\n(?=\d+\|)', txt) if b.strip()]
    out = []
    for b in blocks:
        lines = [l.rstrip() for l in b.strip().split('\n') if l.strip()]
        head = lines[0].split('|')
        num = int(head[0])
        question = head[1].strip()
        rest = lines[1:]
        lead = ''
        if rest and not rest[0].startswith('- '):
            lead = rest[0].strip()
            rest = rest[1:]
        bullets = [l[2:].strip() for l in rest if l.startswith('- ')]
        out.append((num, question, lead, bullets))
    out.sort()
    return out


shutil.copyfile(SRC_TPL, '/tmp/_konspekt.docx')
doc = Document('/tmp/_konspekt.docx')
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


def question(t):
    _p('<w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore w:val="0"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def lead(t):
    _p('<w:pPr><w:widowControl/>'
       f'<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="auto"/></w:pBdr>'
       '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="425" w:right="0" w:firstLine="0"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def bullet(t):
    _p('<w:pPr><w:widowControl/>'
       '<w:tabs><w:tab w:pos="709" w:val="left"/></w:tabs>'
       '<w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="709" w:hanging="340"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">–\t{escape(t)}</w:t></w:r>')


def note(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="240" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


items = parse(SRC_TXT)
title(TITLE)
subtitle(SUBTITLE)

words = 0
for num, q, ld, bl in items:
    if num in THEMES:
        theme(THEMES[num])
    question(f'Вопрос {num}. {q}')
    lead(ld)
    words += len(q.split()) + len(ld.split())
    for b in bl:
        bullet(b)
        words += len(b.split())
    if len(bl) not in (4, 5):
        print('внимание: у вопроса', num, 'пунктов:', len(bl))

note('Конспект: 52 вопроса, по 4–5 пунктов на вопрос. Составлен по презентациям кафедры '
     'тактико-специальной подготовки, учебнику «Специальная тактика», учебным пособиям '
     'по топографической подготовке и защите от оружия массового поражения, '
     'нормативным актам МВД России; ответы на вопросы 1–30 соответствуют перечню к зачёту.')

doc.save(OUT)
print('сохранено:', OUT)
print('вопросов:', len(items), '| слов:', words, '| ≈ страниц:', round(words / 320 + 0.45, 1))
