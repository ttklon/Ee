# -*- coding: utf-8 -*-
"""Чистовой перечень вопросов к зачёту по ТСП, которых нет в файле ответов."""
import shutil
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

SRC = 'Криминалистика краткий зачёт.docx'   # шаблон стилей
OUT = 'ТСП. Вопросы к зачёту — дописать в ответы (105–114).docx'

TITLE = 'Тактико-специальная подготовка'
SUBTITLE = ('Вопросы к зачёту, которых нет в файле «Краткие ответы 1–104». '
            'Дописать в конец файла ответов под № 105–114')

THEMES = [
    ('Топография, карта, ориентирование', [
        (105, 'Подготовка карты (выбор, наклейка, складывание, подъём).', 2),
        (106, 'Обход препятствий на маршруте и движение по азимутам.', 6),
    ]),
    ('Чрезвычайные ситуации, оружие массового поражения, гражданская оборона', [
        (107, 'Определение и задачи гражданской обороны.', 11),
        (108, 'Назначение и работа с ДП-22.', 14),
        (109, 'Сигналы оповещения по ГО и действия по ним.', 21),
    ]),
    ('Специальные операции, ППС, общевойсковой бой, управление', [
        (110, 'Сущность и характерные черты современного боя.', 22),
        (111, 'Понятие о комплексном огневом поражении.', 23),
        (112, 'Назначение и задачи ППС.', 24),
        (113, 'Общевойсковой бой, виды и его черты.', 26),
        (114, 'Методика принятия управленческого решения.', 29),
    ]),
]

shutil.copyfile(SRC, '/tmp/_tpl4.docx')
doc = Document('/tmp/_tpl4.docx')
body = doc.element.body
for child in list(body):
    if child.tag.endswith('}sectPr'):
        continue
    body.remove(child)
sectPr = body.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sectPr')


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


def h2(t):
    _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def item(num, text, ref):
    _p('<w:pPr><w:widowControl/>'
       '<w:tabs><w:tab w:pos="560" w:val="left"/></w:tabs>'
       '<w:spacing w:before="0" w:after="80" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="560" w:hanging="560"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{num}. {escape(text)}</w:t></w:r>'
       f'<w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr>'
       f'<w:t xml:space="preserve"> — вопрос {ref} перечня</w:t></w:r>')


def note(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="240" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:sz w:val="24"/><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


title(TITLE)
subtitle(SUBTITLE)

total = 0
for theme, items in THEMES:
    h2(theme)
    for num, text, ref in items:
        item(num, text, ref)
        total += 1

note('Остальные 20 вопросов перечня закрыты ответами № 1–104, их номера указаны '
     'в файле «ТСП. Вопросы к зачёту — итоговый список.docx».')

doc.save(OUT)
print('saved:', OUT, '| вопросов:', total)
