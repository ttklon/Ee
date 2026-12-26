# -*- coding: utf-8 -*-
"""Итоговый чистовой список вопросов к зачёту по ТСП: 30 вопросов, все закрыты."""
import shutil
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

SRC = 'Криминалистика краткий зачёт.docx'   # шаблон стилей
OUT = 'ТСП. Вопросы к зачёту — итоговый список.docx'

TITLE = 'Тактико-специальная подготовка'
SUBTITLE = ('Вопросы к зачёту — 30 вопросов, все закрыты. Жирным выделены вопросы, '
            'которых в файле «Краткие ответы 1–104» нет: они дописываются в конец '
            'файла ответов под № 105–114')

THEMES = [
    ('Тема 1. Топография, карта, ориентирование (вопросы 1–10)', [
        (1, 'Тактические свойства местности.', 'ok', '№ 25, 68'),
        (2, 'Подготовка карты (выбор, наклейка, складывание, подъём).', 'add', 105, 'дополняет № 70'),
        (3, 'Определение карты, масштабы карт.', 'ok', '№ 61, 48'),
        (4, 'Определение географических и прямоугольных координат.', 'ok', '№ 20, 42, 75'),
        (5, 'Условные знаки ОВД и их цвета.', 'ok', '№ 62, 65'),
        (6, 'Обход препятствий на маршруте и движение по азимутам.', 'add', 106, 'дополняет № 78'),
        (7, 'Рабочая карта и требования к её оформлению.', 'ok', '№ 69, 70'),
        (8, 'Измерения на топографической карте: расстояния, дирекционный угол, крутизна скатов.',
         'ok', '№ 74, 46, 67'),
        (9, 'Компас: назначение, состав и ориентирование по компасу.', 'ok', '№ 23, 63'),
        (10, 'Виды чрезвычайных ситуаций природного и техногенного характера.', 'ok', '№ 79, 80'),
    ]),
    ('Тема 2. Чрезвычайные ситуации, оружие массового поражения, гражданская оборона (вопросы 11–20)', [
        (11, 'Определение и задачи гражданской обороны.', 'add', 107, ''),
        (12, 'Назначение и работа с ДП-5.', 'ok', '№ 90'),
        (13, 'Назначение и работа ВПХР.', 'ok', '№ 91'),
        (14, 'Назначение и работа с ДП-22.', 'add', 108, ''),
        (15, 'Определение ядерного, химического и биологического оружия и их характеристика.',
         'ok', '№ 81, 82, 83'),
        (16, 'Поражающие факторы ядерного оружия и защита от них.', 'ok', '№ 82, 84'),
        (17, 'Назначение и порядок применения ОЗК.', 'ok', '№ 92'),
        (18, 'Назначение и порядок применения противогаза.', 'ok', '№ 93'),
        (19, 'Коллективные средства защиты от ОМП, виды и их характеристика.', 'ok', '№ 85'),
        (20, 'Определение частичной и полной обработки.', 'ok', '№ 87, 88, 89'),
    ]),
    ('Тема 3. Специальные операции, ППС, общевойсковой бой, управление (вопросы 21–30)', [
        (21, 'Сигналы оповещения по ГО и действия по ним.', 'add', 109, ''),
        (22, 'Сущность и характерные черты современного боя.', 'add', 110, ''),
        (23, 'Понятие о комплексном огневом поражении.', 'add', 111, ''),
        (24, 'Назначение и задачи ППС.', 'add', 112, ''),
        (25, 'Виды нарядов ППС.', 'ok', '№ 104'),
        (26, 'Общевойсковой бой, виды и его черты.', 'add', 113, ''),
        (27, 'Порядок уяснения и оценки обстановки.', 'ok', '№ 9, 37'),
        (28, 'Содержание управленческого решения.', 'ok', '№ 43'),
        (29, 'Методика принятия управленческого решения.', 'add', 114, 'дополняет № 36'),
        (30, 'Практические задания: определение координат, построение маршрута по карте, '
             'применение ОЗК и противогаза.', 'ok', '№ 20, 42, 75, 78, 92, 93'),
    ]),
]

def _norm(r):
    if r[2] == 'ok':
        return (r[0], r[1], 'ok', r[3], '', '')
    return (r[0], r[1], 'add', '', r[3], r[4] if len(r) > 4 else '')


THEMES = [(t, [_norm(r) for r in items]) for t, items in THEMES]

shutil.copyfile(SRC, '/tmp/_tpl3.docx')
doc = Document('/tmp/_tpl3.docx')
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


def h2(t):
    _p('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
       f'<w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


def item(num, text, status, ref, newnum=None, add=None):
    bold = '<w:b/>' if status == 'add' else ''
    mark = '<w:b/>' if status == 'add' else ''
    if status == 'ok':
        tail = f' — есть, {ref}'
    else:
        tail = f' — добавлено, № {newnum}' + (f' ({add})' if add else '')
    _p('<w:pPr><w:widowControl/>'
       '<w:tabs><w:tab w:pos="510" w:val="left"/></w:tabs>'
       '<w:spacing w:before="0" w:after="80" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="510" w:hanging="510"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:rPr>{bold}</w:rPr><w:t xml:space="preserve">{num}. {escape(text)}</w:t></w:r>'
       f'<w:r><w:rPr><w:i/>{mark}<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{escape(tail)}</w:t></w:r>')


def note(t):
    _p('<w:pPr><w:widowControl/><w:spacing w:before="120" w:after="120" w:line="240" w:lineRule="auto"/>'
       '<w:ind w:left="0" w:firstLine="709"/><w:jc w:val="both"/></w:pPr>'
       f'<w:r><w:sz w:val="24"/><w:t xml:space="preserve">{escape(t)}</w:t></w:r>')


title(TITLE)
subtitle(SUBTITLE)

for theme, items in THEMES:
    h2(theme)
    for row in items:
        item(*row)

h2('Дописать в файл ответов (№ 105–114)')
n = 0
for theme, items in THEMES:
    for num, text, status, ref, newnum, add in items:
        if status != 'add':
            continue
        n += 1
        _p('<w:pPr><w:widowControl/>'
           '<w:tabs><w:tab w:pos="510" w:val="left"/></w:tabs>'
           '<w:spacing w:before="0" w:after="80" w:line="240" w:lineRule="auto"/>'
           '<w:ind w:left="510" w:hanging="510"/><w:jc w:val="both"/></w:pPr>'
           f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{newnum}. {escape(text)}</w:t></w:r>'
           f'<w:r><w:rPr><w:i/><w:sz w:val="22"/></w:rPr>'
           f'<w:t xml:space="preserve"> — вопрос {num} перечня</w:t></w:r>')

note('Сверка: файл «Тактико-специальная подготовка. Краткие ответы 1–104» — 104 вопроса; '
     '20 вопросов перечня закрыто полностью (номера ответов указаны в списке), '
     '10 вопросов в файле ответов отсутствуют или закрыты не полностью и дописываются под № 105–114. '
     'Группировка по трём темам восстановлена по содержанию перечня.')

doc.save(OUT)
print('saved:', OUT, '| добавлено:', n, '| всего вопросов:', sum(len(i) for _, i in THEMES))
