#!/usr/bin/env python3
"""Build the answers DOCX from markdown batch files.

Reads batch files (default: <discipline>/3. Новые ответы/src/batch-*.md),
assembles them in file order into a Word document styled exactly like the
approved pilot (PT Astra Serif, Title/Heading1/Heading2 styles, TOC with
internal hyperlinks, page numbers in footer).

Markdown subset:
  # Вопрос N. <title>      -> Heading 1 + bookmark qN
  ## <subtitle>            -> Heading 2
  <paragraph>              -> Normal, with **bold**, *italic*, __underline__

Usage:
  python3 build_docx.py <src_dir> <out_docx> [--template <pilot.docx>]
"""
import re, sys, glob, os, json
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = Path(__file__).resolve().parents[2]
DEFAULT_TEMPLATE = ROOT / 'Административная деятельность полиции' / '3. Новые ответы' / 'Пилот АДП.docx'

INLINE = re.compile(r'(\*\*.+?\*\*|\*[^*]+?\*|__.+?__)')

def add_runs(par, text):
    for part in INLINE.split(text):
        if not part:
            continue
        if part.startswith('**') and part.endswith('**') and len(part) > 4:
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith('__') and part.endswith('__') and len(part) > 4:
            r = par.add_run(part[2:-2]); r.underline = True
        elif part.startswith('*') and part.endswith('*') and len(part) > 2:
            r = par.add_run(part[1:-1]); r.italic = True
        else:
            par.add_run(part)

def clear_body(doc):
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

def ensure_sectpr_last(doc):
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    if sectPr is not None and list(body)[-1] is not sectPr:
        body.remove(sectPr)
        body.append(sectPr)

def add_bookmark(par, name, bid):
    start = OxmlElement('w:bookmarkStart')
    start.set(qn('w:id'), str(bid))
    start.set(qn('w:name'), name)
    end = OxmlElement('w:bookmarkEnd')
    end.set(qn('w:id'), str(bid))
    par._p.insert(0, start)
    par._p.append(end)

def add_hyperlink(par, anchor, text):
    link = OxmlElement('w:hyperlink')
    link.set(qn('w:anchor'), anchor)
    link.set(qn('w:history'), '1')
    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    run.append(t)
    link.append(run)
    par._p.append(link)

def parse_batches(src_dir):
    answers = []  # list of dicts: {num, title, blocks:[(h2|None, [paras])]}
    for path in sorted(glob.glob(str(Path(src_dir) / 'batch-*.md'))):
        cur = None
        h2 = None
        for raw in open(path, encoding='utf8'):
            line = raw.rstrip('\n')
            if not line.strip():
                continue
            m = re.match(r'^#\s+Вопрос\s+(\d+)\.\s*(.*)$', line.strip())
            if m:
                cur = {'num': int(m.group(1)), 'title': m.group(2).strip(), 'blocks': []}
                h2 = None
                cur['blocks'].append((None, []))
                answers.append(cur)
                continue
            if cur is None:
                continue
            if line.startswith('## '):
                h2 = line[3:].strip()
                cur['blocks'].append((h2, []))
                continue
            if cur['blocks'][-1][0] is None and not cur['blocks'][-1][1]:
                cur['blocks'][-1] = (None, [line.strip()])
            else:
                if cur['blocks'][-1][0] is None:
                    cur['blocks'][-1] = (None, cur['blocks'][-1][1] + [line.strip()])
                else:
                    cur['blocks'][-1][1].append(line.strip())
    return answers

def word_count(doc):
    return sum(len(p.text.split()) for p in doc.paragraphs)

def main():
    args = [a for a in sys.argv[1:]]
    template = str(DEFAULT_TEMPLATE)
    order_file = None
    title = 'Административная деятельность полиции'
    subtitle = 'Краткие ответы на вопросы 1–149'
    if '--template' in args:
        i = args.index('--template')
        template = args[i + 1]
        del args[i:i + 2]
    if '--order' in args:
        i = args.index('--order')
        order_file = args[i + 1]
        del args[i:i + 2]
    if '--title' in args:
        i = args.index('--title')
        title = args[i + 1]
        del args[i:i + 2]
    if '--subtitle' in args:
        i = args.index('--subtitle')
        subtitle = args[i + 1]
        del args[i:i + 2]
    if len(args) != 2:
        sys.exit(__doc__)
    src_dir, out_docx = args

    answers = parse_batches(src_dir)
    if not answers:
        sys.exit('no answers found in ' + src_dir)
    nums = [a['num'] for a in answers]
    assert len(set(nums)) == len(nums), f'duplicate question numbers: {nums}'
    if order_file:
        order = json.load(open(order_file, encoding='utf8'))
        pos = {n: i for i, n in enumerate(order)}
        missing_pos = [n for n in nums if n not in pos]
        if missing_pos:
            sys.exit(f'questions not in shuffle order: {missing_pos}')
        answers.sort(key=lambda a: pos[a['num']])

    doc = Document(template)
    clear_body(doc)

    # Title block
    p = doc.add_paragraph(title, style='Title')
    p = doc.add_paragraph(subtitle)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph('Порядок изучения вразноброс · полнота ответов — по нормативным правовым актам и учебникам репозитория')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph('Объём — не более 10 часов чтения при 130 словах в минуту')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # TOC
    doc.add_paragraph('Содержание', style='Heading 2')
    for a in answers:
        par = doc.add_paragraph()
        par.paragraph_format.first_line_indent = Pt(0)
        add_hyperlink(par, f"q{a['num']}", f"{a['num']}.\t{a['title']}")

    # Answers
    bid = 1000
    for a in answers:
        h1 = doc.add_paragraph(style='Heading 1')
        h1.add_run(f"Вопрос {a['num']}. {a['title']}")
        add_bookmark(h1, f"q{a['num']}", bid)
        bid += 1
        for h2, paras in a['blocks']:
            if h2:
                doc.add_paragraph(h2, style='Heading 2')
            for text in paras:
                par = doc.add_paragraph()
                add_runs(par, text)

    ensure_sectpr_last(doc)
    os.makedirs(os.path.dirname(out_docx), exist_ok=True)
    doc.save(out_docx)

    wc = word_count(doc)
    hours = wc / 130 / 60
    report = {
        'file': out_docx,
        'answers': len(answers),
        'words': wc,
        'reading_hours': round(hours, 2),
        'limit_hours': 10.0,
        'ok': hours <= 10.0,
    }
    print(json.dumps(report, ensure_ascii=False, indent=1))
    # per-answer word counts
    per = {}
    cur = None
    for p in doc.paragraphs:
        if p.style.name == 'Heading 1':
            m = re.match(r'Вопрос (\d+)\.', p.text)
            cur = m.group(1) if m else None
            per[cur] = 0
        elif cur:
            per[cur] = per.get(cur, 0) + len(p.text.split())
    json.dump(per, open(str(Path(out_docx).with_suffix('.per.json')), 'w'))

if __name__ == '__main__':
    main()
