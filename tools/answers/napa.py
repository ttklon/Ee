#!/usr/bin/env python3
"""Extract exact article text from NPA HTML files in the repository.

Usage:
  python3 napa.py <filename-substring> <article-number> [--law <name-substring>]

Examples:
  python3 napa.py "КоАП" "19.3"
  python3 napa.py "КоАП" "27.1"
  python3 napa.py "О полиции" "17"
"""
import sys, os, re, glob, html as htmllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]  # EKZ-arena root
NPA_DIRS = [
    ROOT / 'Административная деятельность полиции' / '2. Источники' / '1. Нормативные правовые акты',
]

def find_file(sub: str) -> str:
    cands = []
    for d in NPA_DIRS:
        for p in d.rglob('*'):
            if p.is_file() and sub.lower() in p.name.lower() and p.suffix.lower() in ('.html', '.htm', '.txt'):
                cands.append(p)
    if not cands:
        sys.exit(f'no file matching {sub!r}')
    # prefer shorter path (main folder over "Исходные страницы"), then bigger size
    cands.sort(key=lambda p: (len(p.parts), -p.stat().st_size))
    return str(cands[0])

def strip_html(raw: bytes) -> str:
    try:
        text = raw.decode('utf-8')
    except UnicodeDecodeError:
        text = raw.decode('cp1251', errors='replace')
    text = re.sub(r'(?is)<(script|style).*?</\1>', ' ', text)
    text = re.sub(r'(?i)<br\s*/?>', '\n', text)
    text = re.sub(r'(?i)</(p|div|h\d|li|tr)>', '\n', text)
    text = re.sub(r'<[^>]+>', '', text)
    text = htmllib.unescape(text)
    text = re.sub(r'[ \t\xa0]+', ' ', text)
    text = re.sub(r'\n\s*\n+', '\n', text)
    return text

ART_RE = re.compile(r'(?m)^\s*Статья\s+([0-9]+(?:\.[0-9]+)*)\.?\s')

def extract_articles(text: str, num: str):
    matches = list(ART_RE.finditer(text))
    out = []
    for i, m in enumerate(matches):
        if m.group(1) == num:
            start = m.start()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
            out.append(text[start:end].strip())
    return out

def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    sub, num = sys.argv[1], sys.argv[2]
    path = find_file(sub)
    print(f'### file: {os.path.relpath(path, ROOT)}', file=sys.stderr)
    text = strip_html(open(path, 'rb').read())
    arts = extract_articles(text, num)
    if not arts:
        # try looser search
        idx = text.find(f'Статья {num}')
        if idx >= 0:
            print(text[idx:idx + 4000])
            return
        sys.exit(f'article {num} not found in {path}')
    for a in arts:
        print(a)
        print('=' * 60)

if __name__ == '__main__':
    main()
