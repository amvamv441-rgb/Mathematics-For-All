# -*- coding: utf-8 -*-
"""Inline everything index.html needs into one self-contained mobile file."""
import base64, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'index.html')
OUT = os.path.join(ROOT, 'mobile-upload/index.html')

def b64(path):
    with open(path, 'rb') as f:
        return base64.b64encode(f.read()).decode()

def mime(path):
    if path.endswith('.woff2'): return 'font/woff2'
    if path.endswith('.ttf'): return 'font/ttf'
    if path.endswith('.js'): return 'text/javascript'
    return 'application/octet-stream'

html = open(SRC, encoding='utf-8').read()

# 1) inline slides-data.js
data = open(os.path.join(ROOT, 'assets/slides-data.js'), encoding='utf-8').read()
html = html.replace('<script src="assets/slides-data.js"></script>',
                    '<script>\n' + data + '</script>')

# 2) inline fonts as data URIs
for name in ['BNazanin.woff2', 'BNazanin.ttf', 'BNazaninBold.woff2', 'BNazaninBold.ttf']:
    p = f'assets/fonts/{name}'
    if os.path.exists(os.path.join(ROOT, p)):
        html = html.replace(f'url("{p}")', f'url("data:{mime(p)};base64,{b64(os.path.join(ROOT, p))}")')

# 3) keep the four downloadable files working inside a single file
os.makedirs(os.path.join(ROOT, 'mobile-upload'), exist_ok=True)
for name in ['assets/presentation.pdf', 'assets/presentation.docx',
             'assets/main-presentation.pdf', 'assets/previous-presentation.pdf']:
    p = os.path.join(ROOT, name)
    if os.path.exists(p):
        html = html.replace(f'href="{name}"', f'href="data:application/octet-stream;base64,{b64(p)}" download="{os.path.basename(name)}"')

with open(OUT, 'w', encoding='utf-8') as f:
    f.write(html)
print('Wrote', OUT, f'({os.path.getsize(OUT):,} bytes)')
