# -*- coding: utf-8 -*-
"""Build assets/slides-data.js: bilingual TEXT for the 23 source slides.
EN comes straight from the PDF text layer (faithful, colour-coded).
FA is the faithful transcription in tools/fa_text.py.
"""
import json, html, fitz, os, sys
sys.path.insert(0, os.path.dirname(__file__))
from fa_text import FA

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PDF = os.path.join(ROOT, 'assets/main-presentation.pdf')
OUT = os.path.join(ROOT, 'assets/slides-data.js')

EN_CLIP = fitz.Rect(36, 25, 360, 378)
COLOR = {0xe69a00:'amber', 0x0070c0:'blue', 0x00a550:'green', 0x7030a0:'violet',
         0xff0000:'red', 0xc2185b:'rose', 0x0e7c86:'teal', 0x333333:'gray'}

def run_html(s):
    t = html.escape(s['text'])
    bold = 'Bold' in s['font']
    small = s['size'] < 10.4          # superscript footnote markers
    col = COLOR.get(s['color'])
    if col: t = f'<span class="hl {col}">{t}</span>'
    if bold: t = f'<strong>{t}</strong>'
    if small: t = f'<sup>{t}</sup>'
    return t

def build_en(page):
    data = page.get_text('dict', clip=EN_CLIP)
    paras, foot_lines = [], []
    for b in data['blocks']:
        if b.get('type') != 0: continue
        lines = sorted((l for l in b['lines'] if any(s['text'].strip() for s in l['spans'])),
                       key=lambda l: l['bbox'][1])
        buf, prev_y, quote = [], None, False
        def flush():
            nonlocal buf, quote
            if buf:
                txt = ' '.join(buf).replace('  ', ' ').strip()
                if txt:
                    cls = ' class="quote"' if quote else ''
                    paras.append(f'<p{cls}>{txt}</p>')
                buf, quote = [], False
        for l in lines:
            spans = sorted((s for s in l['spans'] if s['text'].strip()), key=lambda s: s['bbox'][0])
            sz = max(s['size'] for s in spans)
            if sz >= 12.9 and all(s['color'] == 0x0e7c86 for s in spans):
                continue  # running head “ORIGINAL TEXT” is rendered by the site label
            y = l['bbox'][1]
            if sz < 10.5 or all(s['color'] == 0x333333 for s in spans):
                flush()
                foot_lines.append(''.join(run_html(s) for s in spans))
                continue
            joined = ''.join(run_html(s) for s in spans)
            plain = ''.join(s['text'] for s in spans).strip()
            is_list = plain.startswith(('–', '-', '•'))
            if prev_y is not None and (y - prev_y > 22) and not is_list and buf:
                flush()
            if is_list:
                flush()
                paras.append(f'<p class="li">{joined}</p>')
                prev_y = y
                continue
            if not buf and paras and paras[-1].endswith('</p>') and 'class="li"' in paras[-1] \
               and prev_y is not None and (y - prev_y) <= 22:
                paras[-1] = paras[-1][:-4] + ' ' + joined + '</p>'  # wrapped list line
                prev_y = y
                continue
            if plain.startswith(('[', '“[')) and not buf:
                quote = True
            buf.append(joined)
            prev_y = y
        flush()
    out = ''.join(paras)
    if foot_lines:
        out += '<div class="foot">' + ''.join(f'<p class="fn">{t}</p>' for t in foot_lines) + '</div>'
    return out

doc = fitz.open(PDF)
slides = []
for i in range(23):
    en = build_en(doc[i])
    slides.append({'en': en, 'fa': FA[i]})

js = 'window.mainSlideData = ' + json.dumps(slides, ensure_ascii=False) + ';\n'
with open(OUT, 'w', encoding='utf-8') as f:
    f.write(js)
print('wrote', OUT, f'{len(js)/1024:.0f} KB', '—', len(slides), 'slides')
