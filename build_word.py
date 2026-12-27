#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build presentation.docx: the full Persian translation text of the main
presentation (23 slides, from fa_text.py) in the sample template format
(Mixed-Blessings-Translation.pdf):
  - B Nazanin, body 12pt justified RTL, line spacing 1.5
  - Title centered bold 16pt, section headings bold 13pt right-aligned
  - Footnotes as small 10pt paragraphs with a line separator after each
    slide's text (same look as the sample's page footnotes)
  - Page 6.5 x 9.25 inch, 1 inch margins (matches the sample PDF)
Highlights (<span class="hl ...">) are rendered as bold black, like the
sample's monochrome style. Superscript footnote markers are preserved.
"""
import re, sys
sys.path.insert(0, ".")
from fa_text import FA

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

FONT = "B Nazanin"
OUT = "presentation.docx"

# ---------- low-level helpers ----------
def set_run_font(run, size=12, bold=False, superscript=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    if superscript:
        run.font.superscript = True
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    for tag in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(tag), FONT)
    # complex-script size (Persian)
    szCs = rPr.find(qn('w:szCs'))
    if szCs is None:
        szCs = OxmlElement('w:szCs')
        rPr.append(szCs)
    szCs.set(qn('w:val'), str(int(size * 2)))
    # rtl for Persian runs is set per-run by caller via set_rtl_run
    return run

def set_rtl_run(run, rtl=True):
    rPr = run._element.get_or_add_rPr()
    rtl_el = rPr.find(qn('w:rtl'))
    if rtl_el is None:
        rtl_el = OxmlElement('w:rtl')
        rPr.append(rtl_el)
    rtl_el.set(qn('w:val'), '1' if rtl else '0')

def set_paragraph_rtl(p, rtl=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    pPr = p._p.get_or_add_pPr()
    bidi = pPr.find(qn('w:bidi'))
    if bidi is None:
        bidi = OxmlElement('w:bidi')
        pPr.append(bidi)
    bidi.set(qn('w:val'), '1' if rtl else '0')
    p.alignment = align

def add_horizontal_line(paragraph):
    """Add a bottom border (footnote separator line like the sample)."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

def is_rtl_text(s):
    return any('\u0600' <= ch <= '\u06FF' for ch in s)

# ---------- HTML fragment -> runs ----------
# FA fragments use: <h3>, <p>, <p class="li">, <p class="quote">,
# <span class="hl X">, <strong>, <sup>, <div class="foot"><p class="fn">
TOKEN_RE = re.compile(r'<(/?)(h3|p|span|strong|sup|div)(?:\s[^>]*)?>|([^<]+)')

def parse_blocks(fa_html):
    """Split one slide's FA html into blocks: (kind, inner_html).
    kind: 'h3' | 'p' | 'li' | 'quote' | 'foot' (foot inner = list of fn html)
    """
    blocks = []
    # footnotes first (extract whole div)
    foot_m = re.search(r'<div class="foot">(.*?)</div>', fa_html, re.S)
    foot_html = ""
    if foot_m:
        foot_html = foot_m.group(1)
        fa_html = fa_html[:foot_m.start()] + fa_html[foot_m.end():]
    for m in re.finditer(r'<(h3|p)(?:\s+class="([^"]*)")?>(.*?)</\1>', fa_html, re.S):
        tag, cls, inner = m.group(1), (m.group(2) or ""), m.group(3)
        if tag == 'h3':
            blocks.append(('h3', inner))
        elif cls == 'li':
            blocks.append(('li', inner))
        elif cls == 'quote':
            blocks.append(('quote', inner))
        else:
            blocks.append(('p', inner))
    if foot_html:
        fns = re.findall(r'<p class="fn">(.*?)</p>', foot_html, re.S)
        blocks.append(('foot', fns))
    return blocks

def add_runs(paragraph, inner_html, size=12, base_bold=False):
    """Add runs from inner HTML (spans/strong/sup/text) to paragraph."""
    pos = 0
    # tokenize keeping tags
    for m in re.finditer(r'<(/?)(span|strong|sup)(?:\s[^>]*)?>|([^<]+)', inner_html):
        if m.group(3) is not None:
            text = m.group(3)
            if text == "":
                continue
            run = paragraph.add_run(text)
            rtl = is_rtl_text(text)
            set_run_font(run, size=size, bold=base_bold)
            set_rtl_run(run, rtl)
        else:
            closing, tag = m.group(1) == '/', m.group(2)
            if tag == 'sup' and not closing:
                # next text token will be superscript: mark via flag
                # simplest: handle by looking ahead — we set a pending flag
                # implemented below with explicit state
                pass
    # The loop above doesn't track sup/bold state; redo properly:
    # (clear and rebuild)
    # NOTE: this function is replaced by add_runs_stateful below.
    raise RuntimeError("use add_runs_stateful")

def add_runs_stateful(paragraph, inner_html, size=12, base_bold=False):
    bold = base_bold
    sup = False
    # stack for nested spans/strong
    stack = []
    for m in re.finditer(r'<(/?)(span|strong|sup)(?:\s[^>]*)?>|([^<]+)', inner_html):
        if m.group(3) is not None:
            text = m.group(3)
            if text == "":
                continue
            run = paragraph.add_run(text)
            rtl = is_rtl_text(text)
            set_run_font(run, size=size, bold=bold, superscript=sup)
            set_rtl_run(run, rtl)
        else:
            closing, tag = m.group(1) == '/', m.group(2)
            if tag == 'sup':
                stack.append(('sup', sup))
                sup = not closing
                if closing:
                    # restore previous
                    for i in range(len(stack) - 1, -1, -1):
                        if stack[i][0] == 'sup':
                            sup = stack[i][1]
                            stack.pop(i)
                            break
            elif tag in ('span', 'strong'):
                if not closing:
                    stack.append((tag, bold))
                    bold = True  # highlights + strong -> bold (sample style)
                else:
                    for i in range(len(stack) - 1, -1, -1):
                        if stack[i][0] == tag:
                            bold = stack[i][1]
                            stack.pop(i)
                            break

# ---------- build document ----------
doc = Document()
sec = doc.sections[0]
# Match sample PDF page: 6.5 x 9.25 inch, 1" margins
sec.page_width = Inches(6.5)
sec.page_height = Inches(9.25)
sec.top_margin = Inches(1)
sec.bottom_margin = Inches(1)
sec.left_margin = Inches(1)
sec.right_margin = Inches(1)
sec.header_distance = Inches(0.5)
sec.footer_distance = Inches(0.5)

style = doc.styles['Normal']
style.font.name = FONT
style.font.size = Pt(12)
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.5
# complex-script font for Normal style
rPr = style.element.get_or_add_rPr()
rFonts = rPr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = OxmlElement('w:rFonts')
    rPr.append(rFonts)
for tag in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
    rFonts.set(qn(tag), FONT)

def new_para(kind='p', size=12, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             space_before=0, space_after=6, first_line_indent=None,
             left_indent=None, right_indent=None):
    p = doc.add_paragraph()
    set_paragraph_rtl(p, rtl=True, align=align)
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.5
    if first_line_indent is not None:
        pf.first_line_indent = Inches(first_line_indent)
    if left_indent is not None:
        pf.left_indent = Inches(left_indent)
    if right_indent is not None:
        pf.right_indent = Inches(right_indent)
    return p

for si, fa in enumerate(FA):
    blocks = parse_blocks(fa)
    for bi, (kind, inner) in enumerate(blocks):
        if kind == 'h3':
            p = new_para(align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=12, space_after=6)
            add_runs_stateful(p, inner, size=13, base_bold=True)
        elif kind == 'li':
            p = new_para(align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=2,
                         right_indent=0.25)
            add_runs_stateful(p, inner, size=12)
        elif kind == 'quote':
            p = new_para(align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=4, space_after=6,
                         right_indent=0.4, left_indent=0.2)
            add_runs_stateful(p, inner, size=12)
        elif kind == 'foot':
            # separator line paragraph (empty, with bottom border) like sample
            sep = doc.add_paragraph()
            sep.paragraph_format.space_before = Pt(8)
            sep.paragraph_format.space_after = Pt(4)
            add_horizontal_line(sep)
            for fn in inner:
                p = new_para(align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=2)
                add_runs_stateful(p, fn, size=10)
        else:  # 'p'
            # Slide 1 title block: first paragraph centered bold 16
            if si == 0 and bi == 0:
                p = new_para(align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=12)
                add_runs_stateful(p, inner, size=16, base_bold=True)
            elif si == 0 and bi in (1, 2):
                # author / affiliation centered
                p = new_para(align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
                add_runs_stateful(p, inner, size=12, base_bold=(bi == 1))
            elif si == 0 and bi in (3, 6):
                # email / DOI centered, smaller
                p = new_para(align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4)
                add_runs_stateful(p, inner, size=10)
            else:
                p = new_para(align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6)
                add_runs_stateful(p, inner, size=12)

doc.core_properties.title = "موقعیت‌یابی «اخلاق در ریاضیات» — متن کامل ترجمه"
doc.core_properties.subject = "Persian translation of the main presentation (23 slides)"
doc.save(OUT)
print(f"Saved {OUT} from {len(FA)} slides")
