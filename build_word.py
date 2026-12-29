#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build presentation.docx: the full Persian translation of the main presentation
as ONE continuous text, formatted like the uploaded sample
(Mixed-Blessings-Translation.pdf):

  * page 6.5 x 9.25 in, 1 inch margins
  * B Nazanin, body 12 pt, right-aligned RTL, 1.5 line spacing
  * title 16 pt bold centred, section headings 13 pt bold
  * REAL Word footnotes (w:footnoteReference): Word itself puts the separator
    line and the notes at the BOTTOM OF THE PAGE, auto-numbered 1,2,3,... in
    order.  There are no manual page breaks and no mid-page separator lines --
    the translation text runs continuously from the first line to the last.
"""
import os
import re
import sys
import zipfile
from collections import defaultdict, deque
from shutil import copyfile

sys.path.insert(0, ".")
from fa_text import FA

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

FONT = "B Nazanin"          # Persian (complex-script) face
LATIN_FONT = "Times New Roman"   # Latin face for the English footnotes
FA_RE = re.compile(r"[\u0600-\u06FF]")   # Persian/Arabic letters
OUT = "presentation.docx"
FA_DIGITS = "۰۱۲۳۴۵۶۷۸۹"

# (no per-slide footnote overrides: every footnote in the Word file is one of
#  the acronym notes defined in WORD_RULES, numbered in appearance order)




# --------------------------------------------------------------------------
# --------------------------------------------------------------------------
# 0. Word-only clean-up:
#    (a) the Persian body must not contain any Latin word -- the Persian
#        wording stays, the English term disappears from the running text;
#    (b) footnotes contain *only* the spelled-out English form of the
#        acronym/symbol -- no Persian words, no explanations;
#    (c) so every glossary footnote of the source deck is deleted together
#        with its reference mark.
# --------------------------------------------------------------------------
# slide -> [(old_html, new_html, footnote_text_or_None), ...]
WORD_RULES = {
    1: [
        ("دانشگاه آخن (RWTH)<sup>۲</sup>",
         "دانشگاه آخن<sup>۱</sup>",
         "RWTH: Rheinisch-Westfälische Technische Hochschule Aachen"),
        ("<p>رایانامه: dennis.mueller3@rwth-aachen.de</p>",
         "<p>رایانامه‌ی نویسنده<sup>۲</sup></p>",
         "dennis.mueller3@rwth-aachen.de"),
        ("شرکت Springer Nature Switzerland AG 2024",
         "شرکت انتشاراتی اشپرینگر نیچر سوئیس آگ<sup>۳</sup>، ۲۰۲۴",
         "Springer Nature Switzerland AG"),
        ("<p>https://doi.org/10.1007/978-3-031-58683-5_5</p>",
         "<p>نشانی دیجیتال مقاله<sup>۴</sup></p>",
         "https://doi.org/10.1007/978-3-031-58683-5_5"),
    ],
    8: [
        ("اخلاق در ریاضیات (EiM)",
         "اخلاق در ریاضیات<sup>۱</sup>",
         "EiM: Ethics in Mathematics"),
    ],
    12: [
        ("(CUEIMS، ۲۰۱۶)",
         "<sup>۱</sup>، ۲۰۱۶",
         "CUEIMS: Cambridge University Ethics in Mathematics Society"),
        ("(CUEiMP، ۲۰۱۸)",
         "<sup>۲</sup>، ۲۰۱۸",
         "CUEiMP: Cambridge University Ethics in Mathematics Project"),
    ],
    14: [
        ("یکی از N جنبه را",
         "یکی از ن جنبه<sup>۱</sup> را",
         "N"),
    ],
    16: [
        ("<sup>۳</sup> (math-science washing)",
         "<sup>۱</sup>",
         "math-science washing"),
    ],
    19: [
        ("یکی از N جنبه را", "یکی از ن جنبه را", None),
        ('این M <span class="hl rose">', 'این م <span class="hl rose">', None),
        ('<span class="hl rose">جنبه‌ی اخلاقاً بد</span><sup>۱</sup>',
         '<span class="hl rose">جنبه‌ی اخلاقاً بد</span><sup>۱</sup>',
         "N, M"),
    ],
    20: [
        ("سمینار CUEiMS (CUEIMS، ۲۰۱۶)",
         "سمینار انجمن اخلاق در ریاضیات دانشگاه کمبریج<sup>۱</sup>، ۲۰۱۶",
         "CUEiMS: Cambridge University Ethics in Mathematics Seminar"),
    ],
}


def clean_for_word(slide_no, html):
    """Persian-only body + English-only, acronym-only footnotes."""
    # (c) drop every source footnote, then (b) rebuild only the acronym ones
    html = re.sub(r'<div class="foot">.*?</div>', '', html, flags=re.S)

    fns = []
    for old, new, fn in WORD_RULES.get(slide_no, []):
        if old not in html:
            raise SystemExit(f"slide {slide_no}: pattern not found -> {old[:45]!r}")
        # keep the *new* marks safe from the leftover-mark sweep below
        html = html.replace(
            old,
            new.replace("<sup>", "\x00").replace("</sup>", "\x01"),
            1)
        if fn is not None:
            fns.append(fn)

    # any leftover reference mark of a deleted glossary footnote
    html = re.sub(r'<sup>[۰-۹0-9]+</sup>', '', html)
    html = html.replace("\x00", "<sup>").replace("\x01", "</sup>")

    body_marks = len(re.findall(r'<sup>[۰-۹]+</sup>', html))
    if body_marks != len(fns):
        raise SystemExit(
            f"slide {slide_no}: {body_marks} marks but {len(fns)} footnotes")

    if fns:
        html += '<div class="foot">' + "".join(
            f'<p class="fn">{FA_DIGITS[i + 1]} {t}</p>'
            for i, t in enumerate(fns)) + '</div>'
    return html



# --------------------------------------------------------------------------
# 1. parse the slide HTML
# --------------------------------------------------------------------------
def split_blocks(html):
    """-> (body_blocks, footnote_items); blocks are (kind, inner_html)."""
    foot_m = re.search(r'<div class="foot">(.*?)</div>', html, re.S)
    foot_items = []
    if foot_m:
        for p in re.findall(r'<p class="fn">(.*?)</p>', foot_m.group(1), re.S):
            parts = re.split(r'(?:(?<=\.)\s+|(?<=؛)\s+|^)([۰-۹]+)\s+', p)
            if parts and parts[0].strip():
                foot_items.append(("", parts[0].strip()))
            for i in range(1, len(parts), 2):
                foot_items.append((parts[i], parts[i + 1].strip()))
        html = html[:foot_m.start()] + html[foot_m.end():]

    blocks = []
    for m in re.finditer(r'<(h3|p)(?:\s+class="([^"]*)")?>(.*?)</\1>', html, re.S):
        tag, cls, inner = m.group(1), (m.group(2) or ""), m.group(3)
        kind = "h3" if tag == "h3" else {"li": "li", "quote": "quote"}.get(cls, "p")
        blocks.append((kind, inner))
    return blocks, foot_items


def foot_queue(si, blocks, foot_items):
    """Footnote texts in the order the <sup> markers appear in the body."""
    sup_digits = [d for _, inner in blocks
                  for d in re.findall(r'<sup>([۰-۹]+)</sup>', inner)]
    by_digit = defaultdict(deque)
    for digit, text in foot_items:
        by_digit[digit].append(text)
    out = []
    for d in sup_digits:
        out.append(by_digit[d].popleft() if by_digit[d] else "")
    return out


# --------------------------------------------------------------------------
# 2. docx helpers
# --------------------------------------------------------------------------
def style_run(run, size=12, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for tag in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(tag), FONT)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szCs)
    if FA_RE.search(run.text):          # Persian text -> RTL run
        rtl = OxmlElement("w:rtl")
        rtl.set(qn("w:val"), "1")
        rPr.append(rtl)
    return run


def make_para(align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=6, line=1.5,
              first_indent=None, left=0, right=0):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.left_indent = Inches(left)
    pf.right_indent = Inches(right)
    if first_indent is not None:
        pf.first_line_indent = Inches(first_indent)
    return p


def add_footnote_ref(paragraph, fid):
    """Real Word footnote reference: auto-numbered, printed at page bottom."""
    run = paragraph.add_run()
    rPr = run._element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    for tag in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(tag), FONT)
    rPr.append(rFonts)
    va = OxmlElement("w:vertAlign")
    va.set(qn("w:val"), "superscript")
    rPr.append(va)
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), str(fid))
    run._element.append(ref)


# --------------------------------------------------------------------------
# 3. build the document
# --------------------------------------------------------------------------
doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(6.5)          # same page as the sample
sec.page_height = Inches(9.25)
sec.top_margin = sec.bottom_margin = Inches(1)
sec.left_margin = sec.right_margin = Inches(1)

sectPr = sec._sectPr
bidi_sec = OxmlElement("w:bidi")      # RTL section
bidi_sec.set(qn("w:val"), "1")
sectPr.append(bidi_sec)

# footnote numbering: restart at 1 on EVERY PAGE (not one running count for the
# whole document), notes printed at the bottom of the page.
footnotePr = OxmlElement("w:footnotePr")
for tag, val in (("w:pos", "pageBottom"), ("w:numFmt", "decimal"),
                 ("w:numStart", "1"), ("w:numRestart", "eachPage")):
    el = OxmlElement(tag)
    el.set(qn("w:val"), val)
    footnotePr.append(el)
for fid in ("-1", "0"):              # separator / continuation separator
    el = OxmlElement("w:footnote")
    el.set(qn("w:id"), fid)
    footnotePr.append(el)
sectPr.insert(0, footnotePr)

normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(12)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.5
rPr = normal.element.get_or_add_rPr()
rFonts = OxmlElement("w:rFonts")
for tag in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
    rFonts.set(qn(tag), FONT)
rPr.append(rFonts)

footnotes = []        # footnote texts, index 1..N
next_fid = [1]


def emit_inline(paragraph, inner_html, fq, size=12, base_bold=False):
    """Write inline HTML into the paragraph; <sup> becomes a real footnote."""
    bold = base_bold
    depth = 0
    pending_sup = False
    for m in re.finditer(r'<(/?)(span|strong|sup)(?:\s[^>]*)?>|([^<]+)', inner_html):
        if m.group(3) is not None:
            text = m.group(3)
            if pending_sup:                     # the marker digit itself
                pending_sup = False
                text_for_note = fq.pop(0) if fq else ""
                fid = next_fid[0]
                next_fid[0] += 1
                footnotes.append(text_for_note)
                add_footnote_ref(paragraph, fid)
                continue
            if text:
                style_run(paragraph.add_run(text), size=size, bold=bold)
        else:
            closing, tag = m.group(1) == "/", m.group(2)
            if tag == "sup":
                pending_sup = not closing
            elif tag in ("span", "strong"):
                if not closing:
                    depth += 1
                    bold = True
                else:
                    depth = max(0, depth - 1)
                    if depth == 0:
                        bold = base_bold


for si, slide_html in enumerate(FA, 1):
    blocks, foot_items = split_blocks(clean_for_word(si, slide_html))
    fq = foot_queue(si, blocks, foot_items)

    for bi, (kind, inner) in enumerate(blocks):
        if si == 1 and bi == 0:                        # article title
            p = make_para(WD_ALIGN_PARAGRAPH.CENTER, before=10, after=14, line=1.4)
            emit_inline(p, inner, fq, size=16, base_bold=True)

        elif si == 1 and bi == 1:                      # author
            p = make_para(WD_ALIGN_PARAGRAPH.CENTER, after=2, line=1.3)
            emit_inline(p, inner, fq, size=12, base_bold=True)

        elif si == 1 and bi == 2:                      # affiliation
            p = make_para(WD_ALIGN_PARAGRAPH.CENTER, after=2, line=1.3)
            emit_inline(p, inner, fq, size=12)

        elif si == 1 and bi in (3, 4, 5, 6):           # e-mail, ©, book, DOI
            p = make_para(WD_ALIGN_PARAGRAPH.CENTER, after=2, line=1.25)
            emit_inline(p, inner, fq, size=10)
            if bi == 6:
                p.paragraph_format.space_after = Pt(16)

        elif kind == "h3":
            p = make_para(WD_ALIGN_PARAGRAPH.RIGHT, before=14, after=6, line=1.3)
            emit_inline(p, inner, fq, size=13, base_bold=True)

        elif kind == "li":
            p = make_para(WD_ALIGN_PARAGRAPH.RIGHT, after=3, line=1.4, right=0.3)
            emit_inline(p, inner, fq, size=12)

        elif kind == "quote":
            p = make_para(WD_ALIGN_PARAGRAPH.RIGHT, before=4, after=8,
                          line=1.4, right=0.45, left=0.2)
            emit_inline(p, inner, fq, size=12)

        else:                                          # body paragraph
            first = None if si == 2 else 0.22
            p = make_para(WD_ALIGN_PARAGRAPH.RIGHT, after=6, line=1.5,
                          first_indent=first)
            emit_inline(p, inner, fq, size=12)

doc.core_properties.title = "موقعیت‌یابی «اخلاق در ریاضیات» — متن کامل ترجمه"
doc.core_properties.subject = "Persian translation of the main presentation (23 slides)"
doc.core_properties.author = "Dennis Müller — Persian translation"
doc.save(OUT)
print(f"{OUT}: {len(doc.paragraphs)} paragraphs, {len(footnotes)} footnotes")

# --------------------------------------------------------------------------
# 4. add the footnote part (python-docx has no footnote API)
# --------------------------------------------------------------------------
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def fn_run(text):
    """One footnote run.  Latin-only text must stay LTR, otherwise Word lays
    it out right-to-left and every Latin word comes out mirrored."""
    rtl = "" if not FA_RE.search(text) else "\n            <w:rtl/>"
    return ('<w:r><w:rPr><w:rFonts w:ascii="' + LATIN_FONT + '" '
            'w:hAnsi="' + LATIN_FONT + '" w:cs="' + LATIN_FONT + '"/>'
            '<w:sz w:val="20"/><w:szCs w:val="20"/>' + rtl +
            '</w:rPr><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>')


parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
         f'<w:footnotes {W}>',
         '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>'
         '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
         '<w:r><w:separator/></w:r></w:p></w:footnote>',
         '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
         '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
         '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>']

for i, text in enumerate(footnotes, 1):
    # A Latin-only note must NOT be an RTL paragraph: with <w:bidi/> Word lays
    # the words out right-to-left (the line comes out mirror-imaged), and a
    # run-level <w:rtl/> reverses the letters inside each word as well.
    bidi = "" if not FA_RE.search(text) else "<w:bidi/>"
    parts.append(
        f'<w:footnote w:id="{i}"><w:p><w:pPr>' + bidi +
        '<w:adjustRightInd w:val="0"/><w:snapToGrid w:val="0"/>'
        '<w:spacing w:before="0" w:after="20" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:left="0" w:right="0" w:firstLine="0"/>'
        '<w:jc w:val="right"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="B Nazanin" w:cs="B Nazanin"/>'
        '<w:sz w:val="20"/><w:szCs w:val="20"/><w:vertAlign w:val="superscript"/>'
        '</w:rPr><w:footnoteRef/></w:r>'
        + fn_run("\u00a0" + text) +
        '</w:p></w:footnote>')
parts.append("</w:footnotes>")
footnotes_xml = "".join(parts)

tmp = OUT + ".tmp"
copyfile(OUT, tmp)
zin = zipfile.ZipFile(tmp)
zout = zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED)

CT = "[Content_Types].xml"
RELS = "word/_rels/document.xml.rels"
FN = "word/footnotes.xml"
FN_CT = ("application/vnd.openxmlformats-officedocument"
         ".wordprocessingml.footnotes+xml")

for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename == CT:
        s = data.decode("utf-8")
        if FN not in s:
            s = s.replace("</Types>",
                          f'<Override PartName="/{FN}" ContentType="{FN_CT}"/></Types>')
        data = s.encode("utf-8")
    elif item.filename == RELS:
        s = data.decode("utf-8")
        if "footnotes.xml" not in s:
            ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', s)]
            rid = max(ids or [0]) + 1
            s = s.replace(
                "</Relationships>",
                f'<Relationship Id="rId{rid}" Type="http://schemas.openxmlformats.org'
                f'/officeDocument/2006/relationships/footnotes" '
                f'Target="footnotes.xml"/></Relationships>')
        data = s.encode("utf-8")
    zout.writestr(item, data)

zout.writestr(FN, footnotes_xml.encode("utf-8"))
zout.close()
zin.close()
os.remove(tmp)
print(f"footnote part added: {FN} ({len(footnotes)} notes)")
