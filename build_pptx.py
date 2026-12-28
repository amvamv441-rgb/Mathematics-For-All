#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build main-presentation.pptx as a REAL, editable PowerPoint deck.

Nothing is a picture: every slide is built out of native PowerPoint shapes and
text boxes whose geometry, colours and typography come straight from the
website's CSS (see deck_layout.py).  Teachers/students can click any text and
edit it, change the language, restyle it, etc.

Layout per slide (mirrors the site's `.main-slide` cards):
    light paper background
    rounded card  +  accent strip on the left edge
    two columns: "ORIGINAL TEXT" (English, Times New Roman)
                 "متن ترجمه"      (Persian, B Nazanin, RTL)
    dashed rule + the slide's footnotes underneath
"""
import deck_layout as L
import preview_deck as P
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree

OUT = "main-presentation.pptx"
ALIGN = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}

# PowerPoint renders brackets inside a Persian (complex-script) run literally
# and does not mirror them, so "(...)" comes out looking like ")...(".
# Mirroring the stored characters makes the deck show the parentheses the same
# way the website does.  Latin runs are left untouched: inside "(RWTH)" the
# brackets are already in the right order.
MIRROR = str.maketrans("()[]{}", ")(][}{")


def rgb(h):
    return RGBColor.from_string(h)


def add_strip(shapes, sh):
    x, y, w, h = sh["rect"]
    s = shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                         Inches(w), Inches(h))
    s.line.fill.background()
    s.shadow.inherit = False
    s.fill.gradient()
    stops = s.fill.gradient_stops
    stops[0].color.rgb = rgb(sh["from"])
    stops[0].position = 0.0
    stops[1].color.rgb = rgb(sh["to"])
    stops[1].position = 1.0
    s.fill.gradient_angle = 90
    return s


def add_card(shapes, sh):
    x, y, w, h = sh["rect"]
    s = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
                         Inches(w), Inches(h))
    s.adjustments[0] = min(0.5, sh["radius"] / min(w, h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(sh["fill"])
    s.line.color.rgb = rgb(sh["line"])
    s.line.width = Pt(1)
    s.shadow.inherit = False
    return s


def add_line(shapes, sh):
    c = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(sh["x1"]),
                             Inches(sh["y1"]), Inches(sh["x2"]), Inches(sh["y2"]))
    c.line.color.rgb = rgb(sh["color"])
    c.line.width = Pt(sh["width"])
    if sh["dash"] == "dash":
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        c.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return c


def add_dot(shapes, sh):
    r = sh["r"]
    s = shapes.add_shape(MSO_SHAPE.OVAL, Inches(sh["cx"] - r),
                         Inches(sh["cy"] - r), Inches(2 * r), Inches(2 * r))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(sh["fill"])
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def style_run(run, r):
    f = run.font
    f.size = Pt(r["size"])
    f.bold = r["bold"]
    f.name = r.get("latin", "Times New Roman")
    f.color.rgb = rgb(r["color"])
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn("a:latin"))
    # complex-script + east-asian faces (Persian uses the cs face)
    cs_face = r.get("cs", r.get("latin", "Times New Roman"))
    if latin is not None:
        ea = etree.SubElement(rPr, qn("a:ea"))
        ea.set("typeface", cs_face)
        latin.addnext(ea)
        cs = etree.SubElement(rPr, qn("a:cs"))
        cs.set("typeface", cs_face)
        ea.addnext(cs)
    if r.get("sup"):
        rPr.set("baseline", "30000")
    if r.get("hl"):
        hl = etree.SubElement(rPr, qn("a:highlight"))
        clr = etree.SubElement(hl, qn("a:srgbClr"))
        clr.set("val", L.tint(r["hl"]))
        if latin is not None:
            latin.addprevious(hl)
        else:
            rPr.append(hl)


def add_text(slide, sh):
    x, y, w, h = sh["rect"]
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP

    first = True
    for para in sh["paras"]:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = ALIGN[para["align"]]
        p.line_spacing = para.get("line", 1.7)
        p.space_after = Pt(para.get("space_after", 0))
        p.space_before = Pt(para.get("space_before", 0))
        pPr = p._p.get_or_add_pPr()
        if sh["rtl"] or para.get("rtl"):
            pPr.set("rtl", "1")
        if para.get("indent_l"):
            pPr.set("marL", str(int(para["indent_l"] * 914400)))
        if para.get("indent_r"):
            pPr.set("marR", str(int(para["indent_r"] * 914400)))
        pPr.set("indent", "0")
        for r in para["runs"]:
            run = p.add_run()
            text = r["text"]
            if r.get("cs") == "B Nazanin":
                text = text.translate(MIRROR)
            run.text = text
            style_run(run, r)
    return box


def build(slides, out=OUT):
    prs = Presentation()
    # exactly the PowerPoint widescreen preset (16:9)
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    blank = prs.slide_layouts[6]

    scales = []
    for slide_def in slides:
        spec = L.slide_spec(slide_def)
        scale, over = P.autofit(spec)
        scales.append(scale)
        if over:
            print("  ! still overflowing:", over)

        slide = prs.slides.add_slide(blank)
        bg = slide.background
        bg.fill.solid()
        bg.fill.fore_color.rgb = rgb(L.COLORS["paper"])
        for sh in spec:
            t = sh["type"]
            if t == "card":
                add_card(slide.shapes, sh)
            elif t == "strip":
                add_strip(slide.shapes, sh)
            elif t == "line":
                add_line(slide.shapes, sh)
            elif t == "dot":
                add_dot(slide.shapes, sh)
            elif t == "text":
                add_text(slide, sh)

    prs.core_properties.title = "اخلاق در ریاضیات — ارائه‌ی اصلی (۲۳ اسلاید)"
    prs.core_properties.subject = ("Situating Ethics in Mathematics — editable "
                                   "Persian/English deck")
    prs.core_properties.author = "Dennis Müller — Persian translation"
    prs.save(out)
    return scales


def main():
    slides = L.load_slides()
    scales = build(slides)
    print(f"saved {OUT}: {len(slides)} slides "
          f"(autofit scales: {sorted(set(scales))})")


if __name__ == "__main__":
    main()
