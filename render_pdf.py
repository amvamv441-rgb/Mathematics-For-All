#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render the deck spec to a vector PDF at the standard 16:9 slide size.

Page size = 960 x 540 pt (13.3333 x 7.5 in) -- exactly the PowerPoint
widescreen preset, so the PDF and the .pptx are the same deck.
"""
import arabic_reshaper
from bidi.algorithm import get_display
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

import deck_layout as L
import deck_text as T
import preview_deck as P

PT_PER_IN = 72.0
PAGE_W = round(L.SLIDE_W * PT_PER_IN, 3)     # 960 pt
PAGE_H = round(L.SLIDE_H * PT_PER_IN, 3)     # 540 pt

FONTS = [
    ("BNazanin", "BNazanin.ttf"),
    ("BNazaninBold", "BNazaninBold.ttf"),
    ("Serif", "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"),
    ("SerifBold", "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"),
]
REG = {name: name for name, _ in FONTS}
REG["BNazanin.ttf"] = "BNazanin"
REG["BNazaninBold.ttf"] = "BNazaninBold"
REG["DejaVuSerif.ttf"] = "Serif"
REG["DejaVuSerif-Bold.ttf"] = "SerifBold"


def register_fonts():
    for name, path in FONTS:
        pdfmetrics.registerFont(TTFont(name, path))


def reg_name(path):
    return REG[path.split("/")[-1]]


def shaped(text, rtl):
    if not rtl or text.strip() == "":
        return text
    if not T.PERSIAN_LETTER.search(text):   # latin / digits / punctuation
        return text
    return get_display(arabic_reshaper.reshape(text))


def X(inches):
    return inches * PT_PER_IN


def Y(inches):
    return PAGE_H - inches * PT_PER_IN


def hexc(h):
    return (int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255)


def pdf_measure(rtl):
    """Widths in points, straight from the same TTFs that get embedded."""
    def measure(tok, text):
        run = tok["run"]
        total = 0.0
        for chunk, lat in T.segments(text, rtl and text.strip() != ""):
            name = reg_name(P.pick(run, not lat, chunk))
            total += pdfmetrics.stringWidth(shaped(chunk, not lat), name,
                                            run["size"])
        return total
    return measure


def draw_shapes(c, shapes):
    for sh in shapes:
        t = sh["type"]
        if t == "card":
            x, y, w, h = sh["rect"]
            c.setFillColorRGB(*hexc(sh["fill"]))
            c.setStrokeColorRGB(*hexc(sh["line"]))
            c.setLineWidth(1)
            c.roundRect(X(x), Y(y + h), X(w), X(h), X(sh["radius"]),
                        stroke=1, fill=1)
        elif t == "strip":
            x, y, w, h = sh["rect"]
            c1, c2 = hexc(sh["from"]), hexc(sh["to"])
            steps = 240
            for i in range(steps):
                k = i / (steps - 1)
                col = tuple(c1[j] + (c2[j] - c1[j]) * k for j in range(3))
                c.setFillColorRGB(*col)
                c.rect(X(x), Y(y + h - h * i / steps), X(w), X(h / steps) + 0.6,
                       stroke=0, fill=1)
        elif t == "line":
            c.setStrokeColorRGB(*hexc(sh["color"]))
            c.setLineWidth(sh["width"])
            c.setDash([4, 4] if sh["dash"] == "dash" else [])
            c.line(X(sh["x1"]), Y(sh["y1"]), X(sh["x2"]), Y(sh["y2"]))
            c.setDash([])
        elif t == "dot":
            c.setFillColorRGB(*hexc(sh["fill"]))
            c.circle(X(sh["cx"]), Y(sh["cy"]), X(sh["r"]), stroke=0, fill=1)
        elif t == "text":
            draw_text(c, sh)


def draw_text(c, sh):
    """All vertical maths happens in points measured from the top edge."""
    x, y, w, h = sh["rect"]
    rtl = sh["rtl"]
    measure = pdf_measure(rtl)
    x0 = X(x)
    x1 = X(x + w)
    top = y * PT_PER_IN

    def draw_tok(tok, tx, baseline, is_rtl):
        run = tok["run"]
        cur = tx
        y_draw = baseline + (run["size"] * 0.42 if run["sup"] else 0.0)
        for chunk, lat in T.segments(tok["text"], is_rtl):
            name = reg_name(P.pick(run, not lat, chunk))
            wtxt = shaped(chunk, not lat)
            c.setFont(name, run["size"])
            c.setFillColorRGB(*hexc(run["color"]))
            c.drawString(cur, y_draw, wtxt)
            cur += pdfmetrics.stringWidth(wtxt, name, run["size"])
        return cur - tx

    for para in sh["paras"]:
        ind_l = para.get("indent_l", 0) * PT_PER_IN
        ind_r = para.get("indent_r", 0) * PT_PER_IN
        lines = T.break_lines(T.tokenize(para), (x1 - x0) - ind_l - ind_r,
                              measure)
        base = max(r["size"] for r in para["runs"])
        lead = base * para.get("line", 1.7)
        top += para.get("space_before", 0)
        for line in lines:
            lw = T.line_width(line, measure)
            if para["align"] == "r":
                pen = x1 - ind_r
            elif para["align"] == "c":
                pen = x0 + ind_l + ((x1 - x0) - ind_l - ind_r - lw) / 2
            else:
                pen = x0 + ind_l
            baseline = PAGE_H - (top + base * 0.78)

            if rtl:
                first = True
                for g in T.visual_groups(line):
                    gw = T.group_width(g, measure)
                    if not first and g["tokens"][0]["space_before"]:
                        pen -= measure(g["tokens"][0], " ")
                    first = False
                    pen -= gw
                    if g["latin"]:
                        cur = pen
                        for j, tok in enumerate(g["tokens"]):
                            if j and tok["space_before"]:
                                cur += measure(tok, " ")
                            cur += draw_tok(tok, cur, baseline, False)
                    else:
                        draw_tok(g["tokens"][0], pen, baseline, True)
            else:
                for i, tok in enumerate(line):
                    if i and tok["space_before"]:
                        pen += measure(tok, " ")
                    pen += draw_tok(tok, pen, baseline, False)
            top += lead
        top += para.get("space_after", 0)


def build_pdf(slides, out="main-presentation.pdf"):
    register_fonts()
    c = canvas.Canvas(out, pagesize=(PAGE_W, PAGE_H))
    for i, slide in enumerate(slides, 1):
        spec = L.slide_spec(slide)
        P.autofit(spec)
        c.setFillColorRGB(*hexc(L.COLORS["paper"]))
        c.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)
        draw_shapes(c, spec)
        c.showPage()
        print(f"  page {i:02d}")
    c.setTitle("اخلاق در ریاضیات — ارائه‌ی اصلی (۲۳ اسلاید)")
    c.save()
    print(f"saved {out} ({PAGE_W:.0f}x{PAGE_H:.0f} pt, {len(slides)} pages)")


if __name__ == "__main__":
    build_pdf(L.load_slides())
