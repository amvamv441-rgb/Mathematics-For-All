#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render PNG previews of the deck spec (QA + "look before you publish")."""
import os
import re
import sys

import arabic_reshaper
from bidi.algorithm import get_display
from PIL import Image, ImageDraw, ImageFont

import deck_layout as L
import deck_text as T

DPI = 96
FA_FONT = "BNazanin.ttf"
FA_BOLD = "BNazaninBold.ttf"
EN_FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
EN_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"

LATIN_RE = re.compile(r"[A-Za-z]")
_cache = {}


def font(path, px):
    key = (path, int(px))
    if key not in _cache:
        _cache[key] = ImageFont.truetype(path, max(6, int(px)))
    return _cache[key]


def pick(run, rtl, word=""):
    """B Nazanin has no Latin letters / no – or • -> use the serif face there."""
    latin = (not rtl) or bool(LATIN_RE.search(word)) or L.needs_latin(word)
    if latin:
        return EN_BOLD if run["bold"] else EN_FONT
    return FA_BOLD if run["bold"] else FA_FONT


def shaped(text, rtl):
    if not rtl or text.strip() == "":
        return text
    if not T.PERSIAN_LETTER.search(text):   # latin / digits / punctuation
        return text
    return get_display(arabic_reshaper.reshape(text))


def hexrgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def pil_measure(rtl):
    def measure(tok, text):
        run = tok["run"]
        total = 0.0
        for chunk, lat in T.segments(text, rtl and text.strip() != ""):
            f = font(pick(run, not lat, chunk), run["size"] * DPI / 72)
            total += f.getlength(shaped(chunk, not lat))
        return total
    return measure


def wrap_paragraph(para, width_px, rtl, measure=None):
    measure = measure or pil_measure(rtl)
    return T.break_lines(T.tokenize(para), width_px, measure)


def draw_paragraphs(draw, rect, paras, rtl):
    x, y, w, h = rect
    x0, y0 = x * DPI, y * DPI
    x1 = x0 + w * DPI
    measure = pil_measure(rtl)

    prepared, total = [], 0.0
    for para in paras:
        ind_l = para.get("indent_l", 0) * DPI
        ind_r = para.get("indent_r", 0) * DPI
        lines = wrap_paragraph(para, (w * DPI) - ind_l - ind_r, rtl, measure)
        base_px = max(r["size"] for r in para["runs"]) * DPI / 72
        lead = base_px * para.get("line", 1.7)
        prepared.append((para, lines, ind_l, ind_r, lead))
        total += (para.get("space_before", 0) * DPI / 72 + lead * len(lines)
                  + para.get("space_after", 0) * DPI / 72)

    for para, lines, ind_l, ind_r, lead in prepared:
        y0 += para.get("space_before", 0) * DPI / 72
        for line in lines:
            lw = T.line_width(line, measure)
            if para["align"] == "r":
                pen = x1 - ind_r
            elif para["align"] == "c":
                pen = x0 + ind_l + ((x1 - x0) - ind_l - ind_r - lw) / 2
            else:
                pen = x0 + ind_l

            def draw_tok(tok, tx, is_rtl):
                run = tok["run"]
                px = run["size"] * DPI / 72
                dy = -px * 0.32 if run["sup"] else 0
                cur = tx
                for chunk, lat in T.segments(tok["text"], is_rtl):
                    f = font(pick(run, not lat, chunk), px)
                    wtxt = shaped(chunk, not lat)
                    draw.text((cur, y0 + dy), wtxt, font=f,
                              fill=hexrgb(run["color"]))
                    cur += f.getlength(wtxt)
                return cur - tx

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
                            cur += draw_tok(tok, cur, False)
                    else:
                        draw_tok(g["tokens"][0], pen, True)
            else:
                for i, tok in enumerate(line):
                    if i and tok["space_before"]:
                        pen += measure(tok, " ")
                    pen += draw_tok(tok, pen, False)
            y0 += lead
        y0 += para.get("space_after", 0) * DPI / 72
    return total


def render(slide_idx, shapes, out_png, overflow_report=None):
    W, H = int(L.SLIDE_W * DPI), int(L.SLIDE_H * DPI)
    img = Image.new("RGB", (W, H), hexrgb(L.COLORS["paper"]))
    d = ImageDraw.Draw(img)

    for sh in shapes:
        t = sh["type"]
        if t == "card":
            x, y, w, h = sh["rect"]
            d.rounded_rectangle([x * DPI, y * DPI, (x + w) * DPI, (y + h) * DPI],
                                radius=sh["radius"] * DPI,
                                fill=hexrgb(sh["fill"]),
                                outline=hexrgb(sh["line"]), width=2)
        elif t == "strip":
            x, y, w, h = sh["rect"]
            c1, c2 = hexrgb(sh["from"]), hexrgb(sh["to"])
            for i in range(int(h * DPI)):
                k = i / max(1, h * DPI - 1)
                col = tuple(round(c1[j] + (c2[j] - c1[j]) * k) for j in range(3))
                d.line([(x * DPI, y * DPI + i), ((x + w) * DPI, y * DPI + i)],
                       fill=col)
        elif t == "line":
            y1, y2 = sh["y1"] * DPI, sh["y2"] * DPI
            x1, x2 = sh["x1"] * DPI, sh["x2"] * DPI
            if sh["dash"] == "dash":
                step, on = 8, 5
                if abs(y2 - y1) < 1:
                    x = x1
                    while x < x2:
                        d.line([(x, y1), (min(x + on, x2), y1)],
                               fill=hexrgb(sh["color"]), width=1)
                        x += step
                else:
                    y = y1
                    while y < y2:
                        d.line([(x1, y), (x1, min(y + on, y2))],
                               fill=hexrgb(sh["color"]), width=1)
                        y += step
            else:
                d.line([(x1, y1), (x2, y2)], fill=hexrgb(sh["color"]), width=1)
        elif t == "dot":
            cx, cy, r = sh["cx"] * DPI, sh["cy"] * DPI, sh["r"] * DPI
            d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=hexrgb(sh["fill"]))
        elif t == "text":
            used = draw_paragraphs(d, sh["rect"], sh["paras"], sh["rtl"])
            if overflow_report is not None:
                if used > sh["rect"][3] * DPI + 1:
                    overflow_report.append(
                        (slide_idx, sh["rect"], round(used / DPI, 2),
                         round(sh["rect"][3], 2)))

    img.save(out_png)
    return img


# ---------------------------------------------------------------- autofit ----
def measure_shapes(shapes):
    out = []
    for idx, sh in enumerate(shapes):
        if sh["type"] != "text":
            continue
        x, y, w, h = sh["rect"]
        measure = pil_measure(sh["rtl"])
        tot = 0.0
        for para in sh["paras"]:
            lines = wrap_paragraph(para, w * DPI, sh["rtl"], measure)
            base = max(r["size"] for r in para["runs"]) * DPI / 72
            lead = base * para.get("line", 1.7)
            tot += (para.get("space_before", 0) * DPI / 72 + lead * len(lines)
                    + para.get("space_after", 0) * DPI / 72)
        out.append((idx, tot / DPI, h))
    return out


def _scale(shapes, k):
    for sh in shapes:
        if sh["type"] != "text":
            continue
        for para in sh["paras"]:
            for key in ("space_after", "space_before"):
                para[key] = para.get(key, 0) * k
            for key in ("indent_l", "indent_r"):
                para[key] = para.get(key, 0) * k
            for run in para["runs"]:
                run["size"] *= k


def autofit(shapes, min_scale=0.80, step=0.02):
    scale = 1.0
    while scale >= min_scale:
        over = [m for m in measure_shapes(shapes) if m[1] > m[2] + 0.01]
        if not over:
            break
        _scale(shapes, 1 - step)
        scale *= (1 - step)
    return round(scale, 3), [m for m in measure_shapes(shapes) if m[1] > m[2] + 0.01]


def main():
    outdir = sys.argv[1] if len(sys.argv) > 1 else "preview"
    os.makedirs(outdir, exist_ok=True)
    slides = L.load_slides()
    overflow = []
    for i, s in enumerate(slides, 1):
        spec = L.slide_spec(s)
        autofit(spec)
        render(i, spec, os.path.join(outdir, f"slide-{i:02d}.png"), overflow)
    print(f"rendered {len(slides)} previews into {outdir}/")
    print("overflow:", overflow or "none")


if __name__ == "__main__":
    main()
