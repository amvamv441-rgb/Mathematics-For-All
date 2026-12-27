#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render a PNG preview of the deck spec (used to check layout / overflow
before the .pptx is generated).  Approximation of the PowerPoint result."""
import os
import re
import sys

import arabic_reshaper
from bidi.algorithm import get_display
from PIL import Image, ImageDraw, ImageFont

import deck_layout as L

DPI = 96
FA_FONT = "BNazanin.ttf"
FA_BOLD = "BNazaninBold.ttf"
EN_FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
EN_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"

_cache = {}


def font(path, px):
    key = (path, int(px))
    if key not in _cache:
        _cache[key] = ImageFont.truetype(path, max(6, int(px)))
    return _cache[key]


LATIN_RE = re.compile(r"[A-Za-z]")


def pick(run, rtl, word=""):
    """B Nazanin has no Latin glyphs -> render Latin words with the serif face."""
    latin = (not rtl) or bool(LATIN_RE.search(word)) or L.needs_latin(word)
    if latin:
        return EN_BOLD if run["bold"] else EN_FONT
    return FA_BOLD if run["bold"] else FA_FONT


def shaped(text, rtl):
    if not rtl:
        return text
    return get_display(arabic_reshaper.reshape(text))


def hexrgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def wrap_paragraph(para, width_px, rtl):
    """-> list of lines; each line = list of (word_text, run, fontobj, px)."""
    lines, cur, cur_w = [], [], 0.0
    space_w = {}
    for run in para["runs"]:
        px = run["size"] * DPI / 72
        f = font(pick(run, rtl), px)
        sw = f.getlength(" ")
        words = run["text"].split(" ")
        for i, w in enumerate(words):
            if w == "":
                cur_w += sw
                continue
            f = font(pick(run, rtl, w), px)
            ww = f.getlength(shaped(w, rtl))
            add = ww + (sw if cur else 0)
            if cur and cur_w + add > width_px:
                lines.append(cur)
                cur, cur_w = [], 0.0
                add = ww
            cur.append((w, run, f, px))
            cur_w += add
    if cur:
        lines.append(cur)
    return lines


def draw_paragraphs(draw, rect, paras, rtl, valign="t"):
    x, y, w, h = rect
    x0, y0 = x * DPI, y * DPI
    x1, y1 = x0 + w * DPI, y0 + h * DPI
    total = 0
    prepared = []
    for para in paras:
        ind_l = para.get("indent_l", 0) * DPI
        ind_r = para.get("indent_r", 0) * DPI
        lines = wrap_paragraph(para, (x1 - x0) - ind_l - ind_r, rtl)
        base_px = max(r["size"] for r in para["runs"]) * DPI / 72
        lead = base_px * para.get("line", 1.7)
        prepared.append((para, lines, ind_l, ind_r, lead, base_px))
        total += para.get("space_before", 0) * DPI / 72 + lead * len(lines) \
            + para.get("space_after", 0) * DPI / 72
    if valign == "m":
        y0 += max(0, (h * DPI - total) / 2)

    for para, lines, ind_l, ind_r, lead, base_px in prepared:
        y0 += para.get("space_before", 0) * DPI / 72
        for line in lines:
            line_w = 0.0
            for i, (word, run, f, px) in enumerate(line):
                if i:
                    line_w += f.getlength(" ")
                line_w += f.getlength(shaped(word, rtl))
            if para["align"] == "r":
                pen = x1 - ind_r
            elif para["align"] == "c":
                pen = x0 + ind_l + ((x1 - x0) - ind_l - ind_r - line_w) / 2
            else:
                pen = x0 + ind_l
            seq = list(reversed(line)) if rtl else line
            for i, (word, run, f, px) in enumerate(seq):
                sw = f.getlength(" ")
                wtxt = shaped(word, rtl)
                ww = f.getlength(wtxt)
                if rtl:
                    pen -= ww
                    xpos = pen
                    pen -= sw
                else:
                    if i:
                        pen += sw
                    xpos = pen
                    pen += ww
                dy = -px * 0.32 if run["sup"] else 0
                asc = px * 0.78
                draw.text((xpos, y0 + asc - px * 0.78 + dy), wtxt, font=f,
                          fill=hexrgb(run["color"]))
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
                                fill=hexrgb(sh["fill"]), outline=hexrgb(sh["line"]),
                                width=2)
        elif t == "strip":
            x, y, w, h = sh["rect"]
            for i in range(int(h * DPI)):
                k = i / max(1, h * DPI - 1)
                c1, c2 = hexrgb(sh["from"]), hexrgb(sh["to"])
                col = tuple(round(c1[j] + (c2[j] - c1[j]) * k) for j in range(3))
                d.line([(x * DPI, y * DPI + i), ((x + w) * DPI, y * DPI + i)], fill=col)
        elif t == "line":
            y1, y2 = sh["y1"] * DPI, sh["y2"] * DPI
            x1, x2 = sh["x1"] * DPI, sh["x2"] * DPI
            if sh["dash"] == "dash":
                step, on = 8, 5
                if abs(y2 - y1) < 1:      # horizontal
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
            used = draw_paragraphs(d, sh["rect"], sh["paras"], sh["rtl"],
                                   sh.get("valign", "t"))
            if overflow_report is not None:
                avail = sh["rect"][3] * DPI
                if used > avail + 1:
                    overflow_report.append(
                        (slide_idx, sh["rect"], round(used / DPI, 2),
                         round(sh["rect"][3], 2)))

    img.save(out_png)
    return img


def main():
    outdir = sys.argv[1] if len(sys.argv) > 1 else "preview"
    os.makedirs(outdir, exist_ok=True)
    slides = L.load_slides()
    overflow = []
    for i, s in enumerate(slides, 1):
        shapes = L.slide_spec(s)
        render(i, shapes, os.path.join(outdir, f"slide-{i:02d}.png"), overflow)
    print(f"rendered {len(slides)} previews into {outdir}/")
    if overflow:
        print("OVERFLOW:")
        for row in overflow:
            print("  slide %02d rect=%s used=%.2fin avail=%.2fin" % row)
    else:
        print("no overflow -- all text fits its box")


if __name__ == "__main__":
    main()


# ---------------------------------------------------------------- autofit ----
def measure_shapes(shapes):
    """-> list of (shape_index, used_inches, available_inches)."""
    out = []
    for idx, sh in enumerate(shapes):
        if sh["type"] != "text":
            continue
        x, y, w, h = sh["rect"]
        tot = 0.0
        for para in sh["paras"]:
            lines = wrap_paragraph(para, w * DPI, sh["rtl"])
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
    """Shrink the text of one slide until everything fits its box."""
    scale = 1.0
    while scale >= min_scale:
        over = [m for m in measure_shapes(shapes) if m[1] > m[2] + 0.01]
        if not over:
            break
        _scale(shapes, 1 - step)
        scale *= (1 - step)
    return round(scale, 3), [m for m in measure_shapes(shapes) if m[1] > m[2] + 0.01]
