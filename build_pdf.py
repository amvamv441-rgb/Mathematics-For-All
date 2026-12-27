#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build main-presentation.pdf from the REAL site slide images (slide-01..23.png),
i.e. exactly the slides shown on the website, one page per slide, no extra pages.
"""
import glob

import pymupdf
from PIL import Image

SLIDES = sorted(glob.glob("slide-*.png"))
OUT = "main-presentation.pdf"

if len(SLIDES) != 23:
    raise SystemExit(f"expected 23 slide images, found {len(SLIDES)}")

w_px, h_px = Image.open(SLIDES[0]).size
# 96 px per inch -> points
w_pt, h_pt = w_px * 72 / 96, h_px * 72 / 96
print(f"page size: {w_pt:.2f}x{h_pt:.2f} pt ({w_pt/72:.3f}x{h_pt/72:.3f} in)")

doc = pymupdf.open()
for i, path in enumerate(SLIDES, 1):
    img = Image.open(path)
    assert img.size == (w_px, h_px), f"{path}: unexpected size {img.size}"
    page = doc.new_page(width=w_pt, height=h_pt)
    page.insert_image(pymupdf.Rect(0, 0, w_pt, h_pt), filename=path)
    print(f"  page {i:02d} <- {path}")

doc.set_metadata({
    "title": "Ethics in Mathematics — Main Presentation (23 slides)",
    "subject": "Situating Ethics in Mathematics — Persian translation",
    "author": "Dennis Müller (translation)",
})
doc.save(OUT, deflate=True, garbage=4)
doc.close()
print(f"saved {OUT}")
