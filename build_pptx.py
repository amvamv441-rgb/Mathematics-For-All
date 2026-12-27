#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build main-presentation.pptx from the REAL site slide images (slide-01..23.png),
so the PowerPoint looks exactly like the slides on the website.

Slide aspect ratio is taken from the images (1188x669), 96 px = 1 inch,
so nothing gets stretched or cropped.
"""
import glob
import os

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

SLIDES = sorted(glob.glob("slide-*.png"))
OUT = "main-presentation.pptx"

if len(SLIDES) != 23:
    raise SystemExit(f"expected 23 slide images, found {len(SLIDES)}")

w_px, h_px = Image.open(SLIDES[0]).size
print(f"slide image: {w_px}x{h_px}px, {len(SLIDES)} slides")

width_in = w_px / 96.0          # 12.375 in
height_in = h_px / 96.0         # 6.96875 in

prs = Presentation()
prs.slide_width = Inches(width_in)
prs.slide_height = Inches(height_in)
blank = prs.slide_layouts[6]

for i, path in enumerate(SLIDES, 1):
    img = Image.open(path)
    assert img.size == (w_px, h_px), f"{path}: unexpected size {img.size}"
    slide = prs.slides.add_slide(blank)
    slide.shapes.add_picture(path, 0, 0,
                            width=prs.slide_width, height=prs.slide_height)
    # alt text so the slide is accessible / searchable
    slide.shapes[-1].name = f"Slide {i:02d}"
    print(f"  slide {i:02d} <- {os.path.basename(path)}")

prs.core_properties.title = "Ethics in Mathematics — Main Presentation (23 slides)"
prs.core_properties.subject = "Situating Ethics in Mathematics — Persian translation"
prs.save(OUT)
print(f"saved {OUT}: {len(prs.slides)} slides, {width_in:.2f}x{height_in:.2f} in")
