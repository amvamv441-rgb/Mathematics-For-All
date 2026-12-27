#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build main-presentation.pptx: exactly the 23 slides of main-presentation.pdf,
each slide as a full-bleed image so the PowerPoint looks identical to the PDF.
Also adds speaker notes with the slide text (searchable / accessible).
"""
import fitz
from pptx import Presentation
from pptx.util import Inches

PDF = "main-presentation.pdf"
OUT = "main-presentation.pptx"
DPI = 200  # render resolution

doc = fitz.open(PDF)
print(f"PDF pages: {len(doc)}")

prs = Presentation()
# 16:9 slide size matching the PDF (720 x 405 pt = 10 x 5.625 inch)
prs.slide_width = Inches(10)
prs.slide_height = Inches(5.625)
blank = prs.slide_layouts[6]  # blank layout

for i, page in enumerate(doc, 1):
    # Render at high resolution, save as JPEG to keep the file light
    zoom = DPI / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    img_path = f"/tmp/pptx-slide-{i:02d}.jpg"
    pix.save(img_path, "jpeg", jpg_quality=88)
    slide = prs.slides.add_slide(blank)
    slide.shapes.add_picture(img_path, Inches(0), Inches(0),
                             width=prs.slide_width, height=prs.slide_height)
    # Speaker notes: plain text of the slide (EN + FA columns as extracted)
    try:
        notes_slide = slide.notes_slide
        notes_slide.placeholders[1].text = page.get_text().strip()
    except Exception as e:
        print(f"  slide {i}: notes skipped ({e})")
    print(f"  slide {i:02d}: {pix.w}x{pix.h} -> {img_path}")

prs.core_properties.title = "Ethics in Mathematics — Main Presentation (23 slides)"
prs.core_properties.subject = "Situating Ethics in Mathematics — Persian translation"
prs.save(OUT)
print(f"Saved {OUT} with {len(prs.slides)} slides")
