#!/usr/bin/env python3
"""Render original PDF pages for the Word/PDF exports."""
from pathlib import Path
import pymupdf
ROOT=Path(__file__).resolve().parents[1]
source=ROOT/'assets'/'main-presentation.pdf'
full=ROOT/'assets'/'main-slides'
full.mkdir(parents=True,exist_ok=True)
if not source.exists():raise FileNotFoundError(source)
for old in full.glob('slide-*.png'):old.unlink()
doc=pymupdf.open(source)
for i,page in enumerate(doc,1):
    pad=f'{i:02d}'
    page.get_pixmap(matrix=pymupdf.Matrix(1.65,1.65),alpha=False,colorspace=pymupdf.csRGB).save(full/f'slide-{pad}.png')
print(f'Rendered {len(doc)} exact source slides.')
