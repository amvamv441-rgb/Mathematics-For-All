#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render PNG previews of the editable deck (same spec the .pptx is built from)."""
import os
import sys

import deck_layout as L
import preview_deck as P

outdir = sys.argv[1] if len(sys.argv) > 1 else "preview"
os.makedirs(outdir, exist_ok=True)
slides = L.load_slides()
over_all = []
for i, s in enumerate(slides, 1):
    spec = L.slide_spec(s)
    scale, over = P.autofit(spec)
    if over:
        over_all.append((i, over))
    P.render(i, spec, os.path.join(outdir, f"slide-{i:02d}.png"))
print(f"{len(slides)} previews -> {outdir}/")
print("overflow slides:", [i for i, _ in over_all] or "none")
