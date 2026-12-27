#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Shared layout spec for the editable PowerPoint deck.

Every number here is taken from the website's own CSS (index.html):
  --paper #e9f2fa  --paper2 #f8fbfe  --ink #1e2c3c  --muted #5a6b7d
  --line #cfdfec   --accent #2b6cb0  --accent2 #3a9bc2
  .main-slide: bg paper2, 1px line border, radius 24px, padding 30px
  .lang.en: right border 1px line, padding-right 22px
  .lang-label: 10px, uppercase, .14em letterspacing, #0e7c86, 6px dot #3a9bc2
  .fa-doc: B Nazanin 19.5px / 1.85    .en-doc: Times New Roman 15px / 1.7
  .doc .foot: dashed top border, .74em, muted
"""
import json
import re
from functools import lru_cache
from html.parser import HTMLParser

from fontTools.ttLib import TTFont

SLIDE_W, SLIDE_H = 12192000 / 914400, 6858000 / 914400   # 16:9 standard
# (= 13.3333 x 7.5 in = 960 x 540 pt = 12192000 x 6858000 EMU)

CARD = (0.22, 0.15, 12.89, 7.20)
STRIP_W = 0.06
CONTENT_L = CARD[0] + 0.42
CONTENT_R = CARD[0] + CARD[2] - 0.42
DIVIDER_X = CARD[0] + CARD[2] / 2

LABEL_Y, LABEL_H = 0.46, 0.24
BODY_Y, BODY_H = 0.78, 4.62
FOOT_LINE_Y = 5.52
FOOT_Y, FOOT_H = 5.60, 1.52

GAP = 0.26
EN_X = CONTENT_L
EN_W = DIVIDER_X - GAP - EN_X
FA_X = DIVIDER_X + GAP
FA_W = CONTENT_R - FA_X

COLORS = {
    "paper": "E9F2FA", "paper2": "F8FBFE", "ink": "1E2C3C",
    "muted": "5A6B7D", "line": "CFDFEC", "accent": "2B6CB0",
    "accent2": "3A9BC2", "label": "0E7C86",
}

# .hl.<name>{--hl:...} from the site's CSS
HL = {
    "amber": "E69A00", "blue": "0070C0", "green": "00A550", "violet": "7030A0",
    "rose": "C2185B", "red": "FF0000", "teal": "0E7C86", "gray": "5C6470",
}

# px -> pt on this slide (card 1188px wide -> 12.89in = 928pt)
PX2PT = (CARD[2] * 72) / 1188.0

EN_SIZE = 15 * PX2PT          # .en-doc 15px
FA_SIZE = 19.0 * PX2PT        # .fa-doc 19.5px
LABEL_SIZE = 10 * PX2PT       # .lang-label 10px
FOOT_SIZE = FA_SIZE * 0.74    # .doc .foot .74em


def tint(hex6, ratio=0.11):
    r, g, b = (int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    mix = lambda c: round(c * ratio + 255 * (1 - ratio))
    return f"{mix(r):02X}{mix(g):02X}{mix(b):02X}"


@lru_cache(maxsize=1)
def nazanin_cmap():
    """Characters B Nazanin actually has (the file is a Persian subset: no
    Latin letters, no en/em dashes, no bullets)."""
    return set(TTFont("BNazanin.ttf").getBestCmap())


def is_latin_char(c):
    """ASCII letters/digits and anything B Nazanin lacks (dashes, bullets...)."""
    if c.isascii():
        return c.isalnum() or ord(c) not in nazanin_cmap()
    return ord(c) not in nazanin_cmap()


def needs_latin(text):
    """True if any character must be drawn with the Latin face."""
    return any(is_latin_char(c) for c in text)


def _is_punct(c):
    return (not c.isalnum()) and (not c.isspace())


def split_by_script(text):
    """Split text into (chunk, uses_latin_face) pieces.

    Punctuation is attached to its neighbours instead of becoming a run of its
    own: "(" belongs to "(RWTH)" but stays inside "نویسنده(گان)".  This matters
    for PowerPoint, where a run made only of brackets gets its glyph mirrored
    because the paragraph is right-to-left.
    """
    cls = [is_latin_char(c) for c in text]
    n = len(text)
    for i, c in enumerate(text):
        if not (_is_punct(c) or c.isspace()):
            continue
        if c.isspace():
            # a space belongs to whatever is on its left (else its right)
            for j in range(i - 1, -1, -1):
                if not text[j].isspace() and not _is_punct(text[j]):
                    cls[i] = cls[j]
                    break
            continue
        left = None
        for j in range(i - 1, -1, -1):
            if not _is_punct(text[j]):
                left = cls[j]
                break
        right = None
        for j in range(i + 1, n):
            if not _is_punct(text[j]):
                right = cls[j]
                break
        if (left is not None and left) or (right is not None and right):
            if not (left is False and right is False):
                cls[i] = True

    out = []
    for ch, lat in zip(text, cls):
        if out and out[-1][1] == lat:
            out[-1] = (out[-1][0] + ch, lat)
        else:
            out.append((ch, lat))
    return out


_BARE_BRACKETS = set("()[]{}«»‹›")


def _absorb_brackets(runs):
    """Never leave a run that is only a bracket/quote: PowerPoint resolves such
    a neutral run on its own and can mirror it."""
    out = []
    carry = ""
    for r in runs:
        text = carry + r["text"]
        carry = ""
        stripped = text.strip()
        if stripped and set(stripped) <= _BARE_BRACKETS and out:
            out[-1]["text"] += text
            continue
        if stripped and set(stripped) <= _BARE_BRACKETS and not out:
            carry = text
            continue
        r = dict(r)
        r["text"] = text
        out.append(r)
    if carry:
        if out:
            out[-1]["text"] += carry
        else:
            out.append({"text": carry, "size": 12.0, "bold": False,
                        "color": COLORS["ink"], "hl": None, "sup": False,
                        "latin": "Times New Roman", "cs": "B Nazanin"})
    return out


class SlideParser(HTMLParser):
    """en/fa slide HTML -> blocks of runs."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []
        self.cur = None
        self.in_foot = False
        self.stack = []          # (tag, hl, bold)
        self.hl = None
        self.bold = 0
        self.sup = 0

    def _open_block(self, kind):
        self.cur = {"kind": kind, "runs": []}
        self.blocks.append(self.cur)

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "div" and "foot" in a.get("class", ""):
            self.in_foot = True
        elif tag == "p":
            cls = a.get("class", "")
            kind = "li" if "li" in cls else "quote" if "quote" in cls else (
                "fn" if ("fn" in cls or self.in_foot) else "p")
            self._open_block(kind)
        elif tag == "h3":
            self._open_block("h3")
        elif tag == "span":
            cls = a.get("class", "")
            m = re.search(r"hl\s+(\w+)", cls)
            self.stack.append(("span", self.hl, self.bold))
            if m:
                self.hl = m.group(1)
            self.bold += 1 if "hl" in cls else 0
        elif tag == "strong":
            self.stack.append(("strong", self.hl, self.bold))
            self.bold += 1
        elif tag == "sup":
            self.stack.append(("sup", self.hl, self.bold))
            self.sup += 1
        elif tag == "br" and self.cur is not None:
            self.cur["runs"].append({"text": "\n", "hl": None, "bold": False,
                                     "sup": False})

    def handle_endtag(self, tag):
        if tag == "div":
            self.in_foot = False
        elif tag in ("span", "strong", "sup"):
            if self.stack:
                t, hl, bold = self.stack.pop()
                self.hl = hl
                self.bold = bold
            if tag == "sup":
                self.sup = max(0, self.sup - 1)

    def handle_data(self, data):
        if self.cur is None:
            if not data.strip():
                return
            self._open_block("p")
        if not data:
            return
        self.cur["runs"].append({
            "text": data,
            "hl": self.hl,
            "bold": self.bold > 0,
            "sup": self.sup > 0,
        })


def parse_blocks(html):
    p = SlideParser()
    p.feed(html)
    out = []
    for b in p.blocks:
        runs = [r for r in b["runs"] if r["text"]]
        if any(r["text"].strip() for r in runs):
            b["runs"] = runs
            out.append(b)
    return out


def load_slides(path="slides-data.js"):
    raw = open(path, encoding="utf-8").read()
    data = json.loads(raw[raw.find("["):raw.rfind("]") + 1])
    slides = []
    for d in data:
        en = [b for b in parse_blocks(d["en"]) if b["kind"] != "fn"]
        fa_all = parse_blocks(d["fa"])
        fa = [b for b in fa_all if b["kind"] != "fn"]
        fn = [b for b in fa_all if b["kind"] == "fn"]
        slides.append({"en": en, "fa": fa, "fn": fn})
    return slides


def slide_spec(slide):
    """A render-agnostic description of one slide (inches + pt)."""
    shapes = []
    shapes.append({"type": "card", "rect": CARD, "fill": COLORS["paper2"],
                   "line": COLORS["line"], "radius": 24 * PX2PT / 72})
    shapes.append({"type": "strip", "rect": (CARD[0], CARD[1], STRIP_W, CARD[3]),
                   "from": COLORS["accent"], "to": COLORS["accent2"]})
    shapes.append({"type": "line", "x1": DIVIDER_X, "y1": BODY_Y,
                   "x2": DIVIDER_X, "y2": FOOT_LINE_Y - 0.12,
                   "color": COLORS["line"], "dash": "solid", "width": 1})
    shapes.append({"type": "line", "x1": CONTENT_L, "y1": FOOT_LINE_Y,
                   "x2": CONTENT_R, "y2": FOOT_LINE_Y,
                   "color": COLORS["line"], "dash": "dash", "width": 1})

    # labels (dot + text)
    shapes.append({"type": "dot", "cx": CONTENT_L + 0.03, "cy": LABEL_Y + 0.09,
                   "r": 0.032, "fill": COLORS["accent2"]})
    shapes.append({"type": "text", "rect": (CONTENT_L + 0.12, LABEL_Y, EN_W, LABEL_H),
                   "rtl": False, "valign": "t", "paras": [{
                       "align": "l", "runs": [{
                           "text": "ORIGINAL TEXT", "size": LABEL_SIZE,
                           "bold": True, "color": COLORS["label"], "spc": 1.4,
                           "sup": False, "hl": None,
                           "latin": "Times New Roman",
                           "cs": "Times New Roman"}]}]})
    shapes.append({"type": "dot", "cx": CONTENT_R - 0.03, "cy": LABEL_Y + 0.09,
                   "r": 0.032, "fill": COLORS["accent2"]})
    shapes.append({"type": "text", "rect": (FA_X, LABEL_Y, FA_W - 0.12, LABEL_H),
                   "rtl": True, "valign": "t", "paras": [{
                       "align": "r", "runs": [{
                           "text": "متن ترجمه", "size": LABEL_SIZE,
                           "bold": True, "color": COLORS["label"],
                           "sup": False, "hl": None,
                           "latin": "Times New Roman",
                           "cs": "B Nazanin"}]}]})

    shapes.append({"type": "text", "rect": (EN_X, BODY_Y, EN_W, BODY_H),
                   "rtl": False, "valign": "t",
                   "paras": blocks_to_paras(slide["en"], EN_SIZE, rtl=False)})
    shapes.append({"type": "text", "rect": (FA_X, BODY_Y, FA_W, BODY_H),
                   "rtl": True, "valign": "t",
                   "paras": blocks_to_paras(slide["fa"], FA_SIZE, rtl=True)})
    if slide["fn"]:
        shapes.append({"type": "text", "rect": (CONTENT_L, FOOT_Y,
                                                CONTENT_R - CONTENT_L, FOOT_H),
                       "rtl": True, "valign": "t",
                       "paras": blocks_to_paras(slide["fn"], FOOT_SIZE, rtl=True,
                                                foot=True)})
    return shapes


def blocks_to_paras(blocks, base, rtl, foot=False):
    paras = []
    for b in blocks:
        kind = b["kind"]
        size = base
        bold = False
        space_after = 0.55 * base
        space_before = 0
        indent_l = indent_r = 0.0
        line = 1.85 if rtl else 1.70
        if kind == "h3":
            size = base * 1.06
            bold = True
            space_after = 0.45 * base
        elif kind == "li":
            space_after = 0.2 * base
            indent_l = 0.16
        elif kind == "quote":
            space_before = 0.6 * base
            space_after = 0.7 * base
            indent_l = indent_r = 0.15
        elif foot or kind == "fn":
            size = base
            space_after = 0.3 * base
            indent_l = 0.0
            line = 1.75

        runs = []
        for r in b["runs"]:
            txt = r["text"].replace("\n", " ")
            if not txt:
                continue
            col = HL.get(r["hl"] or "", COLORS["muted"] if (foot or kind == "fn")
                         else COLORS["ink"])
            pieces = (split_by_script(txt) if rtl
                      else [(txt, True)])
            for piece, lat in pieces:
                if not piece:
                    continue
                runs.append({
                    "text": piece,
                "size": size * (0.66 if r["sup"] else 1.0),
                    "bold": bool(r["bold"] or bold or r["sup"]),
                    "color": (COLORS["accent"] if r["sup"] and not foot else col),
                    "sup": bool(r["sup"]),
                    "hl": HL.get(r["hl"]) if r["hl"] else None,
                    # B Nazanin has no Latin glyphs, so anything outside its
                    # character set is drawn with a Latin face.
                    "latin": "Times New Roman",
                    "cs": "Times New Roman" if (lat or not rtl) else "B Nazanin",
                })
        # merge neighbouring runs that look identical (keeps stray quotes and
        # brackets out of their own run, where bidi could flip them)
        merged = []
        for r in runs:
            if merged:
                prev = merged[-1]
                same = all(prev[k] == r[k] for k in
                           ("size", "bold", "color", "hl", "sup", "latin", "cs"))
                if same:
                    prev["text"] += r["text"]
                    continue
            merged.append(dict(r))
        merged = _absorb_brackets(merged)
        runs = merged
        if not runs:
            continue
        paras.append({
            "align": "r" if rtl else "l",
            "rtl": rtl,
            "space_after": space_after,
            "space_before": space_before,
            "indent_l": indent_l,
            "indent_r": indent_r,
            "line": line,
            "runs": runs,
        })
    return paras
