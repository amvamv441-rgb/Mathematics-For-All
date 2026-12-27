#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tokenising + line breaking shared by the PNG preview and the PDF export.

Tokens keep the information "was there really a space before this word?" so we
never invent (or lose) spaces at run boundaries -- that is what kept producing
"Philosophyof" / "“ Ethics" in the first PDF draft.
"""
import re


def tokenize(para):
    """-> [{text, run, space_before}] for one paragraph."""
    tokens = []
    pending_space = False
    first = True
    for run in para["runs"]:
        for part in re.split(r"(\s+)", run["text"]):
            if part == "":
                continue
            if part.isspace():
                pending_space = True
                continue
            tokens.append({
                "text": part,
                "run": run,
                "space_before": (pending_space or False) and not first,
            })
            pending_space = False
            first = False
    return tokens


def break_lines(tokens, avail, measure):
    """Greedy wrap. measure(token, text) -> width in `avail` units."""
    lines, cur, cur_w = [], [], 0.0
    for tok in tokens:
        w = measure(tok, tok["text"])
        sw = measure(tok, " ") if tok["space_before"] else 0.0
        if cur and cur_w + sw + w > avail:
            lines.append(cur)
            cur, cur_w = [tok], w
        else:
            cur.append(tok)
            cur_w += sw + w
    if cur:
        lines.append(cur)
    return lines


def line_width(line, measure):
    total = 0.0
    for i, tok in enumerate(line):
        if i and tok["space_before"]:
            total += measure(tok, " ")
        total += measure(tok, tok["text"])
    return total


PERSIAN_LETTER = re.compile(r"[\u0620-\u064A\u066E-\u06D3\u06FA-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]")
# letters, Arabic-Indic digits, punctuation in the Arabic blocks
PERSIAN_ANY = re.compile(r"[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]")


def is_latin_token(text):
    """A token that must be laid out left-to-right inside Persian text."""
    return not PERSIAN_ANY.search(text)


def segments(text, rtl):
    """Split a token into (chunk, is_latin) pieces for per-script fonts."""
    import deck_layout as L
    if not rtl or not PERSIAN_ANY.search(text):
        return [(text, False)]
    return L.split_by_script(text)


def visual_groups(line):
    """Group a logical token sequence into drawable units.

    Persian tokens stay single units; runs of Latin tokens (e.g.
    "Springer Nature", "dennis.mueller3@rwth-aachen.de") are kept together and
    laid out left-to-right, the way a real bidi engine would.
    """
    groups = []
    for tok in line:
        latin = is_latin_token(tok["text"])
        if latin and groups and groups[-1]["latin"] and tok["space_before"]:
            groups[-1]["tokens"].append(tok)
        else:
            groups.append({"latin": latin, "tokens": [tok]})
    return groups


def group_width(group, measure):
    total = 0.0
    for i, tok in enumerate(group["tokens"]):
        if i and tok["space_before"]:
            total += measure(tok, " ")
        total += measure(tok, tok["text"])
    return total
