"""Text measurement without font files, so a deck lays out the same on every
machine. Widths are em fractions of a typical sans face; a theme scales them
with its `width` factor and blocks keep a safety margin on top."""
from __future__ import annotations

import unicodedata

NARROW = set("iIl.,:;'|!jt()[]{}’‘")
MID_NARROW = set("frJ-\"*/\\")
WIDE = set("mwMW@%&—")
SAFETY = 1.06
NATURAL = 1.2      # a face's own line height, in ems; "single" spacing in PowerPoint


def char_em(ch: str) -> float:
    if ch == " ":
        return 0.28
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    if ch in NARROW:
        return 0.26
    if ch in MID_NARROW:
        return 0.36
    if ch in WIDE:
        return 0.86
    if ch.isdigit():
        return 0.556
    if ch.isupper():
        return 0.68
    return 0.52


def width_in(text: str, pt: float, bold: bool = False, factor: float = 1.0) -> float:
    em = sum(char_em(c) for c in str(text))
    return em * pt / 72 * factor * (1.07 if bold else 1.0) * SAFETY


def _tokens(text: str):
    """Words for Latin text; every CJK character can break on its own."""
    word = ""
    for ch in text:
        wide = unicodedata.east_asian_width(ch) in ("W", "F")
        if ch == " " or wide:
            if word:
                yield word
                word = ""
            yield ch
        else:
            word += ch
    if word:
        yield word


def lines(text: str, width: float, pt: float, bold: bool = False, factor: float = 1.0) -> int:
    """Wrapped line count of `text` (which may contain newlines) in `width` inches."""
    total = 0
    for para in str(text).split("\n"):
        n, cur = 1, 0.0
        for tok in _tokens(para):
            w = width_in(tok, pt, bold, factor) / SAFETY
            if tok == " ":
                if cur > 0:
                    cur += w
                continue
            if cur + w > width / SAFETY and cur > 0:
                n, cur = n + 1, 0.0
            cur += w
        total += n
    return total


def line_h(pt: float, spacing: float = 1.0) -> float:
    """Height of one line in inches at proportional `spacing` (1.0 = single)."""
    return pt * NATURAL * spacing / 72


def height_in(text: str, width: float, pt: float, bold: bool = False, factor: float = 1.0,
              spacing: float = 1.0) -> float:
    return lines(text, width, pt, bold, factor) * line_h(pt, spacing)
