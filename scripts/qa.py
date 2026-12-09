#!/usr/bin/env python3
"""Check a deck built with the wp kit before anyone sees it.

    python scripts/qa.py talk.pptx            # reads talk.wp.json next to it
    python scripts/qa.py talk.pptx --notes    # also require speaker notes

ERROR  something is broken (a shape off the slide). Fix and rebuild.
WARN   a viewer would see it: clipped or overlapping text, type under 12pt,
       weak contrast, a term spelled two ways. Fix these too.
HINT   a design choice worth a second look: label titles, dense slides, runs
       of text-only slides, near-miss alignment, repeated layouts.

Passing does not mean the deck looks good. Render it and look (render.py).
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.text import MSO_ANCHOR

sys.path.insert(0, str(Path(__file__).resolve().parent))
from wp import measure  # noqa: E402
from wp.theme import THEMES, Theme, contrast  # noqa: E402

EMU = 914400
SMALL_OK = ("wp:footer", "wp:page")
TEXT_BLOCKS = {"bullets", "text", "quote", "callout"}
DENSE_WORDS = 110


def geometry(shape):
    left, top, w, h = shape.left, shape.top, shape.width, shape.height
    turn = (getattr(shape, "rotation", 0) or 0) % 180
    if abs(turn - 90) < 1:
        cx, cy = left + w / 2, top + h / 2
        left, top, w, h = cx - h / 2, cy - w / 2, h, w
    return left / EMU, top / EMU, w / EMU, h / EMU


def solid(fill):
    try:
        if fill.type == MSO_FILL.SOLID and fill.fore_color.type == MSO_COLOR_TYPE.RGB:
            return str(fill.fore_color.rgb)
    except (AttributeError, TypeError):
        pass
    return None


def runs_of(frame):
    for p in frame.paragraphs:
        for r in p.runs:
            if r.text.strip():
                yield p, r


def run_color(run):
    try:
        if run.font.color and run.font.color.type == MSO_COLOR_TYPE.RGB:
            return str(run.font.color.rgb)
    except (AttributeError, TypeError):
        pass
    return None


def used_height(shape, factor):
    """Estimated height the text needs inside its frame's width."""
    _, _, w, _ = geometry(shape)
    total = 0.0
    for p in shape.text_frame.paragraphs:
        runs = [r for r in p.runs if r.text]
        if not runs:
            continue
        pt = max((r.font.size.pt for r in runs if r.font.size), default=18)
        bold = any(r.font.bold for r in runs)
        spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
        indent = 0.3 if p._p.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}buChar") is not None else 0
        text = "".join(r.text for r in runs)
        total += measure.height_in(text, max(0.2, w - indent), pt, bold, factor, spacing)
        if p.space_before:
            total += p.space_before.pt / 72
    return total


def effective_theme(side: dict):
    """The theme the deck was really built with: the sidecar's resolved tokens
    (custom themes and overrides included), else the built-in of that name."""
    tokens = side.get("theme_tokens")
    if isinstance(tokens, dict):
        try:
            return Theme(dict(tokens))
        except (ValueError, KeyError, TypeError):
            pass
    return Theme(side["theme"]) if side.get("theme") in THEMES else None


def check(deck: Path, need_notes: bool = False):
    side_path = deck.with_suffix(".wp.json")
    side = json.loads(side_path.read_text(encoding="utf-8")) if side_path.exists() else {}
    theme = effective_theme(side)
    factor = theme.width if theme else 1.0
    prs = Presentation(str(deck))
    SW, SH = prs.slide_width / EMU, prs.slide_height / EMU
    errors, warns, hints = [], [], []
    meta = {s["n"]: s for s in side.get("slides", [])}
    slide_text = {}
    any_notes = any(s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()
                    for s in prs.slides)
    for n, slide in enumerate(prs.slides, 1):
        kind = meta.get(n, {}).get("kind", "content")
        bg = solid(slide.background.fill) or (theme.bg if theme else "FFFFFF")
        shapes = list(slide.shapes)
        panels = []          # (box, fill) of filled shapes, in drawing order
        frames = []          # (name, box of the text actually used)
        words = 0
        texts = []
        small = set()
        for shp in shapes:
            x, y, w, h = geometry(shp)
            if x < -0.02 or y < -0.02 or x + w > SW + 0.02 or y + h > SH + 0.02:
                errors.append(f"slide {n}: {shp.name!r} leaves the slide "
                              f"({x:.2f}, {y:.2f}, {w:.2f}x{h:.2f}in)")
            fill = solid(shp.fill) if shp.shape_type == 1 else None
            if fill and w > 0.3 and h > 0.3:
                panels.append(((x, y, w, h), fill))
            if getattr(shp, "has_table", False) and shp.has_table:
                for row in shp.table.rows:
                    for cell in row.cells:
                        texts.append(cell.text_frame.text)
                        for _, r in runs_of(cell.text_frame):
                            if r.font.size and r.font.size.pt < 12:
                                small.add(r.font.size.pt)
                continue
            if not shp.has_text_frame or not shp.text_frame.text.strip():
                continue
            text = shp.text_frame.text
            texts.append(text)
            if shp.name not in SMALL_OK:
                # a CJK word is about two characters
                words += len(re.findall(r"[A-Za-z0-9']+", text)) + \
                    len(re.findall(r"[\u4e00-\u9fff]", text)) // 2
            cx, cy = x + w / 2, y + h / 2
            behind = fill or next((f for (px, py, pw, ph), f in reversed(panels)
                                   if px <= cx <= px + pw and py <= cy <= py + ph), bg)
            for _, r in runs_of(shp.text_frame):
                pt = r.font.size.pt if r.font.size else 18
                if pt < 12 and shp.name not in SMALL_OK:
                    small.add(pt)
                col = run_color(r)
                if col:
                    ratio = contrast(col, behind)
                    floor = 3.0 if pt >= 24 or (pt >= 18 and r.font.bold) else 4.5
                    if ratio < floor - 0.05:
                        warns.append(f"slide {n}: {shp.name!r} text {col} on {behind} has contrast "
                                     f"{ratio:.1f}:1 (needs {floor}:1)")
                        break
            if shp.shape_type == 17:                       # a text box: does the text fit?
                need = used_height(shp, factor)
                if need > h + 0.18:
                    warns.append(f"slide {n}: {shp.name!r} needs about {need:.2f}in of height "
                                 f"but its box is {h:.2f}in; text will spill")
                anchor = shp.text_frame.vertical_anchor
                top = y + (h - need) / 2 if anchor == MSO_ANCHOR.MIDDLE else \
                    y + h - need if anchor == MSO_ANCHOR.BOTTOM else y
                frames.append((shp.name, (x, top, w, min(need, h))))
        if small:
            warns.append(f"slide {n}: text at {min(small):g}pt; nothing under 12pt reads in a room")
        for i in range(len(frames)):
            for j in range(i + 1, len(frames)):
                (na, (ax, ay, aw, ah)), (nb, (bx, by, bw, bh)) = frames[i], frames[j]
                ox = min(ax + aw, bx + bw) - max(ax, bx)
                oy = min(ay + ah, by + bh) - max(ay, by)
                if ox > 0.15 and oy > 0.12 and ox * oy > 0.15 * min(aw * ah, bw * bh):
                    warns.append(f"slide {n}: {na!r} and {nb!r} overlap by {ox:.2f}x{oy:.2f}in")
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slide_text[n] = " \n ".join(texts + [notes])
        if kind in ("content", "agenda"):
            title = meta.get(n, {}).get("title", "")
            if kind == "content" and title and len(re.findall(r"[A-Za-z0-9']+|[一-鿿]{2}", title)) < 4:
                hints.append(f"slide {n}: title {title!r} is a label; state the slide's claim")
            if words > DENSE_WORDS:
                hints.append(f"slide {n}: about {words} words; a slide is read in a few seconds, "
                             "move detail to the notes or split it")
            if kind == "content" and (need_notes or any_notes) and not notes.strip():
                hints.append(f"slide {n}: no speaker notes")
        boxes = [(s.name, geometry(s)) for s in shapes if s.shape_type == 1]
        boxes = [(nm, b) for nm, b in boxes if min(b[2], b[3]) >= 0.5]
        near = []
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                (na, (ax, ay, aw, ah)), (nb, (bx, by, bw, bh)) = boxes[i], boxes[j]
                if abs(aw - bw) > 0.03 or abs(ah - bh) > 0.03:
                    continue
                apart_x = ax + aw <= bx + 0.01 or bx + bw <= ax + 0.01
                apart_y = ay + ah <= by + 0.01 or by + bh <= ay + 0.01
                if apart_x and 0.025 < abs(ay - by) < 0.15:
                    near.append(f"{na!r} / {nb!r} tops differ by {abs(ay - by):.2f}in")
                elif apart_y and 0.025 < abs(ax - bx) < 0.15:
                    near.append(f"{na!r} / {nb!r} left edges differ by {abs(ax - bx):.2f}in")
        if near:
            hints.append(f"slide {n}: almost aligned: {near[0]}"
                         + (f" (+{len(near) - 1} more)" if len(near) > 1 else ""))
    # deck-level rhythm
    content = [s for s in side.get("slides", []) if s["kind"] == "content"]
    run = 0
    for s in content:
        only_text = bool(s["blocks"]) and set(s["blocks"]) <= TEXT_BLOCKS
        run = run + 1 if only_text else 0
        if run == 3:
            hints.append(f"slides up to {s['n']}: three text-only slides in a row; "
                         "turn one into a diagram, a number or a picture")
    for i in range(len(content) - 3):
        kinds = [tuple(sorted(set(s["blocks"]))) for s in content[i:i + 4]]
        if kinds[0] and len(set(kinds)) == 1:
            hints.append(f"slides {content[i]['n']}-{content[i + 3]['n']}: four slides in a row "
                         f"use the same layout ({', '.join(kinds[0])}); vary the composition")
            break
    for rule in side.get("terms", []):
        keep = re.compile(re.escape(rule["use"]))
        for variant in rule["avoid"]:
            flags = 0 if variant.lower() == rule["use"].lower() else re.IGNORECASE
            pat = re.compile(r"(?<![A-Za-z0-9])" + re.escape(variant) + r"(?![A-Za-z0-9])", flags)
            hit = [n for n, text in slide_text.items() if pat.search(keep.sub(" ", text))]
            if hit:
                warns.append(f"terms: {variant!r} on slide {', '.join(map(str, hit[:8]))}; "
                             f"the deck's spelling is {rule['use']!r}")
    return errors, warns, hints, len(prs.slides._sldIdLst)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("--notes", action="store_true", help="hint on content slides without notes")
    a = ap.parse_args()
    errors, warns, hints, n = check(Path(a.deck), a.notes)
    for e in errors:
        print(f"ERROR {e}")
    for w in warns:
        print(f"WARN  {w}")
    for h in hints:
        print(f"HINT  {h}")
    print(f"\n{n} slides: {len(errors)} error(s), {len(warns)} warning(s), {len(hints)} hint(s)")
    if errors or warns:
        print("Fix errors and warnings, rebuild, re-run. Then render and look.")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
