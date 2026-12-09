#!/usr/bin/env python3
"""What a deck says and where it puts it, read back from the .pptx itself.

A redesign is allowed to move, resize and restyle. It is not allowed to lose a
number, a note, a chart value, a table cell, a figure or an editable arrow.
This module keeps those two questions apart, and it reads the actual file, so
slides drawn by hand (a `draw` function, raw python-pptx) are covered too.

    extract(deck)          per-slide inventory: text, notes, tables, chart
                           data and error bars, pictures (hash, crop, box),
                           media, glued connectors, code, equations
    compare(v1, v2)        content lost / changed / added, apart from what
                           only moved; every blocking finding needs an
                           explicit, reasoned approval
    diagnose(a, b)         did the composition change, or only the surface?
    observe(manifest)      patterns worth a reviewer's look on each slide
    profile([manifest])    measured habits of reference decks

Stdlib + python-pptx. The thresholds below are diagnostics for a reviewer;
none of them is a target, a quota or a detector of who made a deck. An
unchanged figure can be exactly right.
"""
from __future__ import annotations

import hashlib
import json
import re
from collections import Counter
from pathlib import Path

SCHEMA = "slide-semantics/1"
FIDELITY_SCHEMA = "refine-fidelity/1"
EMU = 914400

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

MONO = ("consolas", "courier", "menlo", "monaco", "mono", "cascadia", "fira code")
ICON_MAX = 1.1            # in: a picture this small on both sides is a glyph
BIG_NUMBER = 28           # pt: a short numeric text this large is a KPI
TEXT_KEPT = 0.85          # share of a paragraph's words still on the slide
TEXT_NEW = 0.50           # below this a new sentence has no V1 support
SAME_SLOT = 0.50          # share of the smaller text box inside the other
EXHIBIT_IOU = 0.60        # below this a figure, chart or table moved
EXHIBIT_SCALE = 1.20      # past this (either way) it was resized
EXHIBIT_SHARE = 0.08      # change in the canvas share carried by exhibits
RESTRUCTURED = 0.50       # share of anchors with no counterpart
TEXT_MOVED = 0.50         # share of matched text that left its slot
SHRANK = 0.60             # an exhibit below this share of its V1 area
REPEAT_IOU = 0.80         # two slides this alike share one skeleton
GRID = (24, 14)

BLOCK, NOTE = "block", "note"


# ---------------------------------------------------------------- helpers

def sha256(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", str(text).replace("\x0b", " ")).strip()


def tokens(text: str) -> list[str]:
    return re.findall(r"[A-Za-z][A-Za-z0-9_'\-]*|[一-鿿]|\d+(?:\.\d+)?", str(text).lower())


_NUM = re.compile(r"(?<![A-Za-z0-9_.])(\d+(?:,\d{3})+|\d+)(\.\d+)?(%|[A-Za-zµ]{1,3}(?![A-Za-z]))?")
_ORDINAL = re.compile(r"^\(?\d{1,2}[.)]?$|^[①-⑳]$")
_LEAD = re.compile(r"^\(?(\d{1,2})[.)]?\s+\S")


def numbers(text: str) -> set[str]:
    """Numeric tokens with an attached unit: '120K', '6.5', '3%', '256'."""
    out = set()
    for whole, frac, unit in _NUM.findall(str(text)):
        out.add(whole.replace(",", "") + (frac or "") + (unit or ""))
    return out


def _value(token: str):
    m = re.match(r"(\d+(?:\.\d+)?)", token)
    return (float(m.group(1)), len(m.group(1).partition(".")[2])) if m else None


def _local(el) -> str:
    return el.tag.rsplit("}", 1)[-1]


def _box(v) -> list[float]:
    return [round(float(x), 3) for x in v]


def _area(b) -> float:
    return max(0.0, b[2]) * max(0.0, b[3])


def _inter(a, b) -> float:
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0.0, w) * max(0.0, h)


def _iou(a, b) -> float:
    i = _inter(a, b)
    u = _area(a) + _area(b) - i
    return i / u if u > 0 else 1.0


def _leaves(shapes, transform=(1., 1., 0., 0.), grouped=False):
    """Leaf shapes with slide coordinates in inches, through nested groups."""
    sx, sy, dx, dy = transform
    for shp in shapes:
        if _local(shp._element) == "grpSp":
            xf = shp._element.grpSpPr.xfrm
            if xf is None or xf.chExt is None or not xf.chExt.cx or not xf.chExt.cy:
                yield from _leaves(shp.shapes, transform, True)
                continue
            ax, ay = xf.ext.cx / xf.chExt.cx, xf.ext.cy / xf.chExt.cy
            yield from _leaves(shp.shapes, (sx * ax, sy * ay,
                                            dx + sx * (xf.off.x - ax * xf.chOff.x),
                                            dy + sy * (xf.off.y - ay * xf.chOff.y)), True)
            continue
        left, top = shp.left or 0, shp.top or 0
        width, height = shp.width or 0, shp.height or 0
        turn = (getattr(shp, "rotation", 0) or 0) % 180
        if abs(turn - 90) < 1:
            cx, cy = left + width / 2, top + height / 2
            left, top, width, height = cx - height / 2, cy - width / 2, height, width
        yield shp, tuple(v / EMU for v in (dx + sx * left, dy + sy * top,
                                           sx * width, sy * height)), grouped


def _srgb(parent):
    if parent is None:
        return None
    solid = parent.find(A + "solidFill")
    if solid is None:
        return None
    clr = solid.find(A + "srgbClr")
    return clr.get("val", "").upper() if clr is not None else "scheme"


def _style(shp):
    """(preset geometry, fill, line) straight from the XML; None where unset."""
    sp = shp._element.find(P + "spPr")
    if sp is None:
        return None, None, None
    geom = sp.find(A + "prstGeom")
    ln = sp.find(A + "ln")
    line = None if ln is None or ln.find(A + "noFill") is not None else (_srgb(ln) or "theme")
    fill = None if sp.find(A + "noFill") is not None else _srgb(sp)
    return (geom.get("prst") if geom is not None else None), fill, line


def default_role(shp, box, ctx):
    """'title', 'chrome' or None (content). Adapters pass their own."""
    try:
        if shp.is_placeholder:
            kind = str(shp.placeholder_format.type)
            if "TITLE" in kind and "SUB" not in kind:
                return "title"
            if any(k in kind for k in ("SLIDE_NUMBER", "FOOTER", "DATE")):
                return "chrome"
    except (AttributeError, ValueError):
        pass
    return None


# ---------------------------------------------------------------- extract

def _pts(node) -> list:
    """Cached or literal points of a chart reference, in idx order."""
    if node is None:
        return []
    out = []
    for pt in node.iter(C + "pt"):
        v = pt.find(C + "v")
        out.append((int(pt.get("idx", len(out))), v.text if v is not None else None))
    return [v for _, v in sorted(out, key=lambda t: t[0])]


def _floats(values) -> list:
    out = []
    for v in values:
        try:
            out.append(round(float(v), 9))
        except (TypeError, ValueError):
            out.append(v)
    return out


def _chart(shp, box) -> dict:
    chart = shp.chart
    space = chart._chartSpace
    plot_area = next(space.iter(C + "plotArea"), None)
    kinds, series = [], []
    for plot in (plot_area if plot_area is not None else []):
        if not _local(plot).endswith("Chart"):
            continue
        kind = _local(plot)
        bar_dir = plot.find(C + "barDir")
        if bar_dir is not None:
            kind += ":" + bar_dir.get("val", "")
        kinds.append(kind)
        for ser in plot.findall(C + "ser"):
            tx = ser.find(C + "tx")
            name = " ".join(v.text or "" for v in tx.iter(C + "v")) if tx is not None else ""
            item = {"name": norm(name),
                    "categories": [norm(v or "") for v in _pts(ser.find(C + "cat"))],
                    "values": _floats(_pts(ser.find(C + "val")))}
            if ser.find(C + "xVal") is not None or ser.find(C + "yVal") is not None:
                item["x"] = _floats(_pts(ser.find(C + "xVal")))
                item["values"] = _floats(_pts(ser.find(C + "yVal")))
            bars = []
            for eb in ser.findall(C + "errBars"):
                def val(tag):
                    node = eb.find(C + tag)
                    return node.get("val") if node is not None else None
                bars.append({"dir": val("errDir"), "type": val("errBarType"),
                             "kind": val("errValType"), "val": val("val"),
                             "plus": _floats(_pts(eb.find(C + "plus"))),
                             "minus": _floats(_pts(eb.find(C + "minus")))})
            if bars:
                item["errors"] = bars
            series.append(item)
    labels = []
    for node in space.iter(C + "title", C + "dLbl"):
        text = norm("".join(t.text or "" for t in node.iter(A + "t")))
        if text:
            labels.append(text)
    try:
        workbook = chart.part.chart_workbook.xlsx_part is not None
    except Exception:
        workbook = False
    return {"name": shp.name, "type": "+".join(kinds), "series": series,
            "labels": sorted(labels), "editable": workbook, "box": _box(box)}


def _text_item(shp, box, role):
    paras, sizes, fonts, code = [], [], set(), False
    colors, east = set(), set()
    for para in shp.text_frame.paragraphs:
        text = "".join(r.text for r in para.runs) if para.runs else para.text
        for r in para.runs:
            if r.font.size:
                sizes.append(r.font.size.pt)
            if r.font.name:
                fonts.add(r.font.name)
                code = code or any(m in r.font.name.lower() for m in MONO)
            rpr = r._r.find(A + "rPr")
            if rpr is not None and r.text.strip():
                rgb = _srgb(rpr)
                if rgb and rgb != "scheme":
                    colors.add(rgb)
                ea = rpr.find(A + "ea")
                if ea is not None and ea.get("typeface"):
                    east.add(ea.get("typeface"))
        if text.strip():
            paras.append(text.replace("\x0b", "\n").rstrip() if code else norm(text))
    if not paras:
        return None
    if role is None:
        whole = norm(" ".join(paras))
        role = "code" if code else "ordinal" if _ORDINAL.match(whole) else "body"
    if role == "code":                      # one line per entry, indentation kept
        paras = [ln.rstrip() for p in paras for ln in p.split("\n") if ln.strip()]
    return {"name": shp.name, "role": role, "text": paras, "box": _box(box),
            "pt": max(sizes) if sizes else None, "fonts": sorted(fonts),
            "colors": sorted(colors), "ea": sorted(east)}


def extract(deck, *, role=None, ids=None, frames=(), canvas=None) -> dict:
    """Read a .pptx into a manifest.

    role(shape, box_in, ctx) -> 'title' | 'chrome' | None   (None = content)
    ids     stable slide ids in deck order (default s01, s02, ...)
    frames  slide numbers the template owns outright (cover, summary): their
            content is still compared, their composition is not judged
    canvas  (x, y, w, h) in inches the author owns; default the whole slide
    """
    from pptx import Presentation
    deck = Path(deck)
    prs = Presentation(str(deck))
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    role = role or default_role
    slides = []
    for n, slide in enumerate(prs.slides, 1):
        ctx = {"n": n, "W": W, "H": H, "slide": slide}
        texts, tables, charts, pictures, edges, sig = [], [], [], [], [], []
        panel_boxes = []
        stats = Counter()
        fonts, fills = set(), set()
        by_id = {}
        leaves = list(_leaves(slide.shapes))
        for shp, box, _ in leaves:
            by_id[shp.shape_id] = shp
        for shp, box, grouped in leaves:
            tag = _local(shp._element)
            prst, fill, line = _style(shp)
            kind = role(shp, box, ctx)
            stats["shapes"] += 1
            if tag == "cxnSp":
                st = next(shp._element.iter(A + "stCxn"), None)
                en = next(shp._element.iter(A + "endCxn"), None)

                def end(node):
                    target = by_id.get(int(node.get("id", -1))) if node is not None else None
                    if target is None:
                        return None
                    label = norm(target.text_frame.text) if target.has_text_frame else ""
                    return label or target.name
                stats["lines"] += 1
                if kind != "chrome":
                    edges.append({"name": shp.name, "from": end(st), "to": end(en),
                                  "glued": st is not None and en is not None})
                sig.append(("line", _box(box), line))
                continue
            if getattr(shp, "has_chart", False):
                stats["charts"] += 1
                charts.append(_chart(shp, box))
                sig.append(("chart", _box(box), _sig(charts[-1])))
                continue
            if getattr(shp, "has_table", False):
                stats["tables"] += 1
                rows = [[norm(c.text_frame.text) for c in row.cells] for row in shp.table.rows]
                tables.append({"name": shp.name, "rows": rows, "box": _box(box)})
                sig.append(("table", _box(box), rows))
                continue
            if tag == "pic":
                stats["pictures"] += 1
                try:
                    image = shp.image
                    digest, px = image.sha1, list(image.size)
                except Exception:
                    digest, px = "linked:" + shp.name, None
                crop = [round(getattr(shp, k, 0) or 0, 4) for k in
                        ("crop_left", "crop_top", "crop_right", "crop_bottom")]
                small = max(box[2], box[3]) <= ICON_MAX or "icon" in shp.name.lower()
                pictures.append({"name": shp.name, "sha1": digest, "crop": crop,
                                 "box": _box(box), "px": px, "icon": small,
                                 "chrome": kind == "chrome"})
                sig.append(("pic", _box(box), digest, crop))
                continue
            if prst == "roundRect":
                stats["rounded"] += 1
            if prst == "ellipse" and abs(box[2] - box[3]) < 0.05 and box[2] <= 1.3:
                stats["discs"] += 1
            if fill and min(box[2], box[3]) >= 0.5 and kind != "chrome":
                stats["panels"] += 1
                if min(box[2], box[3]) >= 0.8:
                    panel_boxes.append(_box(box))
            if fill:
                fills.add(fill)
            item = None
            if shp.has_text_frame and shp.text_frame.text.strip():
                item = _text_item(shp, box, kind)
            if item:
                item["panel"] = bool(fill)
                item["grouped"] = grouped
                texts.append(item)
                fonts.update(item["fonts"])
            sig.append((tag, prst, _box(box), fill, line, item["text"] if item else None))
        if not any(t["role"] == "title" for t in texts):
            top = [t for t in texts if t["role"] == "body" and t["box"][1] < 0.3 * H
                   and (t["pt"] or 0) >= 24]
            if top:
                max(top, key=lambda t: t["pt"])["role"] = "title"
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes = "\n".join(norm(p) for p in
                              slide.notes_slide.notes_text_frame.text.split("\n") if p.strip())
        media = []
        for rel in slide.part.rels.values():
            kind = rel.reltype.rsplit("/", 1)[-1]
            if kind not in ("video", "media", "audio"):
                continue
            ref = "external:" + rel.target_ref if rel.is_external else \
                hashlib.sha1(rel.target_part.blob).hexdigest()
            if ref not in media:
                media.append(ref)
        equations = sorted({norm("".join(t.text or "" for t in m.iter(M + "t")))
                            for m in slide._element.iter(M + "oMath")} - {""})
        title = next((" ".join(t["text"]) for t in texts if t["role"] == "title"), "")
        bg = slide._element.find(".//" + P + "bg/" + P + "bgPr")
        stats = {k: stats.get(k, 0) for k in ("shapes", "rounded", "panels", "discs", "lines",
                                             "pictures", "charts", "tables")}
        stats["fonts"], stats["fills"] = sorted(fonts), sorted(fills)
        slides.append({
            "n": n, "id": ids[n - 1] if ids and n <= len(ids) else f"s{n:02d}",
            "title": title, "frame": n in set(frames), "background": _srgb(bg),
            "texts": texts, "notes": notes, "tables": tables, "charts": charts,
            "pictures": pictures, "media": media, "edges": edges, "equations": equations,
            "panels": panel_boxes,
            "stats": stats,
            "signature": hashlib.sha1(json.dumps(sig, sort_keys=True, default=str,
                                                 ensure_ascii=False).encode()).hexdigest(),
        })
    return {"schema": SCHEMA, "deck": deck.name, "sha256": sha256(deck),
            "slide_size": [round(W, 3), round(H, 3)],
            "canvas": _box(canvas) if canvas else [0, 0, round(W, 3), round(H, 3)],
            "slides": slides}


def _sig(obj) -> str:
    keep = {k: v for k, v in obj.items() if k not in ("name", "box", "editable")}
    return hashlib.sha1(json.dumps(keep, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


# ---------------------------------------------------------------- views

def _paras(slide, roles=("body",)) -> list[str]:
    return [p for t in slide["texts"] if t["role"] in roles for p in t["text"]]


def _visible(slide) -> str:
    """Everything a viewer can read on the slide, code and chrome excluded."""
    parts = _paras(slide, ("title", "body"))
    for t in slide["tables"]:
        parts += [c for row in t["rows"] for c in row]
    for c in slide["charts"]:
        parts += c["labels"]
        for s in c["series"]:
            parts += [s["name"]] + s["categories"]
    return "\n".join(parts)


def _chart_values(slide) -> list[float]:
    out = []
    for c in slide["charts"]:
        for s in c["series"]:
            out += [v for v in s["values"] + s.get("x", []) if isinstance(v, float)]
            for bar in s.get("errors", []):
                out += [v for v in bar["plus"] + bar["minus"] if isinstance(v, float)]
    return out


def exhibits(slide) -> list[tuple[str, str, list[float]]]:
    out = [("picture", p["sha1"], p["box"]) for p in slide["pictures"]
           if not p["icon"] and not p.get("chrome")]
    out += [("chart", _sig(c), c["box"]) for c in slide["charts"]]
    out += [("table", _sig(t), t["box"]) for t in slide["tables"]]
    return out


def text_anchors(slide) -> list[tuple[str, list[float]]]:
    out = []
    for t in slide["texts"]:
        if t["role"] not in ("body", "code"):
            continue
        key = norm(" ".join(t["text"]))
        if len(key) >= 2:
            out.append((key, t["box"]))
    return out


def _share(slide, canvas) -> tuple[float, float]:
    """(share of the canvas carried by exhibits, share of the largest one)."""
    total = _area(canvas) or 1.0
    areas = [_inter(b, canvas) for _, _, b in exhibits(slide)]
    return (min(1.0, sum(areas) / total), max(areas, default=0.0) / total)


def _grid(slide, size) -> set:
    W, H = size
    cells = set()
    boxes = [b for _, _, b in exhibits(slide)] + [b for _, b in text_anchors(slide)]
    for x, y, w, h in boxes:
        for i in range(max(0, int(x / W * GRID[0])), min(GRID[0], int((x + w) / W * GRID[0]) + 1)):
            for j in range(max(0, int(y / H * GRID[1])), min(GRID[1], int((y + h) / H * GRID[1]) + 1)):
                cells.add((i, j))
    return cells


def _shape(slide) -> tuple:
    """How many pictures, charts, tables and text blocks: a slide's rough kind."""
    kinds = Counter(k for k, _, _ in exhibits(slide))
    return (kinds["picture"], kinds["chart"], kinds["table"], len(text_anchors(slide)))


# ---------------------------------------------------------------- diagnose

def _match_text(a, b):
    """Pair text anchors: identical words first, then the closest rewording."""
    pairs, left, free = [], [], list(range(len(b)))
    for key, box in a:
        hit = next((j for j in free if b[j][0] == key), None)
        if hit is None:
            left.append((key, box))
        else:
            free.remove(hit)
            pairs.append((box, b[hit][1]))
    for key, box in left[:]:
        ta = set(tokens(key))
        best, score = None, 0.5
        for j in free:
            tb = set(tokens(b[j][0]))
            s = len(ta & tb) / max(1, len(ta | tb))
            if s > score:
                best, score = j, s
        if best is not None:
            free.remove(best)
            left.remove((key, box))
            pairs.append((box, b[best][1]))
    return pairs, len(left), len(free)


def diagnose(a: dict, b: dict, size, canvas=None) -> dict:
    """Composition or surface? Compare where the content of two slides sits."""
    canvas = canvas or [0, 0, size[0], size[1]]
    out = {"rounded": [a["stats"]["rounded"], b["stats"]["rounded"]],
           "shapes": [a["stats"]["shapes"], b["stats"]["shapes"]]}
    if a["signature"] == b["signature"]:
        return {**out, "level": "unchanged", "why": "identical shapes"}
    pairs, lost, new = _match_text(text_anchors(a), text_anchors(b))
    moved = sum(1 for x, y in pairs
                if _inter(x, y) < SAME_SLOT * min(_area(x), _area(y)))
    ex_a, ex_b = exhibits(a), exhibits(b)
    free = list(range(len(ex_b)))
    matched = changed = 0
    for kind, key, box in ex_a:
        hit = next((j for j in free if ex_b[j][0] == kind and ex_b[j][1] == key), None)
        if hit is None:                 # same kind in the same place, other content
            keys = {k for _, k, _ in ex_a}
            hit = next((j for j in free if ex_b[j][0] == kind and ex_b[j][1] not in keys
                        and _iou(box, ex_b[j][2]) >= EXHIBIT_IOU), None)
        if hit is None:
            lost += 1
            continue
        free.remove(hit)
        matched += 1
        other = ex_b[hit][2]
        ratio = _area(other) / _area(box) if _area(box) else 1.0
        if _iou(box, other) < EXHIBIT_IOU or not 1 / EXHIBIT_SCALE <= ratio <= EXHIBIT_SCALE:
            changed += 1
    new += len(free)
    sa, sb = _share(a, canvas), _share(b, canvas)
    total = len(pairs) + matched + lost + new
    why = []
    if pairs and moved / len(pairs) >= TEXT_MOVED:
        why.append(f"{moved}/{len(pairs)} text blocks left their slot")
    if changed:
        why.append(f"{changed}/{matched} exhibits moved or resized")
    if abs(sb[0] - sa[0]) >= EXHIBIT_SHARE:
        why.append(f"exhibits carry {sa[0]:.0%} -> {sb[0]:.0%} of the canvas")
    if total and (lost + new) / total >= RESTRUCTURED:
        why.append(f"{lost + new}/{total} content blocks were restructured")
    out.update({
        "level": "composition" if why else "surface",
        "why": "; ".join(why) or "content sits in the same slots; only fills, outlines, "
                                 "shape kinds or type changed",
        "text": {"matched": len(pairs), "moved": moved},
        "exhibits": {"matched": matched, "changed": changed},
        "unmatched": {"v1": lost, "v2": new},
        "exhibit_share": [round(sa[0], 3), round(sb[0], 3)],
        "largest_exhibit": [round(sa[1], 3), round(sb[1], 3)],
    })
    return out


# ---------------------------------------------------------------- observe

def observe(manifest: dict) -> dict[str, list[str]]:
    """Per-slide patterns worth a look. Each is a question, not a defect:
    three equal panels are right when the three things are parallel."""
    size, canvas = manifest["slide_size"], manifest["canvas"]
    grids = {s["id"]: _grid(s, size) for s in manifest["slides"]}
    out = {}
    for s in manifest["slides"]:
        notes = []
        if s["frame"]:
            out[s["id"]] = ["template frame slide: keep"]
            continue
        panels = Counter((round(b[2], 1), round(b[3], 1)) for b in s.get("panels", []))
        same = max(panels.values(), default=0)
        if same >= 3:
            notes.append(f"equal-panels:{same}")
        if s["stats"]["discs"] >= 3:
            notes.append(f"discs:{s['stats']['discs']}")
        big = [t for t in s["texts"] if t["role"] == "body" and (t["pt"] or 0) >= BIG_NUMBER
               and len(" ".join(t["text"])) <= 12 and numbers(" ".join(t["text"]))]
        if len(big) >= 3:
            notes.append(f"big-numbers:{len(big)}")
        share, largest = _share(s, canvas)
        if exhibits(s):
            notes.append(f"exhibit-share:{share:.2f}")
        elif s["edges"]:
            notes.append(f"native-diagram:{len(s['edges'])}-edges")
        else:
            notes.append("text-only")
        if exhibits(s) and largest < 0.25:
            notes.append(f"largest-exhibit:{largest:.2f}")
        mine, kind = grids[s["id"]], _shape(s)
        twins = [o["id"] for o in manifest["slides"] if o["id"] != s["id"] and not o["frame"]
                 and sum(kind) >= 3 and _shape(o) == kind
                 and len(mine & grids[o["id"]]) / len(mine | grids[o["id"]]) >= REPEAT_IOU]
        if twins:
            notes.append("same-skeleton-as:" + ",".join(twins[:6]))
        out[s["id"]] = notes
    return out


# ---------------------------------------------------------------- compare

def _approved(finding, approvals):
    for rule in approvals or []:
        if rule.get("kind") != finding["kind"] or not str(rule.get("why", "")).strip():
            continue
        if not rule.get("match") or str(rule["match"]) in finding["detail"]:
            rule["_used"] = True
            return str(rule["why"]).strip()
    return None


def _clip(text, n=96) -> str:
    text = norm(text)
    return text if len(text) <= n else text[:n - 1] + "…"


def _slide_findings(a: dict, b: dict) -> list[dict]:
    out = []

    def add(kind, detail, severity=BLOCK):
        out.append({"kind": kind, "severity": severity, "detail": detail})

    if norm(a["title"]) != norm(b["title"]):
        add("title-changed", f"{_clip(a['title'])!r} -> {_clip(b['title'])!r}")
    if a["notes"] != b["notes"]:
        add("notes-changed", f"speaker notes differ ({len(a['notes'])} -> {len(b['notes'])} "
                             "characters); the notes carry the reasoning and its sources")

    # words
    pa, pb = _paras(a), _paras(b)
    set_a, set_b = set(pa), set(pb)
    bag_b = set(tokens(_visible(b)))
    known_a = set(tokens(_visible(a) + "\n" + a["notes"]))
    reflowed = 0
    for p in pa:
        if p in set_b:
            continue
        words = tokens(p)
        if not any(w[0].isalpha() for w in words):
            continue                                   # a bare number: see value-lost
        kept = sum(1 for w in words if w in bag_b) / max(1, len(words))
        if kept >= TEXT_KEPT:
            reflowed += 1
        else:
            add("text-changed", f"{_clip(p)!r}: {kept:.0%} of its words remain on the slide")
    if reflowed:
        add("reflowed", f"{reflowed} paragraph(s) re-chunked with their words kept", NOTE)
    for q in pb:
        if q in set_a:
            continue
        words = tokens(q)
        known = sum(1 for w in words if w in known_a) / max(1, len(words))
        if known < TEXT_NEW:
            if len(words) >= 3:
                add("text-added", f"{_clip(q)!r} is not supported by V1's slide or notes; "
                                  "check it against the source")
            else:
                add("label-added", f"{_clip(q)!r}", NOTE)

    # values
    vis_a, vis_b = numbers(_visible(a)), numbers(_visible(b))
    for v in sorted(vis_a - vis_b):
        add("value-lost", f"{v!r} was on the V1 slide and is gone")
    known = vis_a | numbers(a["notes"]) | numbers("\n".join(_paras(a, ("ordinal",))))
    leads = {m.group(1) for q in pb for m in [_LEAD.match(q)] if m}
    if {"1", "2"} <= leads:                            # "1 ...", "2 ...": a numbered list
        known |= leads
    data = _chart_values(a)
    for v in sorted(numbers("\n".join(_paras(b, ("title", "body")))) - known):
        parsed = _value(v)
        if parsed and any(round(d, parsed[1]) == parsed[0] for d in data):
            continue                                   # a direct label of chart data
        add("value-added", f"{v!r} appears in V2 but not in V1's slide, notes, table or "
                           "chart data; never introduce a number during a redesign")

    # code
    code_a = [ln.strip() for ln in _paras(a, ("code",))]
    code_b = {ln.strip() for ln in _paras(b, ("code",))}
    gone = [ln for ln in code_a if ln not in code_b]
    if gone:
        only_comments = all(ln.startswith(("#", "//", "--", "/*", "*")) for ln in gone)
        add("code-comment-changed" if only_comments else "code-changed",
            f"{len(gone)} code line(s) no longer verbatim, first: {_clip(gone[0], 70)!r}")

    # tables and charts
    for what, changed_kind in (("tables", "table-changed"), ("charts", "chart-data-changed")):
        free = list(b[what])
        rest = []
        for item in a[what]:
            hit = next((o for o in free if _sig(o) == _sig(item)), None)
            if hit is None:
                rest.append(item)
                continue
            free.remove(hit)
            if what == "charts" and item["editable"] and not hit["editable"]:
                add("chart-not-editable", f"{item['name']!r} lost its embedded data")
        for item in rest:
            if what == "tables":
                twin = next((o for o in free if len(o["rows"]) == len(item["rows"])), None) or \
                    (free[0] if free else None)
                if twin is None:
                    add("table-lost", f"{item['name']!r} ({len(item['rows'])} rows) is gone "
                                      "or no longer a native table")
                    continue
                free.remove(twin)
                cells = [(r, c, x, y) for r, (ra, rb) in enumerate(zip(item["rows"], twin["rows"]))
                         for c, (x, y) in enumerate(zip(ra, rb)) if x != y]
                detail = (f"row {cells[0][0] + 1} col {cells[0][1] + 1}: {_clip(cells[0][2], 40)!r} "
                          f"-> {_clip(cells[0][3], 40)!r}" if cells else "row or column count differs")
                add(changed_kind, f"{item['name']!r}: {max(1, len(cells))} cell(s) differ, {detail}")
            else:
                names = [s["name"] for s in item["series"]]
                twin = next((o for o in free if [s["name"] for s in o["series"]] == names), None) or \
                    (free[0] if free else None)
                if twin is None:
                    add("chart-lost", f"{item['name']!r} (series {', '.join(names) or '-'}) is "
                                      "gone or no longer a native chart")
                    continue
                free.remove(twin)
                if item["series"] != twin["series"]:
                    add(changed_kind, f"{item['name']!r}: categories, values or error bars "
                                      f"differ ({_chart_diff(item, twin)})")
                if item["type"] != twin["type"]:
                    add("chart-type-changed", f"{item['name']!r}: {item['type']} -> {twin['type']}")
                if item["labels"] != twin["labels"]:
                    add("chart-label-changed",
                        f"{item['name']!r}: titles or point labels {item['labels']} -> {twin['labels']}")
                if item["editable"] and not twin["editable"]:
                    add("chart-not-editable", f"{item['name']!r} lost its embedded data")
        for item in free:
            add("table-added" if what == "tables" else "chart-added",
                f"{item['name']!r} is new; record where its data comes from")

    # pictures
    free = [p for p in b["pictures"] if not p.get("chrome")]
    icons_gone = 0
    for pic in [p for p in a["pictures"] if not p.get("chrome")]:
        hit = next((o for o in free if o["sha1"] == pic["sha1"]), None)
        if hit is None:
            if pic["icon"]:
                icons_gone += 1
            else:
                add("picture-lost", f"{pic['name']!r} ({pic['sha1'][:10]}) is not on the V2 slide")
            continue
        free.remove(hit)
        if any(abs(x - y) > 0.002 for x, y in zip(pic["crop"], hit["crop"])):
            add("crop-changed", f"{pic['name']!r}: crop {pic['crop']} -> {hit['crop']}")
        ratio = _area(hit["box"]) / _area(pic["box"]) if _area(pic["box"]) else 1.0
        if not pic["icon"] and ratio < SHRANK:
            add("picture-shrank", f"{pic['name']!r} is {ratio:.0%} of its V1 area; "
                                  "check that it still reads at slide size", NOTE)
        elif not pic["icon"] and _iou(pic["box"], hit["box"]) < 0.90:
            add("picture-moved", f"{pic['name']!r} moved or resized ({ratio:.0%} of its V1 area)", NOTE)
    if icons_gone:
        add("icon-removed", f"{icons_gone} glyph-sized picture(s) removed", NOTE)
    for pic in free:
        if not pic["icon"]:
            add("picture-added", f"{pic['name']!r} ({pic['sha1'][:10]})")

    # media, edges, equations, navigation
    for ref in a["media"]:
        if ref not in b["media"]:
            add("media-lost", f"video or audio {ref[:16]} is no longer attached")
    for ref in b["media"]:
        if ref not in a["media"]:
            add("media-added", f"video or audio {ref[:16]} is new")
    have = Counter((e["from"], e["to"]) for e in b["edges"] if e["from"] and e["to"])
    glued = Counter((e["from"], e["to"]) for e in b["edges"] if e["glued"])
    # lines in V2 that are attached to nothing, beyond those V1 already had
    loose = sum(1 for e in b["edges"] if not e["glued"]) - \
        sum(1 for e in a["edges"] if not e["glued"])
    for e in a["edges"]:
        if not e["glued"]:
            continue
        key = (e["from"], e["to"])
        if glued[key]:
            glued[key] -= 1
        elif have[key] or loose > 0:
            loose -= 0 if have[key] else 1
            add("connector-unglued", f"{e['from']!r} -> {e['to']!r} no longer follows its shapes")
        else:
            add("edge-lost", f"the arrow {e['from']!r} -> {e['to']!r} is gone; a diagram's "
                             "edges are content")
    for eq in a["equations"]:
        if eq not in b["equations"]:
            add("equation-lost", f"{_clip(eq, 60)!r}")
    nav_a, nav_b = set(_paras(a, ("chrome",))), set(_paras(b, ("chrome",)))
    if nav_a != nav_b:
        add("nav-label-changed", f"frame text {sorted(nav_a - nav_b)[:3]} -> "
                                 f"{sorted(nav_b - nav_a)[:3]}", NOTE)
    marks = sum(1 for t in a["texts"] if t["role"] == "ordinal") - \
        sum(1 for t in b["texts"] if t["role"] == "ordinal")
    if marks > 0:
        add("ordinal-removed", f"{marks} bare numbering mark(s) removed", NOTE)
    return out


def _chart_diff(a, b) -> str:
    if len(a["series"]) != len(b["series"]):
        return f"{len(a['series'])} -> {len(b['series'])} series"
    for sa, sb in zip(a["series"], b["series"]):
        for key in ("name", "categories", "values", "x", "errors"):
            if sa.get(key) != sb.get(key):
                return f"series {sa['name']!r} {key}"
    return "series order"


def compare(v1: dict, v2: dict, review: dict | None = None, deck_findings=()) -> dict:
    """V1 against V2. `review` is the review plan: decisions and approvals.
    `deck_findings` are findings the caller already has (QA, changed assets)."""
    review = review or {}
    plan = {s.get("id"): s for s in review.get("slides", [])}
    size, canvas = v1["slide_size"], v1.get("canvas")
    deck, slides = list(deck_findings), []

    def deck_add(kind, detail, severity=BLOCK):
        deck.append({"kind": kind, "severity": severity, "detail": detail})

    a_list, b_list = v1["slides"], v2["slides"]
    if len(a_list) == len(b_list):
        pairs = list(zip(a_list, b_list))
    else:
        deck_add("slide-count", f"{len(a_list)} -> {len(b_list)} slides; splitting, merging "
                                "and reordering need the user's approval")
        by_id = {s["id"]: s for s in b_list}
        by_title = {norm(s["title"]): s for s in b_list if s["title"]}
        pairs, used = [], set()
        for s in a_list:
            hit = by_id.get(s["id"]) if not re.fullmatch(r"s\d\d", s["id"]) else None
            hit = hit or by_title.get(norm(s["title"]))
            if hit is None or hit["n"] in used:
                deck_add("slide-missing", f"slide {s['n']} {_clip(s['title'], 60)!r} has no "
                                          "counterpart in V2")
                continue
            used.add(hit["n"])
            pairs.append((s, hit))
        for s in b_list:
            if s["n"] not in used:
                deck_add("slide-added", f"V2 slide {s['n']} {_clip(s['title'], 60)!r} is new")
    for a, b in pairs:
        entry = plan.get(a["id"], {})
        decision = str(entry.get("decision", "")).upper()
        findings = _slide_findings(a, b)
        comp = diagnose(a, b, size, canvas) if not a["frame"] else \
            {"level": "unchanged" if a["signature"] == b["signature"] else "frame",
             "why": "template frame slide"}
        if decision == "KEEP" and (comp["level"] != "unchanged" or findings):
            findings.append({"kind": "keep-changed", "severity": BLOCK,
                             "detail": "the plan says KEEP but the slide differs from V1"})
        if a["frame"] and comp["level"] == "frame":
            findings.append({"kind": "frame-changed", "severity": BLOCK,
                             "detail": "a template-owned slide differs from V1"})
        if decision == "REDESIGN" and comp["level"] in ("surface", "unchanged"):
            findings.append({"kind": "cosmetic-only", "severity": NOTE,
                             "detail": "planned as REDESIGN, measured as "
                                       f"{comp['level']}: {comp['why']}. Relabel it REFINE or "
                                       "change the composition; do not report it as redesigned"})
        if decision == "REFINE" and comp["level"] == "composition":
            findings.append({"kind": "composition-in-refine", "severity": NOTE,
                             "detail": f"planned as REFINE but {comp['why']}; plan it as "
                                       "REDESIGN with its wireframes"})
        for f in findings:
            if f["severity"] == BLOCK:
                f["approved"] = _approved(f, entry.get("approved"))
        slides.append({"id": a["id"], "n": a["n"], "v2_n": b["n"], "title": a["title"],
                       "decision": decision or None, "composition": comp, "findings": findings})
    for f in deck:
        if f["severity"] == BLOCK:
            f["approved"] = _approved(f, (review.get("deck") or {}).get("approved"))
    stale = [(sid, r) for sid, e in plan.items() for r in e.get("approved") or []
             if not r.pop("_used", False)]
    stale += [("deck", r) for r in (review.get("deck") or {}).get("approved") or []
              if not r.pop("_used", False)]
    for sid, rule in stale:
        deck_add("approval-unused", f"{sid}: {rule.get('kind')} matched no finding "
                                    "(or has no `why`)", NOTE)
    return finish({"schema": FIDELITY_SCHEMA, "v1": v1["sha256"], "v2": v2["sha256"],
                   "deck": deck, "slides": slides})


def finish(result: dict) -> dict:
    """(Re)compute the verdict after findings were added."""
    every = result["deck"] + [f for s in result["slides"] for f in s["findings"]]
    blocking = [f for f in every if f["severity"] == BLOCK and not f.get("approved")]
    cosmetic = [s["id"] for s in result["slides"]
                if any(f["kind"] == "cosmetic-only" for f in s["findings"])]
    levels = Counter(s["composition"]["level"] for s in result["slides"])
    result.update({
        "verdict": "fail" if blocking else "pass",
        "blocking": len(blocking),
        "approved": sum(1 for f in every if f.get("approved")),
        "notes": sum(1 for f in every if f["severity"] == NOTE),
        "levels": dict(levels), "cosmetic_only": cosmetic,
    })
    return result


# ---------------------------------------------------------------- reports

def totals(manifest: dict) -> dict:
    s = manifest["slides"]
    return {
        "Slides": len(s),
        "Rounded rectangles": sum(x["stats"]["rounded"] for x in s),
        "Filled panels": sum(x["stats"]["panels"] for x in s),
        "Shapes (all)": sum(x["stats"]["shapes"] for x in s),
        "Pictures": sum(x["stats"]["pictures"] for x in s),
        "Native charts": sum(x["stats"]["charts"] for x in s),
        "Native tables": sum(x["stats"]["tables"] for x in s),
        "Glued connectors": sum(1 for x in s for e in x["edges"] if e["glued"]),
        "Slides with notes": sum(1 for x in s if x["notes"]),
    }


def table(manifests: list[dict]) -> str:
    rows = [totals(m) for m in manifests]
    names = [m["deck"] for m in manifests]
    width = max(len(k) for k in rows[0])
    lines = [" " * width + "  " + "  ".join(f"{n[:14]:>14}" for n in names)]
    for key in rows[0]:
        lines.append(f"{key:<{width}}  " + "  ".join(f"{r[key]:>14}" for r in rows))
    return "\n".join(lines)


def report(result: dict) -> str:
    lines = []
    for f in result["deck"]:
        lines.append(_line("deck", f))
    for s in result["slides"]:
        head = f"slide {s['n']} [{s['id']}]"
        comp = s["composition"]
        tag = f"{s['decision'] or '-':8} {comp['level']}"
        if s["findings"] or comp["level"] != "unchanged":
            lines.append(f"{head}: {tag} | {comp.get('why', '')}")
        for f in s["findings"]:
            lines.append(_line("  ", f))
    lv = result["levels"]
    lines.append("")
    lines.append(f"content fidelity: {result['verdict'].upper()} "
                 f"({result['blocking']} blocking, {result['approved']} approved, "
                 f"{result['notes']} note(s))")
    lines.append("composition: " + (", ".join(f"{lv[k]} {k}" for k in
                                              ("unchanged", "surface", "composition", "frame")
                                              if lv.get(k)) or "-"))
    if result["cosmetic_only"]:
        lines.append("cosmetic-only REDESIGN: " + ", ".join(result["cosmetic_only"]) +
                     " (same slots, new skin; not a redesign)")
    return "\n".join(lines)


def _line(prefix: str, f: dict) -> str:
    if f["severity"] == NOTE:
        mark = "NOTE    "
    elif f.get("approved"):
        mark = "APPROVED"
    else:
        mark = "BLOCK   "
    tail = f"  [approved: {f['approved']}]" if f.get("approved") else ""
    return f"{prefix} {mark} {f['kind']}: {f['detail']}{tail}"


# ---------------------------------------------------------------- profile

def profile(manifests: list[dict]) -> dict:
    """Measured habits of reference decks: statistics, never their content."""
    def med(values):
        values = sorted(values)
        return round(values[len(values) // 2], 2) if values else None
    decks, all_slides = [], []
    for m in manifests:
        content = [s for s in m["slides"] if not s["frame"]]
        all_slides += [(m, s) for s in content]
        decks.append({"name": m["deck"], "sha256": m["sha256"], "slides": len(m["slides"])})
    n = max(1, len(all_slides))
    title_pt = [t["pt"] for _, s in all_slides for t in s["texts"]
                if t["role"] == "title" and t["pt"]]
    body_pt = [t["pt"] for _, s in all_slides for t in s["texts"]
               if t["role"] == "body" and t["pt"]]
    fonts = Counter(f for _, s in all_slides for f in s["stats"]["fonts"])
    head = Counter(f for _, s in all_slides for t in s["texts"] if t["role"] == "title"
                   for f in t["fonts"])
    east = Counter(f for _, s in all_slides for t in s["texts"] for f in t.get("ea", []))
    ink = Counter(c for _, s in all_slides for t in s["texts"] if t["role"] == "body"
                  for c in t.get("colors", []))
    grounds = Counter(s.get("background") or "FFFFFF" for _, s in all_slides)
    fills = Counter(f for _, s in all_slides for f in s["stats"]["fills"] if f != "scheme")
    shares = [_share(s, m["canvas"]) for m, s in all_slides]
    words = [len(tokens("\n".join(_paras(s)))) for _, s in all_slides]
    left = [min((t["box"][0] for t in s["texts"] if t["role"] in ("title", "body")), default=None)
            for _, s in all_slides]
    return {
        "schema": "design-profile/1",
        "sources": decks,
        "measured": {
            "content_slides": len(all_slides),
            "title_pt": med(title_pt), "body_pt": med(body_pt),
            "body_pt_range": [min(body_pt), max(body_pt)] if body_pt else None,
            "fonts": [f for f, _ in fonts.most_common(4)],
            "title_fonts": [f for f, _ in head.most_common(2)],
            "east_asian_fonts": [f for f, _ in east.most_common(2)],
            "backgrounds": [c for c, _ in grounds.most_common(2) if c != "scheme"],
            "text_colors": [c for c, _ in ink.most_common(6)],
            "fills": [f for f, _ in fills.most_common(6)],
            "left_margin_in": med([v for v in left if v is not None]),
            "words_per_slide": med(words),
            "text_only_share": round(sum(1 for _, s in all_slides
                                         if not exhibits(s) and not s["edges"]) / n, 2),
            "exhibit_share": med([a for a, _ in shares if a > 0]),
            "largest_exhibit": med([b for _, b in shares if b > 0]),
            "rounded_per_slide": round(sum(s["stats"]["rounded"] for _, s in all_slides) / n, 2),
            "panels_per_slide": round(sum(s["stats"]["panels"] for _, s in all_slides) / n, 2),
            "pictures_per_slide": round(sum(len([p for p in s["pictures"] if not p["icon"]])
                                            for _, s in all_slides) / n, 2),
            "charts": sum(s["stats"]["charts"] for _, s in all_slides),
            "tables": sum(s["stats"]["tables"] for _, s in all_slides),
            "notes_share": round(sum(1 for _, s in all_slides if s["notes"]) / n, 2),
        },
        "composition": [],        # the reviewer's own words: archetypes, rhythm, annotation habits
        "exceptions": [],         # where the references break their own pattern, and why
    }
