"""Slide: the blocks that fill a content slide."""
from __future__ import annotations

import math

from pptx.util import Inches

from . import draw, measure
from .deck import BODY_BOTTOM, GAP, MIN_BODY, MIN_LABEL, MX, PAD, W, Box, _box


def _norm_items(items):
    out = []
    for it in items:
        if isinstance(it, str):
            out.append({"text": it, "level": 0})
        elif isinstance(it, (list, tuple)):
            out.append({"text": it[0], "level": int(it[1])})
        else:
            out.append({"level": 0, **it})
    return out


class Slide:
    def __init__(self, deck, raw, kind, title, number):
        self.deck, self.raw, self.kind, self.title, self.number = deck, raw, kind, title, number
        self.T = deck.T
        self.body = Box(MX, 1.0, W - 2 * MX, BODY_BOTTOM - 1.0)
        self.blocks: list[str] = []
        self.content: list[dict] = []     # what each block was given, for the sidecar
        self.id = f"s{number:02d}"
        self._notes = ""

    # ------------------------------------------------------------ helpers
    def _rec(self, block, **given):
        """Note the block and its inputs: the sidecar keeps what the slide was
        told, so a later pass can tell a restyle from a change of content."""
        self.blocks.append(block)
        self.content.append({"block": block, **{k: v for k, v in given.items()
                                                 if v is not None}})

    def _b(self, box):
        return self.body if box is None else _box(box)

    def _h(self, textv, width, pt, bold=False, spacing=1.0, head=False):
        return measure.height_in(textv, max(0.2, width), pt, bold,
                                 self.T.head_width if head else self.T.width, spacing)

    def _y(self, b, used, valign):
        if used > b.h + 0.02:
            raise ValueError(f"slide {self.number}: content needs {used:.2f}in, the box has "
                             f"{b.h:.2f}in; cut words, split the slide, or give it a bigger box")
        return b.y + {"top": 0, "middle": (b.h - used) / 2, "bottom": b.h - used}[valign]

    def _panel(self, box, *, lit=False, hue=None, name=None):
        T = self.T
        fill = T.soft(T.accent, 0.84) if lit else (T.soft(hue, 0.88) if hue else T.surface)
        return draw.shape(self.raw, "rounded", box, fill=fill, line=T.accent if lit else None,
                          width=2.0, radius=T.radius, name=name)

    # ------------------------------------------------------------ basics
    def notes(self, textv):
        """Speaker notes: what you say, in full sentences."""
        self._notes = str(textv)
        self.raw.notes_slide.notes_text_frame.text = self._notes
        return self

    def text(self, content, box=None, *, size=None, color=None, name="wp:text", **kw):
        """Free text. No fit check: measure with care or use a block."""
        self._rec("text", text=content)
        return draw.text(self.raw, self.T, content, self._b(box), size=size, color_hex=color,
                         name=name, **kw)

    def shape(self, kind, box, *, fill=None, line=None, text=None, size=16, color=None,
              bold=False, name=None, **kw):
        """A native shape, optionally labelled. For bespoke diagrams."""
        s = draw.shape(self.raw, kind, _box(box), fill=fill, line=line, radius=kw.pop("radius", self.T.radius),
                       name=name, **kw)
        if text is not None:
            draw.label(s, self.T, text, size=size, bold=bold,
                       color_hex=color or (self.T.on(fill) if fill else self.T.ink))
        return s

    def line(self, p1, p2, *, color=None, **kw):
        return draw.line(self.raw, p1, p2, color_hex=color or self.T.muted, **kw)

    def connect(self, a, b, *, color=None, **kw):
        """A connector glued to two shapes (sides: left/right/top/bottom)."""
        return draw.connect(self.raw, a, b, color_hex=color or self.T.muted, **kw)

    def icon(self, name, xy, d=0.7, *, color=None, disc=True):
        return draw.icon(self.raw, self.T, name, xy, d, color_hex=color, disc=disc)

    # ------------------------------------------------------------ words
    def bullets(self, items, box=None, *, size=None, gap=10, valign="top"):
        """Bulleted points. Items: "text", ("text", level) or {"text", "level",
        "bold"}; **bold** works inline. Shrinks to 14pt, then raises."""
        T, b = self.T, self._b(box)
        items = _norm_items(items)
        for pt in range(size or T.body_size, MIN_BODY - 1, -1):
            hs = [self._h(it["text"], b.w - 0.3 - 0.32 * it["level"],
                          pt - (2 if it["level"] else 0), it.get("bold", False)) for it in items]
            total = sum(hs) + gap / 72 * (len(items) - 1)
            if total <= b.h:
                break
        else:
            raise ValueError(f"slide {self.number}: {len(items)} bullets do not fit {b.h:.2f}in "
                             f"at {MIN_BODY}pt; cut words or split the slide")
        y = self._y(b, total, valign)
        paras = [{"text": it["text"], "bullet": True, "level": it["level"],
                  "bold": it.get("bold", False), "space_before": gap if i else 0,
                  "size": pt - (2 if it["level"] else 0),
                  "color": T.muted if it["level"] else T.ink} for i, it in enumerate(items)]
        draw.text(self.raw, T, paras, (b.x, y, b.w, total + 0.12), size=pt, name="wp:bullets")
        self._rec("bullets", items=[it["text"] for it in items])
        return Box(b.x, y, b.w, total)

    def quote(self, textv, by=None, box=None):
        """A pulled quote: big mark, the words, who said it."""
        T, b = self.T, self._b(box)
        inner = b.w - 1.1
        for pt in range(34, 21, -2):
            th = self._h(textv, inner, pt, False, 1.1, head=True)
            if th + (0.6 if by else 0) <= b.h:
                break
        else:
            raise ValueError(f"slide {self.number}: quote does not fit; shorten it")
        y = self._y(b, th + (0.6 if by else 0), "middle")
        draw.text(self.raw, T, "“", (b.x, y - 0.3, 1.0, 1.9), size=110, bold=True,
                  font="head", color_hex=T.accent, name="wp:quote:mark")
        draw.text(self.raw, T, textv, (b.x + 1.1, y, inner, th + 0.1), size=pt, font="head",
                  spacing=1.1, name="wp:quote:text")
        if by:
            draw.text(self.raw, T, f"— {by}", (b.x + 1.1, y + th + 0.25, inner, 0.35), size=16,
                      color_hex=T.muted, name="wp:quote:by")
        self._rec("quote", text=textv, by=by)

    def callout(self, textv, label=None):
        """The slide's takeaway in a bar at the bottom. Call it before the other
        blocks: it shrinks `self.body` to what is left above it."""
        T, b = self.T, self.body
        fill = T.soft(T.accent, 0.84)
        lead = f"**{label}**  " if label else ""
        th = self._h(lead.replace("*", "") + textv, b.w - 2 * PAD, 18)
        h = th + 0.4
        panel = draw.shape(self.raw, "rounded", (b.x, b.bottom - h, b.w, h), fill=fill,
                           radius=T.radius, name="wp:callout")
        draw.text(self.raw, T, lead + textv, (b.x + PAD, b.bottom - h, b.w - 2 * PAD, h), size=18,
                  anchor="middle", color_hex=T.on(fill), name="wp:callout:text")
        self.body = Box(b.x, b.y, b.w, b.h - h - GAP)
        self._rec("callout", text=textv, label=label)
        return panel

    def code(self, source, box=None, *, size=14, title=None):
        """A code or terminal panel in the mono face. Lines must fit: no wrapping."""
        T, b = self.T, self._b(box)
        fill = T.surface if T.dark else T.ink
        ink = T.ink if T.dark else T.bg
        lines = str(source).rstrip("\n").split("\n")
        head = 0.42 if title else 0
        for pt in range(size, MIN_LABEL - 1, -1):
            lh = measure.line_h(pt, 1.1)
            widest = max(len(v) for v in lines) * pt * 0.6 / 72
            if len(lines) * lh + 2 * PAD + head <= b.h and widest <= b.w - 2 * PAD:
                break
        else:
            raise ValueError(f"slide {self.number}: code needs fewer or shorter lines to fit")
        h = len(lines) * lh + 2 * PAD + head
        draw.shape(self.raw, "rounded", (b.x, b.y, b.w, h), fill=fill, radius=T.radius,
                   name="wp:code")
        if title:
            draw.text(self.raw, T, title, (b.x + PAD, b.y + 0.16, b.w - 2 * PAD, 0.3), size=12,
                      bold=True, color_hex=T.mark(T.accent, fill), tracking=1,
                      name="wp:code:title")
        draw.text(self.raw, T, [{"text": v or " "} for v in lines],
                  (b.x + PAD, b.y + PAD + head, b.w - 2 * PAD, h - 2 * PAD - head), size=pt,
                  font="mono", color_hex=ink, spacing=1.1, name="wp:code:text")
        self._rec("code", source=str(source), title=title)
        return Box(b.x, b.y, b.w, h)

    # ------------------------------------------------------------ panels
    def cards(self, items, box=None, *, cols=None, size=17, tint=False, valign="middle"):
        """Panels of equal size. Item: {"title", "text" | "bullets", "icon",
        "tag", "highlight"}. One idea per card, two to six cards."""
        T, b = self.T, self._b(box)
        n = len(items)
        if not 1 <= n <= 8:
            raise ValueError("cards takes 1 to 8 items")
        cols = cols or (n if n <= 4 else math.ceil(n / 2))
        nrows = math.ceil(n / cols)
        cw = (b.w - GAP * (cols - 1)) / cols
        inner = cw - 2 * PAD

        def need(it, pt):
            h = PAD + (0.62 + 0.18 if it.get("icon") else 0) + (0.28 if it.get("tag") else 0)
            h += self._h(it["title"], inner, 20, True, head=True) + 0.08
            if it.get("text"):
                h += self._h(it["text"], inner, pt) + 0.04
            for bl in it.get("bullets") or []:
                h += self._h(bl, inner - 0.3, pt) + 0.07
            return h + PAD

        for pt in range(size, MIN_BODY - 1, -1):
            row_h = [max(need(it, pt) for it in items[r * cols:(r + 1) * cols])
                     for r in range(nrows)]
            total = sum(row_h) + GAP * (nrows - 1)
            if total <= b.h:
                break
        else:
            raise ValueError(f"slide {self.number}: cards need {total:.2f}in at {MIN_BODY}pt, "
                             f"box has {b.h:.2f}in; cut words or use fewer cards")
        y = self._y(b, total, valign)
        panels = []
        for i, it in enumerate(items):
            r, c = divmod(i, cols)
            if c == 0 and r:
                y += row_h[r - 1] + GAP
            x = b.x + c * (cw + GAP)
            lit = bool(it.get("highlight"))
            hue = T.accent if lit or not tint else T.hue(i)
            panels.append(self._panel((x, y, cw, row_h[r]), lit=lit, hue=hue if tint else None,
                                      name=f"wp:card:{i}"))
            fill = T.soft(T.accent, 0.84) if lit else (T.soft(hue, 0.88) if tint else T.surface)
            cy = y + PAD
            if it.get("icon"):
                draw.icon(self.raw, T, it["icon"], (x + PAD, cy), 0.62, color_hex=hue)
                cy += 0.62 + 0.18
            if it.get("tag"):
                draw.text(self.raw, T, str(it["tag"]).upper(), (x + PAD, cy, inner, 0.26), size=12,
                          bold=True, tracking=1, color_hex=T.mark(hue, fill),
                          name=f"wp:card:{i}:tag")
                cy += 0.28
            th = self._h(it["title"], inner, 20, True, head=True)
            draw.text(self.raw, T, it["title"], (x + PAD, cy, inner, th + 0.06), size=20, bold=True,
                      font="head", color_hex=T.on(fill), name=f"wp:card:{i}:title")
            cy += th + 0.08
            body = []
            if it.get("text"):
                body.append({"text": it["text"]})
            for bl in it.get("bullets") or []:
                body.append({"text": bl, "bullet": True, "space_before": 4, "bullet_color": hue})
            if body:
                draw.text(self.raw, T, body, (x + PAD, cy, inner, y + row_h[r] - cy - PAD * 0.5),
                          size=pt, color_hex=T.on(fill), name=f"wp:card:{i}:body")
        self._rec("cards", items=items)
        return panels

    def stats(self, items, box=None, *, panel=True, valign="middle"):
        """Big numbers. Item: {"value", "label", "sub", "highlight"}; `sub`
        says what the number is compared with or where it comes from."""
        T, b = self.T, self._b(box)
        n = len(items)
        if not 1 <= n <= 5:
            raise ValueError("stats takes 1 to 5 items")
        cw = (b.w - GAP * (n - 1)) / n
        pad = PAD if panel else 0.0
        inner = cw - 2 * pad
        pt = 64
        while pt > 30 and any(measure.width_in(str(it["value"]), pt, True, T.width) > inner
                              for it in items):
            pt -= 2
        vh = measure.line_h(pt, 0.9)
        heights = [pad + vh + 0.1 + self._h(it["label"], inner, 18) +
                   (0.1 + self._h(it["sub"], inner, 13) if it.get("sub") else 0) + pad
                   for it in items]
        hh = max(heights)
        y = self._y(b, hh, valign)
        panels = []
        for i, it in enumerate(items):
            x = b.x + i * (cw + GAP)
            lit = bool(it.get("highlight"))
            fill = T.soft(T.accent, 0.84) if lit else T.surface
            if panel:
                panels.append(self._panel((x, y, cw, hh), lit=lit, name=f"wp:stat:{i}"))
            on = fill if panel else T.bg
            cy = y + pad
            draw.text(self.raw, T, str(it["value"]), (x + pad, cy, inner, vh + 0.05), size=pt,
                      bold=True, font="head", spacing=0.9, color_hex=T.mark(T.accent, on, 3),
                      name=f"wp:stat:{i}:value")
            cy += vh + 0.1
            lh = self._h(it["label"], inner, 18)
            draw.text(self.raw, T, it["label"], (x + pad, cy, inner, lh + 0.05), size=18,
                      color_hex=T.on(on), name=f"wp:stat:{i}:label")
            if it.get("sub"):
                draw.text(self.raw, T, it["sub"], (x + pad, cy + lh + 0.1, inner, 0.6), size=13,
                          color_hex=T.mark(T.muted, on), name=f"wp:stat:{i}:sub")
        self._rec("stats", items=items)
        return panels

    def compare(self, before, after, box=None, *, delta=None, valign="middle"):
        """Before / after (or theirs / ours) with the change between them.
        Each side: {"tag", "title", "value", "text", "bullets"}."""
        T, b = self.T, self._b(box)
        mid = 1.3 if delta else 0.9
        pw = (b.w - mid) / 2
        inner = pw - 2 * PAD

        def need(it):
            h = PAD + (0.3 if it.get("tag") else 0)
            h += self._h(it.get("title", ""), inner, 22, True, head=True) + 0.08
            if it.get("value") is not None:
                h += measure.line_h(48, 0.9) + 0.08
            if it.get("text"):
                h += self._h(it["text"], inner, 17) + 0.04
            for bl in it.get("bullets") or []:
                h += self._h(bl, inner - 0.3, 17) + 0.07
            return h + PAD

        hh = max(need(before), need(after))
        y = self._y(b, hh, valign)
        out = []
        for k, (it, x, lit) in enumerate(((before, b.x, False), (after, b.x + pw + mid, True))):
            fill = T.soft(T.accent, 0.84) if lit else T.surface
            hue = T.accent if lit else T.muted
            out.append(self._panel((x, y, pw, hh), lit=lit, name=f"wp:compare:{k}"))
            cy = y + PAD
            if it.get("tag"):
                draw.text(self.raw, T, str(it["tag"]).upper(), (x + PAD, cy, inner, 0.28), size=12,
                          bold=True, tracking=1, color_hex=T.mark(hue, fill),
                          name=f"wp:compare:{k}:tag")
                cy += 0.3
            th = self._h(it.get("title", ""), inner, 22, True, head=True)
            draw.text(self.raw, T, it.get("title", ""), (x + PAD, cy, inner, th + 0.06), size=22,
                      bold=True, font="head", color_hex=T.on(fill), name=f"wp:compare:{k}:title")
            cy += th + 0.08
            if it.get("value") is not None:
                draw.text(self.raw, T, str(it["value"]), (x + PAD, cy, inner, 0.8), size=48,
                          bold=True, font="head", spacing=0.9, color_hex=T.mark(hue, fill, 3),
                          name=f"wp:compare:{k}:value")
                cy += measure.line_h(48, 0.9) + 0.08
            body = [{"text": it["text"]}] if it.get("text") else []
            body += [{"text": bl, "bullet": True, "space_before": 4, "bullet_color": hue}
                     for bl in it.get("bullets") or []]
            if body:
                draw.text(self.raw, T, body, (x + PAD, cy, inner, y + hh - cy - PAD * 0.5), size=17,
                          color_hex=T.on(fill), name=f"wp:compare:{k}:body")
        ay = y + hh / 2 - 0.23 - (0.2 if delta else 0)
        draw.shape(self.raw, "arrow", (b.x + pw + (mid - 0.62) / 2, ay, 0.62, 0.46), fill=T.accent,
                   name="wp:compare:arrow")
        if delta:
            draw.text(self.raw, T, delta, (b.x + pw + 0.05, ay + 0.52, mid - 0.1, 0.7), size=16,
                      bold=True, align="center", color_hex=T.mark(T.accent), name="wp:compare:delta")
        self._rec("compare", before=before, after=after, delta=delta)
        return out

    def steps(self, items, box=None, *, highlight=None, valign="middle"):
        """A left-to-right process, two to six steps: {"title", "text"}.
        Arrows are glued connectors, so the steps stay linked when moved."""
        T, b = self.T, self._b(box)
        n = len(items)
        if not 2 <= n <= 6:
            raise ValueError("steps takes 2 to 6 items")
        gapw = 0.5
        cw = (b.w - gapw * (n - 1)) / n
        inner = cw - 2 * PAD
        tpt = 18 if all(measure.lines(it["title"], inner, 18, True, T.head_width) <= 2 for it in items) else 16
        hh = max(PAD + 0.5 + 0.18 + self._h(it["title"], inner, tpt, True, head=True) + 0.06 +
                 (self._h(it["text"], inner, 15) if it.get("text") else 0) + PAD for it in items)
        y = self._y(b, hh, valign)
        panels = []
        for i, it in enumerate(items):
            x = b.x + i * (cw + gapw)
            lit = highlight == i
            fill = T.soft(T.accent, 0.84) if lit else T.surface
            panels.append(self._panel((x, y, cw, hh), lit=lit, name=f"wp:step:{i}"))
            disc = draw.shape(self.raw, "circle", (x + PAD, y + PAD, 0.5, 0.5),
                              fill=T.accent if lit else T.mark(T.muted, fill, 3),
                              name=f"wp:step:{i}:no")
            draw.label(disc, T, str(i + 1), size=15, bold=True, margin=0,
                       color_hex=T.on(T.accent if lit else T.mark(T.muted, fill, 3)))
            cy = y + PAD + 0.5 + 0.18
            th = self._h(it["title"], inner, tpt, True, head=True)
            draw.text(self.raw, T, it["title"], (x + PAD, cy, inner, th + 0.06), size=tpt,
                      bold=True, font="head", color_hex=T.on(fill), name=f"wp:step:{i}:title")
            if it.get("text"):
                draw.text(self.raw, T, it["text"], (x + PAD, cy + th + 0.06, inner,
                                                    y + hh - cy - th - 0.06 - PAD * 0.5),
                          size=15, color_hex=T.mark(T.muted, fill), name=f"wp:step:{i}:text")
            if i:
                draw.connect(self.raw, panels[i - 1], panels[i], color_hex=T.muted, width=1.75,
                             kind="straight", name=f"wp:step:{i}:arrow")
        self._rec("steps", items=items)
        return panels

    def timeline(self, items, box=None, *, current=None, valign="middle"):
        """Milestones on a rail: {"when", "title", "text"}. Everything up to
        `current` (index) reads as done."""
        T, b = self.T, self._b(box)
        n = len(items)
        if not 2 <= n <= 7:
            raise ValueError("timeline takes 2 to 7 items")
        cw = b.w / n
        inner = cw - 0.3
        below = max(self._h(it["title"], inner, 17, True) + 0.06 +
                    (self._h(it["text"], inner, 14) if it.get("text") else 0) for it in items)
        total = 0.34 + 0.3 + 0.34 + below
        y = self._y(b, total, valign)
        rail = y + 0.34 + 0.3
        first, last = b.x + cw / 2, b.x + cw * (n - 0.5)
        draw.line(self.raw, (first, rail), (last, rail), color_hex=T.line, width=2.5,
                  name="wp:timeline:rail")
        if current:
            draw.line(self.raw, (first, rail), (b.x + cw * (current + 0.5), rail),
                      color_hex=T.accent, width=2.5, name="wp:timeline:done")
        for i, it in enumerate(items):
            cx = b.x + cw * (i + 0.5)
            done = current is not None and i <= current
            now = current == i
            d = 0.34 if now else 0.22
            draw.shape(self.raw, "circle", (cx - d / 2, rail - d / 2, d, d),
                       fill=T.accent if done else T.bg, line=T.accent if done else T.muted,
                       width=2.0, name=f"wp:timeline:dot:{i}")
            draw.text(self.raw, T, it.get("when", ""), (cx - inner / 2, y, inner, 0.34), size=14,
                      bold=True, align="center", anchor="bottom",
                      color_hex=T.mark(T.accent) if done else T.muted, name=f"wp:timeline:when:{i}")
            ty = rail + 0.3
            th = self._h(it["title"], inner, 17, True)
            draw.text(self.raw, T, it["title"], (cx - inner / 2, ty, inner, th + 0.06), size=17,
                      bold=True, align="center", name=f"wp:timeline:title:{i}")
            if it.get("text"):
                draw.text(self.raw, T, it["text"], (cx - inner / 2, ty + th + 0.06, inner,
                                                    below - th), size=14, align="center",
                          color_hex=T.muted, name=f"wp:timeline:text:{i}")
        self._rec("timeline", items=items)

    def layers(self, rows, box=None, *, highlight=None, label_w=1.7):
        """A layered system, top to bottom: [{"label", "cells": [...]}]. The
        cell named by `highlight` is lit. Returns {cell text: shape}."""
        T, b = self.T, self._b(box)
        gap = 0.14
        band = (b.h - gap * (len(rows) - 1)) / len(rows)
        band = min(band, 1.5)
        if band < 0.7:
            raise ValueError(f"slide {self.number}: {len(rows)} layers leave {band:.2f}in each")
        y0 = self._y(b, band * len(rows) + gap * (len(rows) - 1), "middle")
        pad = 0.16
        cells = {}
        for i, row in enumerate(rows):
            hue = T.hue(i)
            by = y0 + i * (band + gap)
            fill = T.soft(hue, 0.86)
            draw.shape(self.raw, "rounded", (b.x, by, b.w, band), fill=fill, radius=T.radius,
                       name=f"wp:layers:band:{i}")
            draw.text(self.raw, T, row.get("label", ""), (b.x + 0.22, by, label_w - 0.3, band),
                      size=17, bold=True, anchor="middle", color_hex=T.mark(hue, fill),
                      name=f"wp:layers:label:{i}")
            names = row.get("cells") or []
            if not names:
                continue
            cw = (b.w - label_w - pad - gap * (len(names) - 1)) / len(names)
            pt = 17
            while pt > MIN_LABEL and any(measure.lines(c, cw - 0.2, pt, False, T.width) > 2
                                         for c in names):
                pt -= 1
            for j, cell in enumerate(names):
                lit = highlight == cell or highlight == (i, j)
                s = draw.shape(self.raw, "rounded", (b.x + label_w + j * (cw + gap), by + pad,
                                                     cw, band - 2 * pad),
                               fill=T.soft(T.accent, 0.84) if lit else T.bg,
                               line=T.accent if lit else T.soft(hue, 0.5), width=2.25 if lit else 1.0,
                               radius=max(T.radius, 0.04), name=f"wp:layers:cell:{i}:{j}")
                draw.label(s, T, cell, size=pt, bold=lit)
                cells[cell] = s
        self._rec("layers", rows=rows)
        return cells

    def heatmap(self, values, rows, cols, box=None, *, fmt="{:.2f}", highlight=None, color=None,
                low=None, high=None, col_title=None, size=18):
        """A value grid (ablation, confusion, correlation). Numbers only;
        None leaves a cell blank. `highlight`: (row, col) or a list of them."""
        T, b = self.T, self._b(box)
        if len(values) != len(rows) or any(len(r) != len(cols) for r in values):
            raise ValueError("heatmap values must be a rows x cols grid matching the labels")
        nums = [v for r in values for v in r if v is not None]
        if not nums or any(isinstance(v, bool) or not isinstance(v, (int, float)) for v in nums):
            raise ValueError("heatmap values must be numbers (None for a missing cell)")
        lo = min(nums) if low is None else low
        hi = max(nums) if high is None else high
        hi = hi if hi > lo else lo + 1
        ramp = T.scale(color or T.accent, 9)
        lit = set()
        if highlight is not None:
            lit = {tuple(highlight)} if isinstance(highlight[0], int) else {tuple(p) for p in highlight}
        lp = max(MIN_LABEL, size - 2)
        row_w = min(b.w * 0.34, max(measure.width_in(r, lp, False, T.width) for r in rows) + 0.3)
        col_h = measure.line_h(lp) * max(measure.lines(c, (b.w - row_w) / len(cols) - 0.1, lp, False,
                                                  T.width) for c in cols) + 0.1
        top = b.y + col_h + (0.36 if col_title else 0)
        left = b.x + row_w
        cw = (b.right - left) / len(cols)
        ch = min((b.bottom - top) / len(rows), 0.95)
        if ch < 0.36 or cw < 0.55:
            raise ValueError(f"slide {self.number}: heatmap cells would be {cw:.2f}x{ch:.2f}in")
        if col_title:
            draw.text(self.raw, T, col_title, (left, b.y, cw * len(cols), 0.32), size=lp, bold=True,
                      align="center", color_hex=T.muted, name="wp:heatmap:col-title")
        for j, c in enumerate(cols):
            draw.text(self.raw, T, c, (left + j * cw, top - col_h, cw, col_h - 0.04), size=lp,
                      align="center", anchor="bottom", name=f"wp:heatmap:col:{j}")
        grid = []
        for i, r in enumerate(rows):
            draw.text(self.raw, T, r, (b.x, top + i * ch, row_w - 0.14, ch), size=lp, align="right",
                      anchor="middle", name=f"wp:heatmap:row:{i}")
            line = []
            for j in range(len(cols)):
                v = values[i][j]
                fill = T.surface if v is None else ramp[round(min(1, max(0, (v - lo) / (hi - lo))) * 8)]
                on = (i, j) in lit
                s = draw.shape(self.raw, "rect", (left + j * cw + 0.02, top + i * ch + 0.02,
                                                  cw - 0.04, ch - 0.04), fill=fill,
                               line=T.ink if on else None, width=2.5, name=f"wp:heatmap:cell:{i}:{j}")
                if v is not None:
                    draw.label(s, T, fmt.format(v), size=size, bold=True, color_hex=T.on(fill))
                line.append(s)
            grid.append(line)
        self._rec("heatmap", values=values, rows=rows, cols=cols)
        return grid

    # ------------------------------------------------------------ data and media
    def table(self, rows, box=None, *, header=True, highlight_row=None, col_widths=None,
              size=16, align=None):
        """A native table with hairline rules. `rows` includes the header row.
        `col_widths` are weights; `align` is 'left' / 'right' / 'center' per column."""
        from pptx.enum.text import MSO_ANCHOR
        from pptx.oxml.ns import qn
        from lxml import etree
        T, b = self.T, self._b(box)
        nr, nc = len(rows), len(rows[0])
        if any(len(r) != nc for r in rows):
            raise ValueError("table rows must have the same number of cells")
        cells = [[str(c) for c in r] for r in rows]
        if col_widths is None:
            col_widths = [min(4.0, max(0.9, max(measure.width_in(r[j], size, False, T.width)
                                                for r in cells) + 0.3)) for j in range(nc)]
        widths = [b.w * v / sum(col_widths) for v in col_widths]
        if align is None:
            def numeric(j):
                body = [r[j] for r in cells[1 if header else 0:]]
                return bool(body) and all(any(ch.isdigit() for ch in v) and len(v) <= 12 for v in body)
            align = ["left" if j == 0 or not numeric(j) else "right" for j in range(nc)]
        for pt in range(size, MIN_LABEL - 1, -1):
            row_h = [max(measure.lines(c, widths[j] - 0.26, pt, header and i == 0, T.width)
                         for j, c in enumerate(r)) * pt * 1.2 / 72 + 0.2 for i, r in enumerate(cells)]
            if sum(row_h) <= b.h:
                break
        else:
            raise ValueError(f"slide {self.number}: table needs {sum(row_h):.2f}in at "
                             f"{MIN_LABEL}pt, box has {b.h:.2f}in; drop rows or split it")
        frame = self.raw.shapes.add_table(nr, nc, Inches(b.x), Inches(b.y), Inches(b.w),
                                          Inches(sum(row_h)))
        frame.name = "wp:table"
        tbl = frame.table
        pr = tbl._tbl.tblPr
        for key in ("firstRow", "bandRow"):
            pr.set(key, "0")
        style = pr.find(qn("a:tableStyleId"))
        if style is not None:
            style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"       # No Style, No Grid
        A = draw.A
        for j, wv in enumerate(widths):
            tbl.columns[j].width = Inches(wv)
        for i, r in enumerate(cells):
            tbl.rows[i].height = Inches(row_h[i])
            head = header and i == 0
            lit = highlight_row == i
            for j, c in enumerate(r):
                cell = tbl.cell(i, j)
                cell.margin_left = cell.margin_right = Inches(0.12)
                cell.margin_top = cell.margin_bottom = Inches(0.05)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                fill = T.soft(T.accent, 0.84) if lit else None
                if fill:
                    cell.fill.solid(); cell.fill.fore_color.rgb = draw.color(fill)
                else:
                    cell.fill.background()
                draw.write(cell.text_frame, T, c, size=pt, bold=head or lit, align=align[j],
                           color_hex=T.on(fill) if fill else (T.ink if not head else T.mark(T.muted)))
                tcpr = cell._tc.get_or_add_tcPr()
                rule = T.ink if head else T.line
                wpt = 12700 if head else 9525
                borders = [f'<a:ln{side} xmlns:a="{A}" w="0"><a:noFill/></a:ln{side}>'
                           for side in ("L", "R", "T")]
                borders.append(f'<a:lnB xmlns:a="{A}" w="{wpt}" cap="flat"><a:solidFill>'
                               f'<a:srgbClr val="{rule}"/></a:solidFill></a:lnB>')
                for k, xml in enumerate(borders):
                    tcpr.insert(k, etree.fromstring(xml))
        self._rec("table", rows=rows)
        return frame

    def chart(self, spec, box=None):
        """A native, editable chart with its data embedded. See references/kit.md."""
        from . import charts
        self._rec("chart", spec=spec)
        return charts.render(self, spec, self._b(box))

    def image(self, path, box=None, *, fit="contain", caption=None, rounded=True):
        """A picture. contain keeps the whole image; cover fills the box and
        crops. Returns the Box the picture actually occupies."""
        T, b = self.T, self._b(box)
        cap_h = (self._h(caption, b.w, 13) + 0.12) if caption else 0
        pic, rect = draw.picture(self.raw, path, (b.x, b.y, b.w, b.h - cap_h), fit=fit,
                                 radius=T.radius if rounded else 0, name="wp:image")
        if caption:
            draw.text(self.raw, T, caption, (b.x, rect[1] + rect[3] + 0.08, b.w, cap_h), size=13,
                      align="center", color_hex=T.muted, name="wp:image:caption")
        self._rec("image", path=str(path), fit=fit, caption=caption)
        return Box(*rect)
