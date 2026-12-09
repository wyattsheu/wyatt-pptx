"""Deck and Slide: the frame (cover, section, content, closing) and the blocks
that fill a slide. Every block takes a Box, measures its words first, and
raises when they cannot fit at a readable size instead of shrinking silently."""
from __future__ import annotations

import json
import math
import os
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

from . import draw, measure
from .theme import Theme, mix

W, H = 13.333, 7.5
MX = 0.75                 # left / right margin
BODY_BOTTOM = 6.72
FOOT_Y = 6.98
GAP = 0.3
PAD = 0.28
MIN_BODY = 14             # smallest size a block may shrink body text to
MIN_LABEL = 12


class Box(tuple):
    """(x, y, w, h) in inches, with helpers to carve it up."""

    def __new__(cls, x, y, w, h):
        return tuple.__new__(cls, (float(x), float(y), float(w), float(h)))

    x = property(lambda s: s[0]); y = property(lambda s: s[1])
    w = property(lambda s: s[2]); h = property(lambda s: s[3])
    right = property(lambda s: s[0] + s[2]); bottom = property(lambda s: s[1] + s[3])

    @staticmethod
    def _parts(spec, total, gap):
        if isinstance(spec, int):
            weights = [1.0] * spec
        elif isinstance(spec, str):
            weights = [float(v) for v in spec.split(":")]
        else:
            weights = [float(v) for v in spec]
        if not weights or min(weights) <= 0:
            raise ValueError("split needs positive parts, e.g. 2, '5:7' or [1, 2, 1]")
        room = total - gap * (len(weights) - 1)
        if room <= 0:
            raise ValueError("box too small to split")
        return [room * v / sum(weights) for v in weights]

    def cols(self, spec=2, gap=0.4):
        """Side-by-side boxes: cols(3), cols('5:7'), cols([1, 2])."""
        out, x = [], self.x
        for w in self._parts(spec, self.w, gap):
            out.append(Box(x, self.y, w, self.h)); x += w + gap
        return out

    def rows(self, spec=2, gap=0.3):
        """Stacked boxes: rows(2), rows('3:1')."""
        out, y = [], self.y
        for h in self._parts(spec, self.h, gap):
            out.append(Box(self.x, y, self.w, h)); y += h + gap
        return out

    def top(self, h, gap=GAP):
        """(top strip of height h, the rest below it)."""
        return Box(self.x, self.y, self.w, h), Box(self.x, self.y + h + gap, self.w, self.h - h - gap)

    def bottom_strip(self, h, gap=GAP):
        """(the rest above, bottom strip of height h)."""
        return Box(self.x, self.y, self.w, self.h - h - gap), Box(self.x, self.bottom - h, self.w, h)

    def left(self, w, gap=0.4):
        return Box(self.x, self.y, w, self.h), Box(self.x + w + gap, self.y, self.w - w - gap, self.h)

    def inset(self, dx, dy=None):
        dy = dx if dy is None else dy
        return Box(self.x + dx, self.y + dy, self.w - 2 * dx, self.h - 2 * dy)

    def center(self, w=None, h=None):
        w = self.w if w is None else min(w, self.w)
        h = self.h if h is None else min(h, self.h)
        return Box(self.x + (self.w - w) / 2, self.y + (self.h - h) / 2, w, h)


def _box(b) -> Box:
    return b if isinstance(b, Box) else Box(*b)


class Deck:
    """A presentation with one locked theme.

        deck = Deck("paper", title="Short deck name", lang="zh-TW")
        s = deck.slide("The claim this slide makes", kicker="Section")
        s.bullets(["...", "..."])
        deck.save("talk.pptx")
    """

    def __init__(self, theme="swiss", *, title=None, footer=None, lang="en", _prs=None,
                 **overrides):
        self.T = theme if isinstance(theme, Theme) else Theme(theme, **overrides)
        self.title = title
        self.footer = footer if footer is not None else (title or "")
        self.lang = lang
        self.prs = _prs or Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.slides: list[Slide] = []
        self.term_rules: list[dict] = []
        self._section = None
        self._section_no = 0

    # ---- bookkeeping
    def terms(self, rules):
        """Terminology ledger: [{"use": "3DGS", "avoid": ["3D-GS"]}] or {"3DGS": ["3D-GS"]}."""
        if isinstance(rules, dict):
            rules = [{"use": k, "avoid": [v] if isinstance(v, str) else list(v)}
                     for k, v in rules.items()]
        for r in rules:
            if not r.get("use") or not r.get("avoid"):
                raise ValueError("each term needs `use` and `avoid`")
        self.term_rules = list(rules)
        return self

    def _new(self, kind, title="", id=None):
        raw = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        fill = raw.background.fill
        fill.solid()
        fill.fore_color.rgb = draw.color(self.T.bg)
        s = Slide(self, raw, kind, title, len(self.slides) + 1)
        if id is not None:
            if not str(id).strip() or any(str(id) == o.id for o in self.slides):
                raise ValueError(f"slide id {id!r} is empty or already used")
            s.id = str(id)
        self.slides.append(s)
        return s

    def _fit_title(self, textv, width, start, floor, max_lines=2):
        T = self.T
        for pt in range(start, floor - 1, -2):
            n = measure.lines(textv, width, pt, True, T.head_width)
            if n <= max_lines:
                return pt, n
        raise ValueError(f"title {textv!r} needs more than {max_lines} lines at {floor}pt; "
                         "a title is one claim, cut it")

    # ---- frame slides
    def cover(self, title, subtitle=None, *, kicker=None, meta=None, image=None, id=None):
        """Opening slide. `meta` is the small line at the bottom (name, date,
        venue). `image` fills the right half."""
        T, s = self.T, self._new("cover", title, id)
        wtext = (W / 2 - MX - 0.3) if image else W - 2 * MX - 1.5
        if image:
            draw.picture(s.raw, image, (W / 2 + 0.2, 0, W / 2 - 0.2, H), fit="cover",
                         name="wp:cover:image")
        pt, n = self._fit_title(title, wtext, 54 if not image else 46, 34, 3)
        th = n * measure.line_h(pt, 0.95)
        sh = measure.height_in(subtitle, wtext, 22, False, T.width) if subtitle else 0
        block = (0.5 if kicker else 0) + th + (0.3 + sh if subtitle else 0)
        y = max(1.2, (H - 1.0 - block) / 2)
        draw.shape(s.raw, "rect", (MX, y - 0.42, 1.3, 0.09), fill=T.accent, name="wp:cover:mark")
        if kicker:
            draw.text(s.raw, T, kicker.upper(), (MX, y, wtext, 0.34), size=14, bold=True,
                      color_hex=T.mark(T.accent), tracking=1.5, name="wp:cover:kicker")
            y += 0.5
        paras = [{"text": title, "size": pt, "bold": True, "font": "head", "spacing": 0.95}]
        if subtitle:                      # one frame, so the subtitle follows the title's wrap
            paras.append({"text": subtitle, "size": 22, "color": T.muted, "space_before": 16})
        draw.text(s.raw, T, paras, (MX, y, wtext, th + sh + 0.5), name="wp:title")
        if meta:
            draw.line(s.raw, (MX, H - 1.05), (MX + wtext, H - 1.05), color_hex=T.line, width=0.75,
                      name="wp:cover:rule")
            draw.text(s.raw, T, meta, (MX, H - 0.9, wtext, 0.4), size=14, color_hex=T.muted,
                      name="wp:cover:meta")
        return s

    def section(self, title, subtitle=None, *, number=True, id=None):
        """A divider. Later slides carry this section's name in their footer."""
        T, s = self.T, self._new("section", title, id)
        self._section = title
        self._section_no += 1
        bg = T.accent
        fg = T.on(bg)
        s.raw.background.fill.fore_color.rgb = draw.color(bg)
        wtext = W - 2 * MX - 2.5
        pt, n = self._fit_title(title, wtext, 46, 32, 2)
        th = n * measure.line_h(pt, 0.95)
        y = (H - th) / 2 - (0.2 if subtitle else 0)
        if number:
            label = number if isinstance(number, str) else f"{self._section_no:02d}"
            draw.text(s.raw, T, label, (MX, y - 1.25, 3, 1.1), size=66, bold=True, font="head",
                      color_hex=T.mark(mix(fg, bg, 0.5), bg, 3), name="wp:section:number")
        draw.text(s.raw, T, title, (MX, y, wtext, th + 0.1), size=pt, bold=True, font="head",
                  color_hex=fg, spacing=0.95, name="wp:title")
        if subtitle:
            draw.text(s.raw, T, subtitle, (MX, y + th + 0.25, wtext, 0.9), size=20,
                      color_hex=fg, name="wp:section:subtitle")
        return s

    def agenda(self, items, *, current=None, title="Agenda", kicker=None, id=None):
        """A numbered list of the talk's parts; `current` (index) is lit."""
        T = self.T
        s = self.slide(title, kicker=kicker, kind="agenda", id=id)
        b = s.body
        row = min(0.95, b.h / max(1, len(items)))
        y = b.y + (b.h - row * len(items)) / 2
        for i, item in enumerate(items):
            on = current == i
            hue = T.accent if on or current is None else T.muted
            draw.text(s.raw, T, f"{i + 1:02d}", (b.x, y, 1.0, row), size=28, bold=True, font="head",
                      color_hex=T.mark(hue), anchor="middle", name=f"wp:agenda:no:{i}")
            draw.text(s.raw, T, item, (b.x + 1.1, y, b.w - 1.1, row), size=24, bold=on,
                      color_hex=T.ink if on or current is None else T.muted, anchor="middle",
                      name=f"wp:agenda:item:{i}")
            if i:
                draw.line(s.raw, (b.x, y), (b.right, y), color_hex=T.line, width=0.75,
                          name=f"wp:agenda:rule:{i}")
            y += row
        return s

    def slide(self, title, *, kicker=None, subtitle=None, kind="content", id=None):
        """A content slide. `title` states the slide's claim; `kicker` is the
        small label above it (defaults to the current section). `id` names the
        slide for later passes (default s01, s02, ... by position)."""
        T, s = self.T, self._new(kind, title, id)
        kicker = kicker if kicker is not None else self._section
        indent = 0.3 if T.motif == "bar" else 0.0
        tw = W - 2 * MX - indent
        pt, n = self._fit_title(title, tw, T.title_size, 26, 2)
        th = n * measure.line_h(pt, 0.95)
        y = 0.55
        if T.motif == "band":
            draw.shape(s.raw, "rect", (0, 0, W, 0.14), fill=T.accent, name="wp:frame:band")
        if T.motif == "corner":
            draw.shape(s.raw, "rect", (0, 0, 0.42, 0.42), fill=T.accent, name="wp:frame:corner")
        if kicker:
            draw.text(s.raw, T, str(kicker).upper(), (MX + indent, y, tw, 0.3), size=T.kicker_size,
                      bold=True, color_hex=T.mark(T.accent), tracking=1.5, name="wp:kicker")
            y += 0.36
        else:
            y += 0.12
        if T.motif == "bar":
            draw.shape(s.raw, "rect", (MX, y + 0.07, 0.1, th - 0.1), fill=T.accent,
                       name="wp:frame:bar")
        draw.text(s.raw, T, title, (MX + indent, y, tw, th + 0.08), size=pt, bold=True,
                  font="head", spacing=0.95, name="wp:title")
        y += th + 0.1
        if subtitle:
            sh = measure.height_in(subtitle, tw, 20, False, T.width)
            draw.text(s.raw, T, subtitle, (MX + indent, y, tw, sh + 0.06), size=20,
                      color_hex=T.muted, name="wp:subtitle")
            y += sh + 0.1
        if T.motif == "rule":
            draw.line(s.raw, (MX, y + 0.1), (W - MX, y + 0.1), color_hex=T.line, width=1.0,
                      name="wp:frame:rule")
        top = y + 0.36
        s.body = Box(MX, top, W - 2 * MX, BODY_BOTTOM - top)
        foot = self._section or self.footer
        if foot:
            draw.text(s.raw, T, foot, (MX, FOOT_Y, W - 2 * MX - 1.2, 0.26), size=T.footer_size,
                      color_hex=T.muted, name="wp:footer")
        draw.text(s.raw, T, str(s.number), (W - MX - 1.0, FOOT_Y, 1.0, 0.26), size=T.footer_size,
                  color_hex=T.muted, align="right", name="wp:page")
        return s

    def closing(self, title, lines=None, *, kicker=None, id=None):
        """Last slide: the takeaway or the ask, then contact / link lines."""
        T, s = self.T, self._new("closing", title, id)
        wtext = W - 2 * MX - 2.0
        pt, n = self._fit_title(title, wtext, 44, 30, 3)
        th = n * measure.line_h(pt, 0.95)
        lines = [lines] if isinstance(lines, str) else list(lines or [])
        lh = sum(measure.height_in(v, wtext, 20, False, T.width) + 0.08 for v in lines)
        y = (H - th - (0.45 + lh if lines else 0)) / 2
        draw.shape(s.raw, "rect", (MX, y - 0.42, 1.3, 0.09), fill=T.accent, name="wp:closing:mark")
        if kicker:
            draw.text(s.raw, T, kicker.upper(), (MX, y - 0.95, wtext, 0.34), size=14, bold=True,
                      color_hex=T.mark(T.accent), tracking=1.5, name="wp:closing:kicker")
        paras = [{"text": title, "size": pt, "bold": True, "font": "head", "spacing": 0.95}]
        paras += [{"text": v, "size": 20, "color": T.muted, "space_before": 22 if i == 0 else 4}
                  for i, v in enumerate(lines)]
        draw.text(s.raw, T, paras, (MX, y, wtext, th + lh + 0.7), name="wp:title")
        return s

    # ---- output
    def save(self, path):
        """Write the deck and its sidecar `<name>.wp.json`: the resolved theme,
        the terminology ledger and, per slide, its id, blocks, block inputs
        and notes. `WP_OUT_DIR` redirects the output folder, so a copy of a
        build script can be rebuilt elsewhere without editing its save path."""
        path = Path(path)
        if os.environ.get("WP_OUT_DIR"):
            path = Path(os.environ["WP_OUT_DIR"]) / path.name
        self.prs.core_properties.keywords = f"wp-theme:{self.T.name}"
        if self.title:
            self.prs.core_properties.title = self.title
        self.prs.save(str(path))
        from . import __version__
        side = {
            "schema": 2, "kit": __version__,
            "theme": self.T.name, "spec": self.T.spec(), "lang": self.lang,
            "tokens": {k: getattr(self.T, k) for k in ("bg", "surface", "ink", "muted", "accent")},
            "theme_tokens": self.T.tokens(),
            "terms": self.term_rules,
            "slides": [{"n": s.number, "id": s.id, "kind": s.kind, "title": s.title,
                        "blocks": s.blocks, "notes": bool(s._notes), "notes_text": s._notes,
                        "content": s.content} for s in self.slides],
        }
        path.with_suffix(".wp.json").write_text(
            json.dumps(side, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
        print(f"saved {path} ({len(self.slides)} slides, {self.T.spec()})")
        return path


from .blocks import Slide  # noqa: E402  (Slide needs Box and the constants above)
