# Kit reference

```python
import sys; sys.path.insert(0, r"<SKILL_DIR>/scripts")
from wp import Deck, Box
```

Coordinates are inches on a 13.333 x 7.5 slide. Text accepts `**bold**`
inline. Every block measures its words and raises a `ValueError` that says
what to do when they cannot fit.

## Deck

| Call | What it makes |
|---|---|
| `Deck(theme="swiss", title=None, footer=None, lang="en", **tokens)` | the deck; `tokens` override theme values (`accent="0057B8"`, `cjk="Noto Sans TC"`) |
| `deck.terms({"3DGS": ["3D-GS"]})` | terminology ledger checked by `qa.py` |
| `deck.cover(title, subtitle=None, kicker=None, meta=None, image=None)` | opening slide; `image` fills the right half |
| `deck.agenda(items, current=None, title="Agenda")` | numbered parts, one lit |
| `deck.section(title, subtitle=None, number=True)` | divider; later slides show the section name as kicker and footer |
| `deck.slide(title, kicker=None, subtitle=None, id=None)` | content slide; returns a `Slide` with `.body`. `id` (also on `cover`, `agenda`, `section`, `closing`) names the slide for later passes; default `s01`, `s02`, ... |
| `deck.closing(title, lines=None, kicker=None)` | the takeaway or the ask, then contact lines |
| `deck.save("talk.pptx")` | writes the file and `talk.wp.json`: resolved theme tokens, terms and, per slide, id, blocks, block inputs and notes. `WP_OUT_DIR=dir` redirects the output folder |
| `deck.T.spec()` | the locked design spec as one line |
| `deck.T.tokens()` | every resolved token as a dict; `Theme(tokens)` rebuilds the same theme |
| `Deck({...})`, `Deck(Theme.from_profile("my.profile.json"))` | a whole custom theme as a dict (same keys as a built-in), or the theme a reference profile suggests |

## Box

`s.body` is the free region under the title. Carve it up:

```python
left, right = s.body.cols("7:3")          # or cols(3), cols([1, 2, 1], gap=0.4)
top, rest = s.body.top(1.2)               # a strip, then what is left
upper, lower = s.body.rows(2)
rest, foot = s.body.bottom_strip(0.8)
narrow = s.body.center(9.0)               # centred, 9in wide
x, y, w, h = s.body                       # it is a tuple
```

## Blocks (methods of a slide; `box` defaults to `s.body`)

| Call | Items |
|---|---|
| `s.bullets(items, box, size=20)` | `"text"`, `("text", level)` or `{"text", "level", "bold"}`; returns the Box used |
| `s.cards(items, box, cols=None, tint=False)` | `{"title", "text" \| "bullets", "icon", "tag", "highlight"}`; 1-8 |
| `s.stats(items, box, panel=True)` | `{"value", "label", "sub", "highlight"}`; 1-5 |
| `s.compare(before, after, box, delta=None)` | each `{"tag", "title", "value", "text", "bullets"}` |
| `s.steps(items, box, highlight=None)` | `{"title", "text"}`; 2-6, glued arrows between |
| `s.timeline(items, box, current=None)` | `{"when", "title", "text"}`; 2-7 |
| `s.layers(rows, box, highlight=None)` | `{"label", "cells": [...]}`; returns `{cell: shape}` |
| `s.heatmap(values, rows, cols, box, fmt="{:.2f}", highlight=None, col_title=None)` | numbers, `None` for blank; `highlight=(r, c)` |
| `s.table(rows, box, header=True, highlight_row=None, col_widths=None, align=None)` | list of rows, header first |
| `s.chart(spec, box)` | see below |
| `s.image(path, box, fit="contain" \| "cover", caption=None)` | returns the Box the picture occupies |
| `s.quote(text, by=None, box)` | |
| `s.callout(text, label=None)` | takeaway bar at the bottom; **call it first**, it shrinks `s.body` |
| `s.code(source, box, title=None)` | mono panel; lines must fit, no wrapping |
| `s.notes(text)` | speaker notes |

Groups (`cards`, `stats`, `compare`, `steps`, `timeline`) centre themselves
vertically in their box; pass `valign="top"` to pin them.

## Chart spec

```python
s.chart({
    "type": "line",                       # bar, column, line, scatter, area, doughnut
    "categories": ["2", "4", "8", "16"],
    "series": [
        {"name": "Ours", "values": [22.1, 25.4, 27.8, 29.0],
         "errors": [0.6, 0.5, 0.4, 0.3],  # +/- half-widths -> native error bars
         "highlight": True},              # lit in the accent; the rest go grey
        {"name": "Baseline", "values": [15.2, 18.9, 22.4, 24.8]},
    ],
    "error_note": "bars: std over 5 seeds",   # required when any series has errors
    "end_labels": True,                   # line only: names at the line ends, no legend
    "point_labels": [{"series": 0, "index": 1, "text": "usable from 4 views",
                      "position": "above"}],
    "x_title": "Input views", "y_title": "PSNR (dB)", "minimum": 14, "maximum": 32,
    "source": "Table 2 of the paper",     # or "Illustrative values"
}, box)
```

Also: `"stacked": True | "percent"` (bar, column, area), `"highlight_points":
[3]` (single-series bar/column: light these bars), `"legend": "bottom" |
"right" | "top" | False`, `"data_labels"`, `"number_format": "0.0"`,
`"smooth"`, `"markers"`, per-series `"color"`. Scatter series use
`"points": [[x, y], ...]` instead of values and categories.

## Primitives

```python
a = s.shape("rounded", (1, 2, 3, 1), fill=s.T.surface, text="Encoder")
b = s.shape("rounded", (5, 2, 3, 1), fill=s.T.soft(s.T.accent), line=s.T.accent, text="Decoder")
s.connect(a, b, start="right", end="left")        # stays attached when shapes move
s.line((1, 4), (8, 4), arrow="end")
s.icon("robot", (1, 5), 0.7)                      # disc=False for the bare glyph
s.text("free text", (1, 6, 6, 0.5), size=16, color=s.T.muted)
```

Shape kinds: `rect`, `rounded`, `circle`, `chevron`, `pentagon`, `arrow`,
`diamond`, `hexagon`, `triangle`, `cylinder`, `parallelogram`, `cloud`,
`left_brace`, `right_brace`. Theme colours: `s.T.bg`, `surface`, `ink`,
`muted`, `line`, `accent`, `accent2`, `s.T.hue(i)`; helpers `s.T.soft(c)`
(panel tint), `s.T.on(fill)` (readable text colour), `s.T.mark(c, on)` (a
colour made readable as text).

Icons: about 155 names (`from wp import draw; draw.icon_names()`), among them
`robot`, `brain`, `chip`, `camera`, `eye`, `eye-off`, `crosshair`, `ruler`,
`stopwatch`, `speed`, `database`, `server`, `network`, `terminal`, `code`,
`bug`, `flask`, `microscope`, `chart-line`, `chart-bar`, `target`, `idea`,
`check`, `x`, `warning`, `shield`, `rocket`, `users`, `book`, `graduate`.

## Figures from a PDF

```bash
python scripts/figure.py preview --pdf paper.pdf --page 3 -o page3.png   # grid of page fractions
python scripts/figure.py detect  --pdf paper.pdf --page 3                # candidate figure boxes
python scripts/figure.py crop --pdf paper.pdf --page 3 --box 0.08,0.05,0.95,0.42 -o figs/fig2.png --trim
```

Crop from the original PDF at high resolution; keep the figure's legend and
axes; cite the figure number in the `caption`.

## Check and render

```bash
python scripts/qa.py talk.pptx [--notes]
python scripts/render.py talk.pptx [--pages 3,7] [--cols 4]
python scripts/preview_themes.py
```

## Refine (opt-in, see `refine.md`)

```bash
python scripts/refine.py snapshot talk.pptx --src deck.py [--mode polish|redesign]
python scripts/refine.py plan talk-refine
WP_OUT_DIR=talk-refine/v2 python talk-refine/v2/deck.py
python scripts/refine.py compare talk-refine
python scripts/refine.py pairs talk-refine [--pages 3,7 | --all]
python scripts/refine.py accept talk-refine -o talk-final.pptx
python scripts/refine.py inventory talk.pptx [other.pptx]
python scripts/refine.py diagnose a.pptx b.pptx
python scripts/refine.py profile ref1.pptx ref2.pptx -o my.profile.json
```
