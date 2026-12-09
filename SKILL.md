---
name: wyatt-pptx
description: "Build a designed, editable PowerPoint deck when there is no fixed template to follow: talks, proposals, class presentations, project updates, demos, reading-group slides. Use it whenever the user asks for slides, a deck, a presentation, 簡報, 投影片 or a .pptx and has not asked for the ACM Lab template (that is acm-pptx). It plans the argument first, locks one visual theme, builds native shapes, charts and tables with a Python kit, then checks and renders the result."
metadata:
  version: "0.2.0"
---

# wyatt-pptx

A deck is an argument with pictures. This skill makes you settle the argument
first, lock one look, build every slide from native editable objects, and
look at the result before handing it over. The kit keeps slides from breaking;
it does not decide what is worth saying. Anything you would do well by hand
still applies inside it.

## Workflow

1. **Brief.** Know five things: who is in the room, what they should do or
   believe afterwards, how long the slot is, whether the deck is presented or
   read alone, and what source material exists. Ask only for what is missing
   (three questions at most); otherwise decide and say what you assumed.
2. **Skeleton.** Pick how the deck argues (`references/skeletons.md`): one
   skeleton per deck. Say which, in one line.
3. **Storyline.** Write the slide titles before any slide. Each title is a
   claim; read in order they must tell the whole story. For more than ten
   slides, show the titles and wait for a yes.
4. **Look.** Pick one theme and keep it. If the user has no preference, run
   `preview_themes.py` and show the sheet rather than describing styles.
   Record the choice (`deck.T.spec()` prints the locked spec).
5. **Build.** Write `deck.py` with the kit (`references/kit.md`). Choose each
   slide's composition from the relationship it shows
   (`references/design.md`): change, sequence, structure, quantity, emphasis.
6. **Check.** `qa.py`, fix every ERROR and WARN, then `render.py` and look at
   the sheet. Fix what you see. Repeat until a pass finds nothing.
7. **Deliver** the `.pptx`. Keep `deck.py` beside it so the deck can be rebuilt.

```bash
SKILL_DIR="$HOME/.claude/skills/wyatt-pptx"      # or the path the harness printed
python "$SKILL_DIR/scripts/preview_themes.py"    # optional: one slide per theme
python deck.py                                   # your build script -> talk.pptx
python "$SKILL_DIR/scripts/qa.py" talk.pptx
python "$SKILL_DIR/scripts/render.py" talk.pptx  # talk-render/sheet.png
```

## A build script

```python
import sys
sys.path.insert(0, r"<SKILL_DIR>/scripts")
from wp import Deck

deck = Deck("paper", title="Few-view reconstruction", lang="zh-TW")
deck.terms({"3DGS": ["3D-GS", "Gaussian splatting"]})        # one spelling per term

deck.cover("A feed-forward prior makes few-view reconstruction usable",
           "What changes when optimisation becomes one forward pass",
           kicker="Reading group", meta="Wyatt Sheu | 2026-12-02")
deck.section("Why few views fail")

s = deck.slide("Three gaps appear below eight input views")
s.callout("None of the three is fixed by training longer.", label="Key point")
s.cards([{"title": "Unseen views", "icon": "eye-off", "bullets": ["..."]},
         {"title": "Slow fitting", "icon": "stopwatch", "bullets": ["..."], "highlight": True}])
s.notes("What you will say, in full sentences.")

s = deck.slide("The gap opens below eight input views")
main, side = s.body.cols("7:3")
s.chart({...}, main)
s.stats([{"value": "+6.5 dB", "label": "at 4 views", "sub": "vs baseline"}], side)

deck.closing("Fast enough to sit inside a robot loop", ["Next: our own scenes"])
deck.save("talk.pptx")
```

Frame slides: `cover`, `agenda`, `section`, `slide`, `closing`. Blocks on a
slide: `bullets`, `cards`, `stats`, `compare`, `steps`, `timeline`, `layers`,
`heatmap`, `table`, `chart`, `image`, `quote`, `callout`, `code`; primitives
for anything else: `shape`, `line`, `connect`, `icon`, `text`. Every block
takes a `Box` (default: the slide's `body`); `s.body.cols("7:3")`,
`.rows(2)`, `.top(1.2)`, `.center(9)` carve it up.

## Refine pass (opt-in)

Only when the user asks for a second design pass on a finished deck
("redesign", "less generic", "it still looks AI-made", "看起來太像 AI").
The workflow above never changes: build V1 at full quality, then run the pass
in a work folder with `scripts/refine.py`. Read `references/refine.md` first.

- Two modes: `polish` (styling only, nothing moves) and `redesign` (art
  direction through the theme, composition on the slides that need it).
- V1 is snapshotted and never overwritten; you patch a copy of `deck.py`.
  Every slide gets a recorded decision: `KEEP`, `REFINE` or `REDESIGN`. A
  redesign records the visible problem, two different wireframes and what
  must survive. Keep what works.
- New fills on the same layout are not a redesign. The comparison calls that
  cosmetic-only; say so instead of claiming a redesign.
- V2 is delivered only when `refine.py compare` finds no lost title, note,
  number, chart value, table cell, picture, arrow or code line. Otherwise fix
  it, get the user's approval, or deliver V1.
- A look taken from the user's own decks: `refine.py profile` measures them
  into a profile, `Theme.from_profile(...)` turns it into the deck's theme.

## Rules that do not bend

- **One theme, one accent.** The accent marks the thing to look at; if
  everything is lit, nothing is. `highlight` belongs to one item per slide.
- **Titles are claims.** "Results" is a label. "Ours stays usable down to four
  views" is a claim. Two lines at most.
- **Never invent data.** Numbers come from the source. Illustrative values are
  labelled as such on the slide. A chart with error bars says what the bars are.
- **Everything stays editable.** Native shapes, tables and charts with data.
  Photos, screenshots and paper figures are the only pictures.
- **Blocks raise instead of shrinking.** When words do not fit at a readable
  size the kit stops with a message. Cut words or split the slide; do not
  lower a size floor.
- **Look before delivering.** `qa.py` passing means nothing is broken, not
  that it looks good.

## Read when needed

- `references/skeletons.md`: how a deck argues, by purpose and by paper type;
  the terminology ledger.
- `references/design.md`: the eight themes, type scale, which composition
  fits which relationship, what to avoid, the review pass.
- `references/kit.md`: every call, the chart spec, icons, cropping figures
  out of a PDF (`figure.py`).
- `references/refine.md`: the opt-in second pass: snapshot, review plan,
  content gate, reference profiles. Only on request.
- `examples/demo_deck.py`: one slide per block; run it with any theme name.
- `examples/refine_demo.py`: one deck built four ways for the refine pass.

Dependencies: `python-pptx`, `Pillow`; `PyMuPDF` and LibreOffice for
`render.py`; `numpy` and poppler (`pdftoppm`) for `figure.py`. For the ACM Lab
template, use `acm-pptx` instead.
