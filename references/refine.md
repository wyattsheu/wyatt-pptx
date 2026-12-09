# Refining a finished deck (opt-in)

A second design pass over a deck that is already built and already passes
`qa.py`. It is off by default. Run it only when the user asks: "less generic",
"redesign this", "it still looks AI-made", "看起來太像 AI", "重新設計",
"再精修一次". Never fold it into the normal build, and never restrict the
first build to make room for it: V1 is built at full quality, exactly as
without this file.

Two levels. Pick one and say which.

| Mode | The user said | What may change |
|---|---|---|
| `polish` | "clean it up", "tidy the styling" | Fills, outlines, spacing, type size, one misplaced annotation. Nothing moves to a new slot. |
| `redesign` | "redesign", "less generic", "this still looks AI-made" | The art direction of the deck (title, meta and footer treatment, how accents are used) and the composition of the slides that need it. |

What never changes without the user's approval, on record: titles, notes,
numbers and their units, chart data and error bars, table cells, figures and
their crops, videos, a diagram's arrows, code, the slide count and order.
Native charts, tables and glued connectors stay native.

## The pass

```bash
R="$SKILL_DIR/scripts/refine.py"
python "$R" snapshot talk.pptx --src deck.py --mode redesign   # -> talk-refine/
#   look at V1, fill in talk-refine/review.json
python "$R" plan talk-refine                                    # is the plan actionable?
#   patch the COPY talk-refine/v2/deck.py, then rebuild it from this folder:
WP_OUT_DIR=talk-refine/v2 python talk-refine/v2/deck.py
python "$R" compare talk-refine                                 # content first, then composition
python "$R" pairs   talk-refine                                 # V1 | V2 renders of what changed
python "$R" accept  talk-refine -o talk-final.pptx              # V2 if it passed, V1 if not
```

1. **Snapshot.** Copies the deck, its sidecar and every `--src` file into
   `v1/` (read-only, hashed), records the hash of each image or data file the
   build script names and the kit version, and copies the sources into `v2/`.
   A second snapshot into the same folder is refused: V1 is never overwritten.
   Both passes must be built by the same kit version; `compare` blocks
   otherwise.
2. **Review.** Render V1 once (`render.py`) and look at the sheet for rhythm,
   then at each candidate slide at full size. `review.json` starts with every
   slide as `KEEP` and lists `observations` per slide (`equal-panels:3`,
   `discs:3`, `big-numbers:3`, `text-only`, `exhibit-share:0.31`,
   `same-skeleton-as:...`). An observation is a question, not a defect: three
   equal panels are right when three things are parallel, and a repeated
   skeleton is right when the panels are compared.
   Where the harness allows it, let a pass that did not build V1 write the
   review (a fresh subagent given the renders and this file); the same
   model in the same session is acceptable.
3. **Plan.** One decision per slide (below). `plan` rejects a plan that
   cannot be acted on.
4. **Patch the copy.** Edit `v2/deck.py`, never the original and never the
   built `.pptx`. Keep the edits inside the slides the plan names; a script
   that builds each slide in its own function makes that easy, a linear script
   works too. Rebuild from the folder V1 was built in so relative asset paths
   resolve; `WP_OUT_DIR` sends the output to `v2/` without touching the
   script's save path.
5. **Compare.** Fails closed. Fix what it blocks, or keep V1's slide.
6. **Look.** `pairs` renders V1 and V2 side by side for every changed slide.
   For each pair: where does the eye land, does the evidence read at this
   size, is V2 better or only different? Revert a slide to `KEEP` when it is
   only different.
7. **Deliver** one `.pptx` (and its build script) with `accept`. The work
   folder stays behind for whoever wants V1, the plan or the comparison.

## review.json

```json
{
  "mode": "redesign",
  "references": ["my.profile.json"],
  "brief": {
    "audience": "reading group, projected in a bright room",
    "density": "one claim per slide; details in the notes",
    "evidence": "the paper figure or the chart leads; text annotates it",
    "rhythm": "calm method slides, one dense result slide, a quiet close",
    "accents": "the accent marks the method's own contribution, nothing else",
    "assumptions": "used when there are no references: what you assumed and why"
  },
  "pilot": ["method", "result", "code"],
  "slides": [
    {"id": "grid", "decision": "KEEP",
     "rationale": "six crops are compared cell by cell; the repetition is the point"},
    {"id": "s07", "decision": "REFINE", "level": "styling",
     "issue": "the two source lines are 12pt muted text on a tinted panel"},
    {"id": "method", "decision": "REDESIGN", "level": "composition",
     "issue": "three icon cards repeat the caption; the figure is the evidence and gets a third of the slide",
     "wireframes": [
       {"name": "A", "sketch": "figure as hero on the left 65%, the three steps read down the right"},
       {"name": "B", "sketch": "figure full width with inline labels, one strip of explanation under it"}],
     "chosen": "A",
     "reading_path": "figure, then steps top to bottom",
     "protected": ["the figure uncropped", "512 tokens", "3 passes", "the notes"],
     "rationale": "the steps name parts of the figure, so they belong beside it",
     "approved": []}
  ],
  "deck": {"approved": []}
}
```

- `id` is the slide's own id (`deck.slide(title, id="method")`), or `s01`,
  `s02`, ... by position. Give ids to slides in any deck that may be refined.
- `level` names the kind of problem: `styling` (fill, outline, size),
  `composition` (relative size and position, grouping, reading path, what
  carries the visual weight) or `art-direction` (a deck-wide habit: eyebrow
  labels on every slide, a section colour per slide, the same footer weight
  as the title). A `composition` problem cannot be planned as `REFINE`: new
  fills on the same layout leave it standing.
- `REDESIGN` needs an `issue` a viewer could point at, two **different**
  `wireframes` (two palettes are one wireframe), the `chosen` one, the
  `reading_path`, what is `protected`, and the `rationale`.
- `redesign` mode needs the deck-level `brief` and a `pilot`: settle the
  direction on three or four representative slides (cover or method, a
  result, a dense technical slide) before touching the rest. In an autonomous
  run choose the pilot yourself; no extra question to the user is required.
- `references` names the profiles or decks the direction came from. With
  none, write `brief.assumptions` and tell the user the style is your
  assumption, not their verified preference.

## What a redesign is

Treat V1 as the source of content and assets, not as a layout to recolour.
Re-read each slide's claim and ask what a technically literate designer would
draw with no V1 in front of them.

It is a redesign when the content sits differently:

- The paper figure or the chart becomes the hero, and the explanation moves
  to annotate it: labels on the figure, the equation beside the part it
  describes, the conclusion written at the data point it is about.
- A row of stat tiles becomes one or two sentences that say what is compared
  with what. Same numbers, with their context.
- Code keeps its panel and each note sits beside the line it explains,
  instead of three boxes off to the side.
- A chart takes the width; lines are named at their ends (`end_labels`); a
  marker or a shaded band shows the region the title talks about.
- Redundant kickers, decorative dividers and icons that mean nothing are
  removed. Meaningful labels, units, citations and source lines stay.

It is not a redesign when the same slots get a new skin: cards without their
fill, icon discs removed, tiles turned into a column of bare numbers.
`compare` calls that `surface` and lists the slide under `cosmetic-only`.
Relabel it `REFINE` or change the composition; do not report it as redesigned.

Deck-wide art direction goes through the theme, not through per-slide
overrides: `Deck("paper", accent="...", title_size=36)`, a dict theme, or a
profile (below). One theme per deck still holds; what varies from slide to
slide is the composition, and that should follow the content. A deck needs
calm slides between the dense ones; not every slide has to be a designed
dashboard.

Leave alone what works. An evidence grid, a table people will look things up
in, a run of slides that deliberately share one layout: `KEEP`, with the
reason. There is no quota of slides to change, no target for moved objects,
no ban on cards or colour, and nothing here detects who made a deck.

## The gate

`compare` reads both `.pptx` files, so shapes drawn with primitives or
straight on `s.raw` are covered; slides that contain them are marked
`unverified` in the manifest, meaning the built file is their only record.
A `BLOCK` stops delivery until it is fixed or approved; a `NOTE` is
information.

| Blocks | Meaning |
|---|---|
| `title-changed`, `notes-changed`, `text-changed`, `text-added` | Wording was lost or introduced. Re-chunked text whose words are all still on the slide is only a note. |
| `value-lost`, `value-added` | A number left the slide, or one appeared that is not in V1's slide, notes, table or chart data. |
| `chart-data-changed`, `chart-lost`, `chart-type-changed`, `chart-label-changed`, `chart-not-editable` | Categories, values, error bars, titles or embedded data differ; or a native chart became a picture. |
| `table-changed`, `table-lost` | A cell differs or the table is no longer native. |
| `picture-lost`, `picture-added`, `crop-changed` | Images are matched by content hash. A recropped or re-exported image shows up here for review. Glyph-sized icons are only noted. |
| `media-lost`, `edge-lost`, `connector-unglued`, `equation-lost`, `code-changed`, `code-comment-changed` | Video, a diagram's arrows and their attachment, equations, code lines. |
| `keep-changed` | A slide planned as `KEEP` differs from V1. |
| `slide-count`, `slide-missing`, `slide-added` | Splitting, merging or reordering needs approval. |
| `qa-error`, `qa-warn` | `qa.py` reports something on V2 that it did not report on V1. |
| `v1-modified`, `asset-changed`, `kit-changed` | The baseline, a source file or the kit changed between the passes. |

An approval is the user's decision, written where the comparison can see it:

```json
"approved": [{"kind": "title-changed", "why": "user asked for the shorter title"},
             {"kind": "value-added", "match": "135K", "why": "Table 3 of the paper; cited in the notes"}]
```

It needs a `why`, covers only its `kind` (and `match`, when given) on that
slide, and is printed with every later comparison. Do not approve your own
change on the user's behalf.

A passing gate means nothing V1 said was lost. It does not mean a merged
sentence is still true: when a title or an annotation was rewritten, read it
against the chart and the notes (two curves with minima at different steps
are not "both overfit after step N").

## A look taken from reference decks

```bash
python "$R" profile ref1.pptx ref2.pptx -o my.profile.json
python "$R" inventory talk.pptx ref1.pptx          # counts side by side
```

`profile` measures two or three decks the user points at and writes a
versioned JSON: fonts (Latin and East Asian), title and body sizes, colours,
margins, how much of the slide the evidence takes, panels and pictures per
slide, text-only share, and a suggested `theme`. It stores statistics, never
slide content; keep profiles of private decks out of a public repository.

```python
from wp import Deck, Theme
deck = Deck(Theme.from_profile("my.profile.json", accent="0057B8"), title="...")
```

The suggested theme is an ordinary Theme dict: overrides work, `qa.py` reads
the resolved tokens from the sidecar. Numbers cannot hold everything: render
the references, compare the sheets side by side with yours, and write what
you see under `composition` (slide archetypes, where annotations sit, title
and footer treatment) and `exceptions`. A profile is never applied to V1.

## When you deliver

Say which mode ran, how many slides were kept, refined and redesigned, and
which were only restyled. Say what was checked (content fidelity against V1,
`qa.py`, a LibreOffice render) and what was not (PowerPoint fonts and
connectors, a fact-check against the source, the user's own taste). Never
claim that a check shows the deck looks hand-made, and never call V2 better
before the user has seen it; offer V1 when they prefer it.

Synthetic example: `examples/refine_demo.py` builds one deck four ways
(first build, same slots unboxed, a real recomposition, and a wrong redesign
that the gate stops).
