# Design: the look, the composition, the review

## Themes

One per deck. `python scripts/preview_themes.py` renders one sample slide of
each so the user can point at one.

| Theme | Look | Reach for it when |
|---|---|---|
| `swiss` | white, black, one red; heavy sans titles | talks, proposals, anything that should feel decisive |
| `paper` | warm white, navy, serif titles | research talks, reading groups |
| `midnight` | deep navy, cyan and amber | tech talks, demos, dark rooms |
| `editorial` | cream, serif headlines, terracotta | narrative decks, essays, retrospectives |
| `blueprint` | engineering blue, yellow marks | architecture and system walkthroughs |
| `forest` | white, deep green, ochre | calm reports, teaching, updates |
| `graphite` | charcoal, amber | showcase, product, portfolio |
| `lavender` | white, violet and pink, rounded | friendly explainers, class talks |

Change a token without leaving the system: `Deck("swiss", accent="0057B8")`
for a brand colour, `cjk="Noto Sans TC"` for another CJK face. Do not restyle
slide by slide. Projected in a bright room, prefer a light theme; dark themes
need a dark room or a screen.

A look of the user's own: measure two or three of their decks with
`refine.py profile` and build on `Theme.from_profile(...)` (`refine.md`). The
theme is the deck-wide constant; the composition is what varies from slide to
slide, and it follows the content, not a wish for variety.

## Type and space

- Title 32-36pt (theme), body 20pt, card text 17pt, labels 14-16pt, sources
  12-13pt. Nothing under 12pt. Big numbers 48pt and up: the jump between a
  number and its label is what reads as designed.
- The kit keeps one margin (0.75in), one gap (0.3in) and one panel padding.
  Bespoke shapes should snap to the same values.
- Leave space empty on purpose. A slide that is 60% full reads faster than
  one that is 95% full. Do not add a picture or an icon to fill a hole.

## Colour

- The accent means "look here". Use `highlight` once per slide.
- In a chart, light the series you are talking about (`"highlight": True`) and
  the kit greys the rest. Without a lit series, colours follow the palette.
- A colour keeps one meaning through the deck. Never rely on colour alone:
  label the thing as well.

## Which composition for which relationship

| The slide shows | Use |
|---|---|
| A change: before and after, theirs and ours | `compare`, with the size of the change as `delta` |
| A sequence: pipeline, method, procedure | `steps` (2-6), lit step = the new one |
| Time: plan, history, roadmap | `timeline`, `current` marks today |
| Structure: layers, modules, a stack | `layers`, lit cell = what changed |
| A few parallel ideas | `cards` (2-4 with icons; 6 at most) |
| One to four key numbers | `stats`; give each a `sub` that says compared to what |
| A trend or a comparison across categories | `chart`: line for trend, column or bar for comparison |
| A grid of values: ablation, confusion, correlation | `heatmap` |
| Exact values people will look up | `table`, with `highlight_row` |
| Evidence that exists as an image | `image` (paper figure, screenshot, photo) |
| Someone's words | `quote` |
| Commands, logs, config | `code` |
| A list of points with no structure between them | `bullets`: the last resort, not the default |

Two blocks on one slide work when one supports the other: a chart with a
`stats` tile beside it (`s.body.cols("7:3")`), a picture with three bullets.
Three blocks is usually two slides.

For a diagram none of the blocks covers, draw it: `s.shape`, `s.connect`
(glued arrows), `s.line`, `s.text`. Sketch first: what the eye lands on, the
reading path, what belongs together.

## What makes a deck look generated

- Every slide is a title and bullets. Convert at least half to another form.
- Topic titles ("Background", "Method", "Results").
- Three cards on every slide, each with an icon that means nothing.
- Centred body text, underlined titles, drop shadows, gradients as decoration.
- Four colours on one slide where one would mark the point.
- Charts with a legend the eye must travel to; label lines at their ends
  (`end_labels`) or mark the point (`point_labels`).
- A closing slide that says "Thank you".
- Tiny text because the slide tried to say everything; move it to the notes.

## The review pass

After `render.py`, look at the contact sheet and answer for every slide:

1. Where does the eye land first? Is that the point of the slide?
2. Can the title be understood without the body, and the body without you?
3. Is anything cramped, clipped, overlapping, or floating with no anchor?
4. Does the figure or chart read at this size? Could it be larger?
5. Across the sheet: same panel style, same number sizes, same chart labels?
   Is there a rhythm, or the same layout five times in a row?

When the user wants more than fixes (a redesign of a finished deck, a look
that is less generic), that is a separate, opt-in pass with its own record:
`references/refine.md`.

Fix, rebuild, render again. LibreOffice substitutes fonts it lacks, so final
line breaks are confirmed in PowerPoint; layout, colour and density are not
affected.
