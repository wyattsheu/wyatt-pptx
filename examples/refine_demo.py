"""One small deck, built four ways, for the refinement pass (scripts/refine.py).

    python examples/refine_demo.py v1  out.pptx    the first build
    python examples/refine_demo.py v2  out.pptx    same slots, new skin
    python examples/refine_demo.py v4  out.pptx    the composition changes
    python examples/refine_demo.py bad out.pptx    reads well, says something else

v1 is what a careful first pass produces: a figure over three icon cards, a
chart beside a column of stat tiles, a code panel beside three boxes. v2 is
what "make it look less generated" produces when only the surface is touched:
the panels and icon discs are gone and every word sits where it sat. v4 moves
things: the evidence leads and the words annotate it. `bad` is v4 with a
merged claim, a dropped number and an edited line of code: the reason V2 is
gated on content before anyone asks whether it looks better.

The evidence grid is the same in all four: repeating a layout is right when
the panels are meant to be compared. Every number here is illustrative.

Also a build script in the shape refine.py expects: the output folder can be
redirected with WP_OUT_DIR, and each slide has an id.
"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from wp import Deck  # noqa: E402

variant = sys.argv[1] if len(sys.argv) > 1 else "v1"
out = sys.argv[2] if len(sys.argv) > 2 else f"refine-demo-{variant}.pptx"
if variant not in ("v1", "v2", "v4", "bad"):
    sys.exit(__doc__)
moved = variant in ("v4", "bad")

STEPS = ["90K", "105K", "120K", "135K", "150K"]
CHART = {
    "type": "line", "categories": STEPS, "end_labels": True,
    "series": [
        {"name": "Ours", "values": [0.452, 0.418, 0.397, 0.385, 0.401],
         "errors": [0.008, 0.007, 0.006, 0.006, 0.009], "highlight": True},
        {"name": "Base", "values": [0.461, 0.431, 0.412, 0.426, 0.447],
         "errors": [0.009, 0.008, 0.007, 0.008, 0.010]},
    ],
    "error_note": "bars: std over 3 seeds", "x_title": "Training steps",
    "y_title": "Validation loss", "source": "Illustrative values",
}
CARDS = [{"title": "Encode both views", "icon": "camera", "text": "one shared backbone"},
         {"title": "Match 512 tokens", "icon": "crosshair", "text": "only where the paths cross"},
         {"title": "Refine in 3 passes", "icon": "stopwatch", "text": "coarse to fine"}]
STATS = [{"value": "0.412", "label": "Base minimum", "sub": "at 120K steps"},
         {"value": "0.385", "label": "Ours minimum", "sub": "at 135K steps"},
         {"value": "-6.6%", "label": "Ours vs Base", "sub": "at the minima"}]
CODE = ("tokens = encode(view_a, view_b)\n"
        "pairs = match(tokens, top_k=512)\n"
        "for scale in (8, 4, 2):\n"
        "    pairs = refine(pairs, scale)\n"
        "loss = l1(render(pairs), target)")
NOTES_CODE = [("Shared weights", "one encoder for both views"),
              ("Sparse matching", "512 pairs, not every pixel"),
              ("Three scales", "8, 4, then 2")]


def figures() -> list[Path]:
    """Synthetic pictures, written once to the temp folder."""
    from PIL import Image, ImageDraw
    folder = Path(tempfile.gettempdir()) / "wp-refine-demo"
    folder.mkdir(exist_ok=True)
    made = []
    for name, size, tone in (("arch", (1500, 520), (60, 100, 160)), ("case0", (640, 420), (60, 130, 110)),
                             ("case1", (640, 420), (150, 100, 60)), ("case2", (640, 420), (110, 80, 150))):
        path = folder / f"{name}.png"
        if not path.exists():
            im = Image.new("RGB", size, (244, 245, 247))
            pen = ImageDraw.Draw(im)
            for k in range(6):
                x0 = 30 + k * (size[0] - 60) // 6
                pen.rectangle([x0, 60 + 20 * (k % 3), x0 + (size[0] - 60) // 8, size[1] - 60],
                              fill=tuple(min(255, c + 22 * k) for c in tone))
            im.save(path)
        made.append(path)
    return made


def unbox(slide, prefixes):
    """The cosmetic pass: drop panel fills and icons, move nothing."""
    for shp in list(slide.raw.shapes):
        name = shp.name
        if name.startswith(("wp:icon", "wp:icon-glyph")):
            shp._element.getparent().remove(shp._element)
        elif name in prefixes or any(name.startswith(p) and name.count(":") == 2 for p in prefixes) \
                and not shp.text_frame.text.strip():
            shp.fill.background()


arch, *cases = figures()
deck = Deck("paper", title="Sparse matching, a synthetic example")

deck.cover("Matching only where the paths cross", "A synthetic deck for the refinement pass",
           kicker="Example", meta="illustrative content", id="cover")

# ---- method: a figure and three steps
s = deck.slide("Matching happens only where the two paths cross", id="method")
if not moved:
    top, bottom = s.body.rows("5:4")
    s.image(arch, top)
    s.cards(CARDS, bottom)
    if variant == "v2":
        unbox(s, ("wp:card:",))
else:
    left, right = s.body.cols("13:7")
    s.image(arch, left)
    y = right.y + 0.5
    for i, card in enumerate(CARDS):
        s.text([{"text": f"{i + 1}  **{card['title']}**", "size": 22},
                {"text": card["text"], "size": 17, "color": s.T.muted, "space_before": 4}],
               (right.x, y + i * 1.35, right.w, 1.1), name=f"step:{i}")
s.notes("The figure is the evidence. The three steps name what happens in it, left to right.")

# ---- result: a chart and what it shows
title = "Validation loss turns at 120K for Base and 135K for Ours"
s = deck.slide("Both models overfit after 135K steps" if variant == "bad" else title, id="result")
if not moved:
    main, side = s.body.cols("7:3")
    s.chart(CHART, main)
    s.stats(STATS, side, panel=variant == "v1")
else:
    top, rest = s.body.top(3.2)
    s.chart(CHART, top)
    lines = (["Both models start overfitting after 135K steps.",
              "Ours is 7.1% better at the minima."] if variant == "bad" else
             ["Base minimum 0.412 at 120K steps; Ours minimum 0.385 at 135K steps.",
              "Ours vs Base at the minima: -6.6%."])
    s.text([{"text": v, "space_before": 6 if i else 0} for i, v in enumerate(lines)],
           rest, size=18, name="finding")
s.notes("The two curves bottom out at different steps: Base at 120K, Ours at 135K. "
        "Bars are the standard deviation over 3 seeds.")

# ---- code: five lines and what three of them do
s = deck.slide("Three lines of the training loop carry the method", id="code")
code = CODE.replace("top_k=512", "top_k=256") if variant == "bad" else CODE
if not moved:
    left, right = s.body.cols("6:5")
    s.code(code, left, title="train.py")
    s.cards([{"title": a, "text": b} for a, b in NOTES_CODE], right, cols=1)
    if variant == "v2":
        unbox(s, ("wp:card:",))
else:
    panel = s.code(code, (s.body.x, s.body.y + 0.4, 6.4, s.body.h - 0.4), title="train.py", size=16)
    rows = [0, 1, 3]                       # the code lines the three notes explain
    for (head, body), row in zip(NOTES_CODE, rows):
        y = panel.y + 0.70 + row * 0.326
        s.line((panel.right + 0.08, y + 0.17), (panel.right + 0.42, y + 0.17), width=1.0)
        s.text(f"**{head}**: {body}", (panel.right + 0.5, y, s.body.right - panel.right - 0.5, 0.36),
               size=15, name=f"note:{row}")
s.notes("Encode, match, refine: the three notes sit beside the lines they explain.")

# ---- evidence grid: identical in every version
s = deck.slide("The six scenes fail in the same region", id="grid")
for i, cell in enumerate(c for row in s.body.rows(2) for c in row.cols(3)):
    s.image(cases[i % 3], cell, caption=f"Scene {i + 1}")
s.notes("Six crops in one layout so they can be compared cell by cell.")

deck.closing("Match less, refine more", ["Next: run it on our own scenes"], id="closing")
deck.save(out)
