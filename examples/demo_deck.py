"""A tour of the kit: one slide per block. Run it with any theme:

    python examples/demo_deck.py paper out.pptx

All numbers here are illustrative and say so on the slide.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from wp import Deck  # noqa: E402

theme = sys.argv[1] if len(sys.argv) > 1 else "paper"
out = sys.argv[2] if len(sys.argv) > 2 else f"demo-{theme}.pptx"
image = sys.argv[3] if len(sys.argv) > 3 else None

deck = Deck(theme, title="wyatt-pptx tour")
deck.terms({"3DGS": ["3D-GS"]})

deck.cover("A feed-forward prior makes few-view reconstruction usable",
           "What changes when optimisation is replaced by one forward pass",
           kicker="Reading group", meta="Wyatt Sheu  |  2026-12-02  |  illustrative content")

deck.agenda(["Why few views fail", "The prior", "What we measured", "What it means for us"],
            current=0)

deck.section("Why few views fail", "Per-scene optimisation has nothing to lean on")

s = deck.slide("Three gaps appear below eight input views")
s.callout("None of the three is fixed by training longer.", label="Key point")
s.cards([
    {"title": "Unseen views", "icon": "eye-off",
     "bullets": ["Back and profile never observed", "Geometry collapses to a billboard"]},
    {"title": "Ambiguous depth", "icon": "ruler",
     "bullets": ["Many surfaces explain 4 images", "Floaters appear in free space"]},
    {"title": "Slow fitting", "icon": "stopwatch", "highlight": True,
     "bullets": ["40 min per scene", "Too slow for a robot in the loop"]},
])
s.notes("Each card is one failure mode. The lit card is the one this talk addresses.")

s = deck.slide("One forward pass replaces most of the optimisation")
s.compare(
    {"tag": "Before", "title": "Per-scene optimisation", "value": "40 min",
     "bullets": ["Fits every scene from scratch", "Needs 100+ posed views"]},
    {"tag": "After", "title": "Feed-forward prior", "value": "20 s",
     "bullets": ["One forward pass, short fine-tune", "Works from 4 views"]},
    delta="120x faster")
s.notes("Illustrative values. Say what the number is compared with.")

s = deck.slide("The pipeline has four stages and only one is new")
s.steps([
    {"title": "Capture", "text": "4 posed RGB views"},
    {"title": "Predict", "text": "Prior outputs 3DGS in one pass"},
    {"title": "Refine", "text": "200 steps on the input views"},
    {"title": "Render", "text": "Novel views at 60 fps"},
], highlight=1)

s = deck.slide("Only the reconstruction layer changes in our stack")
s.layers([
    {"label": "Perception", "cells": ["Depth", "Segmentation", "Reconstruction"]},
    {"label": "Planning", "cells": ["Task planner", "Motion planner"]},
    {"label": "Control", "cells": ["Impedance", "Gripper"]},
], highlight="Reconstruction")

deck.section("What we measured")

s = deck.slide("The gap opens below eight input views")
main, side = s.body.cols("7:3")
s.chart({"type": "line", "end_labels": True, "categories": ["2", "4", "8", "16", "32"],
         "x_title": "Input views", "y_title": "PSNR (dB)", "minimum": 14, "maximum": 32,
         "series": [{"name": "Ours", "values": [22.1, 25.4, 27.8, 29.0, 29.6],
                     "errors": [0.6, 0.5, 0.4, 0.3, 0.3], "highlight": True},
                    {"name": "Baseline", "values": [15.2, 18.9, 22.4, 24.8, 26.0],
                     "errors": [1.4, 1.1, 0.8, 0.6, 0.5]}],
         "error_note": "bars: std over 5 seeds", "source": "Illustrative values"}, main)
s.stats([{"value": "+6.5 dB", "label": "at 4 views", "sub": "vs baseline, same scenes",
          "highlight": True}], side)

s = deck.slide("Removing the prior costs the most on every test set")
s.heatmap([[3.9, 4.6, 3.1], [1.2, 2.0, 0.9], [2.1, 1.7, 2.4], [0.4, 0.8, 0.3]],
          ["w/o prior", "w/o depth loss", "w/o fine-tune", "w/o augmentation"],
          ["Indoor", "Outdoor", "Object"], s.body.center(9.0),
          fmt="-{:.1f}", highlight=(0, 1), col_title="PSNR drop (dB), illustrative")

s = deck.slide("Ours is the only method that is both fast and few-view")
s.table([["Method", "Views", "Fit time", "PSNR"],
         ["Per-scene NeRF", "100+", "6 h", "31.2"],
         ["Per-scene 3DGS", "100+", "40 min", "32.0"],
         ["Sparse-view 3DGS", "8", "25 min", "24.8"],
         ["Ours", "4", "20 s", "25.4"]], s.body.center(9.5), highlight_row=4)

s = deck.slide("Three numbers summarise the result")
s.stats([{"value": "4", "label": "input views needed", "sub": "down from 100+"},
         {"value": "20 s", "label": "to a usable scene", "sub": "on one RTX 4090", "highlight": True},
         {"value": "60 fps", "label": "novel-view rendering", "sub": "at 1080p"}])

deck.section("What it means for us")

s = deck.slide("We can test it on our tabletop scenes in three weeks")
s.timeline([{"when": "Week 1", "title": "Reproduce", "text": "Authors' weights, their data"},
            {"when": "Week 2", "title": "Our scenes", "text": "12 tabletop captures"},
            {"when": "Week 3", "title": "In the loop", "text": "Feed the grasp planner"},
            {"when": "Week 4", "title": "Decide", "text": "Keep or drop"}], current=0)

s = deck.slide("Running it takes one command")
left, right = s.body.cols("6:5")
s.code("$ python run.py --views 4 \\\n      --scene data/table_03\n\nloaded prior (412 MB)\npredicted 183k Gaussians in 0.4 s\nrefined 200 steps in 19.6 s\nPSNR 25.1  SSIM 0.87", left,
       title="terminal")
if image:
    s.image(image, right, fit="cover", caption="A picture fills its box with fit='cover'")
else:
    s.bullets(["**One script**, no per-scene config", "Weights download on first run",
               ("needs 12 GB of GPU memory", 1), "Output is a standard .ply"], right)

s = deck.slide("The authors state the limit plainly")
s.quote("The prior helps most where the views say least; with dense capture it only saves time.",
        by="paraphrase of the paper's discussion (illustrative)")

deck.closing("Few-view reconstruction is now fast enough to sit inside a robot loop",
             ["Next: reproduce on our tabletop scenes", "wyattsheu@gmail.com"], kicker="Takeaway")
deck.save(out)
