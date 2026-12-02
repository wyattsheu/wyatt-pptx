#!/usr/bin/env python3
"""One sample slide per theme, in one file, so a person can point at the look
they want instead of answering questions about it.

    python scripts/preview_themes.py              # themes.pptx + rendered sheet
    python scripts/preview_themes.py --no-render  # just the .pptx

Show the sheet (themes-render/sheet.png) and ask which one; then lock it.
"""
from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from pptx import Presentation  # noqa: E402

from wp import THEMES, Deck  # noqa: E402


def sample(deck: Deck, name: str) -> None:
    s = deck.slide("A title states the claim, not the topic", kicker=f"theme: {name}")
    s.callout(THEMES[name]["about"], label=name)
    left, right = s.body.cols("7:4")
    s.chart({"type": "column", "categories": ["A", "B", "C", "Ours"],
             "series": [{"name": "Score", "values": [41, 48, 52, 67]}],
             "highlight_points": [3], "source": "Sample values"}, left)
    s.stats([{"value": "+15", "label": "points over the best baseline",
              "sub": "sample number", "highlight": True}], right)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", default="themes.pptx")
    ap.add_argument("--no-render", action="store_true")
    a = ap.parse_args()
    prs = Presentation()
    last = None
    for name in THEMES:
        last = Deck(name, _prs=prs)
        sample(last, name)
    out = Path(a.out)
    prs.save(str(out))
    print(f"saved {out} ({len(THEMES)} themes: {', '.join(THEMES)})")
    if not a.no_render:
        subprocess.run([sys.executable, str(HERE / "render.py"), str(out), "--cols", "4"], check=False)


if __name__ == "__main__":
    main()
