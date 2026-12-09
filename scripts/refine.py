#!/usr/bin/env python3
"""Opt-in refinement of a finished deck: keep V1, review, gate V2 on content.

Run it only when the user asks for a second design pass ("less generic",
"redesign this", "it still looks AI-made"). The normal build is untouched.

    refine.py snapshot talk.pptx --src deck.py [--mode polish|redesign]
        freezes V1 (deck, sidecar, build script, asset hashes, kit version)
        in talk-refine/v1 and writes review.json with every slide as KEEP
    refine.py plan <work>        is review.json a plan one can act on?
    WP_OUT_DIR=<work>/v2 python <work>/v2/deck.py      rebuild the patched copy
    refine.py compare <work>     V1 against V2: content first
    refine.py pairs <work>       V1 | V2 renders of the slides that changed
    refine.py accept <work> -o final.pptx    V2 if it passed, V1 if not

    refine.py inventory deck.pptx [more.pptx]   counts and observations
    refine.py diagnose a.pptx b.pptx            any two decks, no plan
    refine.py profile ref1.pptx ref2.pptx -o my.profile.json
        measures reference decks and suggests a Theme: Theme.from_profile(...)

Works on any .pptx; decks built with the wp kit also carry stable slide ids
and block inputs in their sidecar. Workflow and review.json fields:
references/refine.md.
"""
from __future__ import annotations

import ast
import colorsys
import json
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import refine_core  # noqa: E402
import semantic  # noqa: E402
import wp  # noqa: E402
from wp.theme import Theme, contrast, mix, _lum  # noqa: E402

CANVAS = (0.75, 1.3, 11.833, 5.42)          # under the title, above the footer
CHROME = ("wp:footer", "wp:page", "wp:kicker", "wp:frame", "wp:cover:mark", "wp:cover:rule",
          "wp:cover:kicker", "wp:closing:mark", "wp:closing:kicker", "wp:section:number")
ASSET_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".webp",
             ".mp4", ".mov", ".csv", ".json", ".tsv", ".pdf", ".npy", ".npz", ".txt"}
FACE_WIDTH = {"calibri": 0.93, "cambria": 0.93, "georgia": 0.95, "times new roman": 0.9,
              "segoe ui": 0.97, "helvetica": 1.0, "arial": 1.0, "trebuchet ms": 1.0}


def _role(shp, box, ctx):
    name = shp.name or ""
    if name == "wp:title":
        return "title"
    if name.startswith(CHROME):
        return "chrome"
    return semantic.default_role(shp, box, ctx)


def _sidecar(deck: Path) -> dict:
    path = deck.with_suffix(".wp.json")
    try:
        return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    except ValueError:
        return {}


def script_assets(sources: list[Path]) -> list[Path]:
    """Files a build script names in a string literal: figures, data, video."""
    found = []
    for src in sources:
        if src.suffix != ".py":
            continue
        try:
            tree = ast.parse(src.read_text(encoding="utf-8"))
        except (SyntaxError, UnicodeDecodeError):
            continue
        for node in ast.walk(tree):
            if not (isinstance(node, ast.Constant) and isinstance(node.value, str)):
                continue
            text = node.value
            if not 3 < len(text) < 400 or "\n" in text or Path(text).suffix.lower() not in ASSET_EXT:
                continue
            for cand in (Path(text), src.resolve().parent / text):
                if cand.is_file():
                    if cand.resolve() not in [f.resolve() for f in found]:
                        found.append(cand)
                    break
    return found


def suggest_theme(measured: dict) -> dict:
    """A Theme dict from what reference decks measurably do. A starting point
    the user confirms, not a verdict on their taste."""
    def sat(c):
        return colorsys.rgb_to_hsv(*(int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)))[1]

    def hue(c):
        return colorsys.rgb_to_hsv(*(int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)))[0]

    def ok(c):
        return isinstance(c, str) and len(c) == 6 and all(ch in "0123456789ABCDEF" for ch in c)
    bg = next((c for c in measured.get("backgrounds") or [] if ok(c)), "FFFFFF")
    dark = _lum(bg) < 0.2
    texts = [c for c in measured.get("text_colors") or [] if ok(c)]
    fills = [c for c in measured.get("fills") or [] if ok(c)]
    ink = next((c for c in texts if contrast(c, bg) >= 7), "F2F5FA" if dark else "111111")
    vivid = [c for c in texts + fills if sat(c) >= 0.4 and contrast(c, bg) >= 1.6]
    accent = vivid[0] if vivid else ("4CC9F0" if dark else "1F5FA8")
    accent2 = next((c for c in vivid if abs(hue(c) - hue(accent)) > 0.08), ink)
    muted = next((c for c in texts if c != ink and sat(c) < 0.3
                  and 4.5 <= contrast(c, bg) < contrast(ink, bg)), mix(ink, bg, 0.35))
    fonts = measured.get("fonts") or ["Arial"]
    head = (measured.get("title_fonts") or fonts)[0]
    body = fonts[0]
    theme = {
        "name": "reference",
        "about": "Measured from reference decks; confirm with the user before locking it.",
        "bg": bg, "surface": mix(bg, ink, 0.06), "ink": ink, "muted": muted,
        "line": mix(bg, ink, 0.18), "accent": accent, "accent2": accent2,
        "head": head, "body": body, "width": FACE_WIDTH.get(body.lower(), 1.0),
        "head_width": FACE_WIDTH.get(head.lower(), 1.0),
        "title_size": int(min(40, max(28, round(measured.get("title_pt") or 34)))),
        "body_size": int(min(24, max(18, round(measured.get("body_pt") or 20)))),
        "motif": "none",
        "radius": 0.0 if (measured.get("rounded_per_slide") or 0) < 0.5 else 0.08,
        "dark": dark,
    }
    if measured.get("east_asian_fonts"):
        theme["cjk"] = measured["east_asian_fonts"][0]
    Theme(dict(theme))                       # raises if the measured ink cannot be read
    return theme


class Wyatt(refine_core.Adapter):
    name = "wyatt-pptx"

    def version(self) -> dict:
        return {"version": wp.__version__, "commit": None}

    def collect(self, args) -> dict:
        sources = [Path(p) for p in args.src]
        if not sources:
            raise SystemExit("pass the build script: --src deck.py (repeat --src for data "
                             "or helper files it needs). A refinement patches a copy of the "
                             "source, never the .pptx")
        return {"deck": Path(args.deck), "sources": sources,
                "assets": script_assets(sources), "primary": sources[0].name}

    def read(self, deck, src_dir=None, primary=None) -> dict:
        deck = Path(deck)
        side = _sidecar(deck)
        ids = [s.get("id") for s in side.get("slides", [])]
        manifest = semantic.extract(deck, role=_role, canvas=CANVAS,
                                    ids=ids if ids and all(ids) else None)
        meta = {s.get("n"): s for s in side.get("slides", [])}
        if len(meta) == len(manifest["slides"]):
            for slide in manifest["slides"]:
                info = meta.get(slide["n"], {})
                slide["source"] = {"kind": info.get("kind"), "blocks": info.get("blocks", []),
                                   "content": info.get("content", [])}
        for slide in manifest["slides"]:
            loose = sum(1 for t in slide["texts"] if not t["name"].startswith("wp:"))
            if loose:
                slide.setdefault("source", {})["unverified"] = (
                    f"{loose} text shape(s) drawn with primitives: no block input on "
                    "record, compared from the built .pptx only")
        manifest["theme"] = side.get("theme_tokens") or side.get("tokens")
        return manifest

    def qa(self, deck, src_dir, primary=None):
        import qa
        try:
            errors, warns, _, _ = qa.check(Path(deck))
        except Exception:
            return None
        return errors, warns

    def render(self, deck, out, pages) -> dict:
        out.mkdir(parents=True, exist_ok=True)
        got = subprocess.run([sys.executable, str(HERE / "render.py"), str(deck), "--out",
                              str(out), "--dpi", "110", "--pages", ",".join(map(str, pages))],
                             capture_output=True, text=True)
        if got.returncode:
            raise SystemExit(got.stdout + got.stderr)
        return {n: out / f"page-{n:02d}.png" for n in pages if (out / f"page-{n:02d}.png").exists()}

    def companions(self, deck) -> list[Path]:
        side = Path(deck).with_suffix(".wp.json")
        return [side] if side.exists() else []

    def enrich_profile(self, prof, manifests) -> dict:
        try:
            prof["theme"] = suggest_theme(prof["measured"])
        except ValueError as e:
            prof["theme"] = None
            prof["theme_note"] = f"no theme suggested: {e}"
        return prof

    def build_hint(self, work, run) -> str:
        v2 = work / "v2"
        return ("then rebuild from the folder V1 was built in, so relative assets resolve:\n"
                f"  WP_OUT_DIR={v2} python3 {v2 / (run['primary'] or 'deck.py')}")


if __name__ == "__main__":
    sys.exit(refine_core.main(Wyatt(), doc=__doc__))
