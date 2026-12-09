#!/usr/bin/env python3
"""The opt-in refinement pass: keep V1, plan the review, gate V2 on content.

A second look at a finished deck is useful and dangerous. Useful, because a
slide that passed every check can still be three equal boxes that explain
nothing. Dangerous, because the pass that fixes the layout is the same pass
that quietly drops a baseline number or rewrites a note. So the pass runs in
a work folder with three things on record:

    v1/            the deck and its sources as first built; never written again
    review.json    one decision per slide: KEEP, REFINE or REDESIGN, with the
                   reason, and for a redesign the wireframes that were weighed
    fidelity.json  V1 against V2: what was lost, changed or added

V2 is delivered only when the comparison passes. Otherwise V1 is.

This file is the workflow; `semantic.py` reads the decks; the adapter in
`refine.py` knows this kit's sources, frame, QA and renderer.
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import shutil
import sys
from pathlib import Path

import semantic

RUN_SCHEMA = "refine-run/1"
REVIEW_SCHEMA = "refine-review/1"
DECISIONS = ("KEEP", "REFINE", "REDESIGN")
LEVELS = ("styling", "composition", "art-direction")
MODES = ("polish", "redesign")
BRIEF = ("audience", "density", "evidence", "rhythm", "accents")


class Adapter:
    """What the workflow needs to know about one kit. Override per repo."""
    name = "deck"
    frame_note = ""

    def version(self) -> dict:
        return {"version": None, "commit": None}

    def snapshot_args(self, ap) -> None:
        ap.add_argument("deck")
        ap.add_argument("--src", action="append", default=[],
                        help="a source file needed to rebuild the deck (repeatable)")

    def collect(self, args) -> dict:
        """{"deck": Path, "sources": [Path], "assets": [Path], "primary": name}"""
        sources = [Path(p) for p in args.src]
        return {"deck": Path(args.deck), "sources": sources, "assets": [],
                "primary": sources[0].name if sources else None}

    def read(self, deck: Path, src_dir: Path | None = None, primary=None) -> dict:
        return semantic.extract(deck)

    def qa(self, deck: Path, src_dir: Path | None, primary=None):
        """(errors, warnings) from this kit's own checker, or None."""
        return None

    def render(self, deck: Path, out: Path, pages: list[int]) -> dict:
        """{slide number: png path}"""
        raise SystemExit("this kit has no renderer wired in")

    def companions(self, deck: Path) -> list[Path]:
        """Files that travel with a delivered deck (a sidecar, say)."""
        return []

    def enrich_profile(self, prof: dict, manifests: list[dict]) -> dict:
        return prof

    def build_hint(self, work: Path, run: dict) -> str:
        return f"rebuild the patched sources in {work / 'v2'} into {work / 'v2' / run['deck']}"


# ---------------------------------------------------------------- files

def _now() -> str:
    return _dt.datetime.now().isoformat(timespec="seconds")


def _load(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise SystemExit(f"{path} is missing")
    except json.JSONDecodeError as e:
        raise SystemExit(f"{path} is not valid JSON: {e}")


def _dump(path: Path, data: dict) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")


def _work(arg: str) -> tuple[Path, dict]:
    work = Path(arg)
    run = _load(work / "run.json")
    if run.get("schema") != RUN_SCHEMA:
        raise SystemExit(f"{work} is not a refinement work folder")
    return work, run


# ---------------------------------------------------------------- snapshot

def snapshot(adapter: Adapter, args) -> int:
    got = adapter.collect(args)
    deck = got["deck"].resolve()
    if not deck.exists():
        raise SystemExit(f"{deck} does not exist; build V1 first, at full quality, "
                         "exactly as you would without a refinement pass")
    work = Path(args.work) if args.work else deck.with_name(deck.stem + "-refine")
    v1, v2 = work / "v1", work / "v2"
    if v1.exists():
        raise SystemExit(f"{v1} already holds a V1 and is never overwritten. "
                         "Pass --work for a new run, or delete the folder yourself.")
    names = [p.name for p in got["sources"]]
    if len(set(names)) != len(names):
        raise SystemExit("two sources share a file name; refinement copies them flat")
    for p in got["sources"]:
        if not p.exists():
            raise SystemExit(f"source {p} does not exist")
    v1.mkdir(parents=True)
    v2.mkdir(exist_ok=True)
    shutil.copy2(deck, v1 / deck.name)
    for comp in adapter.companions(deck):
        shutil.copy2(comp, v1 / comp.name)
    for p in got["sources"]:
        shutil.copy2(p, v1 / p.name)
        shutil.copy2(p, v2 / p.name)
    manifest = adapter.read(v1 / deck.name, v1, got["primary"])
    _dump(v1 / "manifest.json", manifest)
    run = {
        "schema": RUN_SCHEMA, "tool": adapter.name, "kit": adapter.version(),
        "created": _now(), "deck": deck.name, "origin": str(deck),
        "cwd": str(Path.cwd()), "primary": got["primary"], "extra": got.get("extra", {}),
        "v1": {p.name: semantic.sha256(p) for p in sorted(v1.iterdir())},
        "assets": {str(p.resolve()): semantic.sha256(p) for p in got["assets"] if p.exists()},
    }
    for p in v1.iterdir():
        p.chmod(0o444)
    _dump(work / "run.json", run)
    notes = semantic.observe(manifest)
    review = {
        "schema": REVIEW_SCHEMA, "mode": args.mode, "references": [],
        "brief": {k: "" for k in BRIEF + ("assumptions",)},
        "pilot": [],
        "slides": [{"id": s["id"], "n": s["n"], "title": s["title"],
                    "observations": notes.get(s["id"], []), "decision": "KEEP"}
                   for s in manifest["slides"]],
        "deck": {"approved": []},
    }
    _dump(work / "review.json", review)
    print(f"V1 kept in {v1} ({len(manifest['slides'])} slides, "
          f"{len(got['sources'])} source file(s), {len(run['assets'])} asset hash(es))")
    print(f"review plan: {work / 'review.json'} (mode: {args.mode}; every slide starts as KEEP)")
    print(f"patch the copies in {v2}, never the originals; {adapter.build_hint(work, run)}")
    return 0


# ---------------------------------------------------------------- plan

def check_plan(review: dict, manifest: dict) -> tuple[list[str], list[str]]:
    """Is the review plan complete enough to act on? (errors, notes)"""
    errors, notes = [], []
    mode = review.get("mode")
    if mode not in MODES:
        errors.append(f"mode must be one of {', '.join(MODES)}")
    known = {s["id"]: s for s in manifest["slides"]}
    seen = set()
    redesigns = []
    for entry in review.get("slides", []):
        sid = entry.get("id")
        where = f"{sid}"
        if sid not in known:
            errors.append(f"{where}: no such slide in V1")
            continue
        seen.add(sid)
        decision = str(entry.get("decision", "")).upper()
        if decision not in DECISIONS:
            errors.append(f"{where}: decision must be KEEP, REFINE or REDESIGN")
            continue
        if known[sid]["frame"] and decision != "KEEP":
            errors.append(f"{where}: the template owns this slide; it stays KEEP")
            continue
        if decision == "KEEP":
            continue
        if not str(entry.get("issue", "")).strip():
            errors.append(f"{where}: {decision} needs `issue`: what a viewer can see is wrong, "
                          "in words that name the thing on the slide")
        level = entry.get("level")
        if level not in LEVELS:
            errors.append(f"{where}: `level` must be styling, composition or art-direction")
        if decision == "REFINE":
            if level in ("composition", "art-direction"):
                errors.append(f"{where}: a {level} problem is not solved by REFINE; new fills "
                              "on the same layout leave it standing. Plan a REDESIGN or "
                              "restate the issue as styling")
            continue
        redesigns.append(sid)
        if mode == "polish":
            errors.append(f"{where}: polish mode only refines; set mode to \"redesign\" "
                          "before redesigning a slide")
        if level == "styling":
            errors.append(f"{where}: a styling issue is a REFINE, not a REDESIGN")
        frames = entry.get("wireframes") or []
        sketches = [semantic.norm(w.get("sketch", "")).lower() for w in frames
                    if isinstance(w, dict)]
        if len([s for s in set(sketches) if s]) < 2:
            errors.append(f"{where}: REDESIGN needs two different `wireframes` "
                          "(name + sketch of where the evidence and the words go); "
                          "two palettes are one wireframe")
        elif entry.get("chosen") not in [w.get("name") for w in frames if isinstance(w, dict)]:
            errors.append(f"{where}: `chosen` must name one of the wireframes")
        for key, what in (("reading_path", "the order the eye should travel"),
                          ("rationale", "why the chosen wireframe explains this content better")):
            if not str(entry.get(key, "")).strip():
                errors.append(f"{where}: REDESIGN needs `{key}`: {what}")
        if not isinstance(entry.get("protected"), list) or not entry["protected"]:
            errors.append(f"{where}: REDESIGN needs `protected`: the claims, values, figures "
                          "and labels that must survive")
    for sid in known:
        if sid not in seen:
            errors.append(f"{sid}: no decision recorded; unlisted slides are not KEEP by default")
    if mode == "redesign":
        brief = review.get("brief") or {}
        missing = [k for k in BRIEF if not str(brief.get(k, "")).strip()]
        if missing:
            errors.append("redesign mode needs a deck-level `brief`: " + ", ".join(missing))
        if not review.get("references"):
            if not str(brief.get("assumptions", "")).strip():
                errors.append("no `references`: write `brief.assumptions` (the design language "
                              "you are assuming and why)")
            notes.append("no reference decks: the user's own style is assumed, not verified; "
                         "say so when you deliver")
        pilot = review.get("pilot") or []
        need = min(3, len(redesigns))
        bad = [p for p in pilot if p not in redesigns]
        if bad:
            errors.append(f"pilot slides {bad} are not planned as REDESIGN")
        if len(pilot) < need or len(pilot) > 4:
            errors.append(f"`pilot` lists {len(pilot)} slide(s); settle the direction on "
                          f"{need}-4 representative REDESIGN slides (method, result, dense "
                          "technical) before touching the rest")
        if not redesigns:
            notes.append("redesign mode with no REDESIGN slide: this is a polish pass")
    decisions = [str(e.get("decision", "")).upper() for e in review.get("slides", [])]
    notes.append("plan: " + ", ".join(f"{decisions.count(d)} {d}" for d in DECISIONS))
    return errors, notes


def plan(adapter: Adapter, args) -> int:
    work, _ = _work(args.work)
    errors, notes = check_plan(_load(work / "review.json"), _load(work / "v1" / "manifest.json"))
    for e in errors:
        print(f"ERROR {e}")
    for n in notes:
        print(f"NOTE  {n}")
    print("\nplan is ready" if not errors else f"\n{len(errors)} problem(s) in review.json")
    return 1 if errors else 0


# ---------------------------------------------------------------- compare

def _guard(adapter: Adapter, work: Path, run: dict) -> list[dict]:
    out = []

    def block(kind, detail):
        out.append({"kind": kind, "severity": semantic.BLOCK, "detail": detail})

    for name, digest in run["v1"].items():
        path = work / "v1" / name
        if not path.exists() or semantic.sha256(path) != digest:
            block("v1-modified", f"v1/{name} is not the file that was snapshotted")
    now = adapter.version()
    if now != run["kit"]:
        block("kit-changed", f"{adapter.name} was {run['kit']} at the snapshot and is {now} "
                             "now; the two passes must be built by the same kit")
    for path, digest in run["assets"].items():
        p = Path(path)
        if not p.exists():
            block("asset-changed", f"{path} no longer exists")
        elif semantic.sha256(p) != digest:
            block("asset-changed", f"{path} changed since V1 was built")
    return out


def _qa_delta(adapter: Adapter, work: Path, run: dict, v2: Path) -> list[dict]:
    import re
    before = adapter.qa(work / "v1" / run["deck"], work / "v1", run["primary"])
    after = adapter.qa(v2, v2.parent, run["primary"])
    if before is None or after is None:
        return [{"kind": "qa-unavailable", "severity": semantic.NOTE,
                 "detail": "the kit's own checker did not run on both versions"}]

    def key(msg):
        return re.sub(r"\d+(\.\d+)?", "#", msg)
    out = []
    for level, kind in ((0, "qa-error"), (1, "qa-warn")):
        old = {key(m) for m in before[level]}
        for msg in after[level]:
            if key(msg) not in old:
                out.append({"kind": kind, "severity": semantic.BLOCK,
                            "detail": f"new in V2: {msg}"})
    return out


def compare(adapter: Adapter, args) -> int:
    work, run = _work(args.work)
    review = _load(work / "review.json")
    v1 = work / "v1" / run["deck"]
    v2 = Path(args.v2) if args.v2 else work / "v2" / run["deck"]
    if not v2.exists():
        raise SystemExit(f"{v2} does not exist; {adapter.build_hint(work, run)}")
    m1 = adapter.read(v1, work / "v1", run["primary"])
    errors, notes = check_plan(review, m1)
    if errors:
        for e in errors:
            print(f"ERROR {e}")
        print("\nreview.json is not a usable plan; fix it before comparing")
        return 2
    m2 = adapter.read(v2, v2.parent, run["primary"])
    result = semantic.compare(m1, m2, review,
                              deck_findings=_guard(adapter, work, run) +
                              _qa_delta(adapter, work, run, v2))
    result.update({"compared": _now(), "mode": review.get("mode"),
                   "v2_path": str(v2), "references": review.get("references") or []})
    _dump(work / "fidelity.json", result)
    print(semantic.table([m1, m2]))
    print()
    print(semantic.report(result))
    for n in notes:
        print(f"NOTE  {n}")
    if result["verdict"] == "pass":
        print(f"\nV2 may be delivered: refine.py accept {work} -o <final.pptx>")
        return 0
    print("\nV2 is not deliverable. Restore what was lost, or record the user's approval in "
          "review.json (`approved`: kind, match, why). Until then deliver V1:")
    print(f"  {v1}")
    return 1


# ---------------------------------------------------------------- the rest

def diagnose(adapter: Adapter, args) -> int:
    a, b = adapter.read(Path(args.a)), adapter.read(Path(args.b))
    result = semantic.compare(a, b)
    print(semantic.table([a, b]))
    print()
    print(semantic.report(result))
    print("\nNo review plan was applied: every content difference is listed as blocking. "
          "Composition levels are diagnostics, not a score.")
    if args.json:
        _dump(Path(args.json), result)
    return 0


def inventory(adapter: Adapter, args) -> int:
    manifests = [adapter.read(Path(d)) for d in args.decks]
    print(semantic.table(manifests))
    for m in manifests:
        notes = semantic.observe(m)
        print(f"\n{m['deck']}")
        for s in m["slides"]:
            print(f"  {s['n']:2} [{s['id']}] {semantic._clip(s['title'], 50):50}  "
                  f"{' '.join(notes.get(s['id'], []))}")
    if args.json:
        _dump(Path(args.json), manifests[0] if len(manifests) == 1 else {"decks": manifests})
    return 0


def pairs(adapter: Adapter, args) -> int:
    from PIL import Image, ImageDraw
    work, run = _work(args.work)
    v1 = work / "v1" / run["deck"]
    fid = _load(work / "fidelity.json") if (work / "fidelity.json").exists() else None
    v2 = Path(fid["v2_path"]) if fid else work / "v2" / run["deck"]
    if not v2.exists():
        raise SystemExit(f"{v2} does not exist")
    if args.pages:
        pages = sorted({int(p) for p in args.pages.split(",")})
    elif fid and not args.all:
        pages = [s["n"] for s in fid["slides"] if s["composition"]["level"] != "unchanged"]
    else:
        pages = [s["n"] for s in _load(work / "v1" / "manifest.json")["slides"]]
    if not pages:
        print("no slide changed; nothing to render")
        return 0
    out = work / "render"
    left = adapter.render(v1, out / "v1", pages)
    right = adapter.render(v2, out / "v2", pages)
    (out / "pairs").mkdir(parents=True, exist_ok=True)
    made = []
    for n in pages:
        if n not in left or n not in right:
            continue
        a, b = Image.open(left[n]).convert("RGB"), Image.open(right[n]).convert("RGB")
        b = b.resize((round(b.width * a.height / b.height), a.height))
        gap, bar = 16, 28
        sheet = Image.new("RGB", (a.width + b.width + gap, a.height + bar), "white")
        sheet.paste(a, (0, bar))
        sheet.paste(b, (a.width + gap, bar))
        pen = ImageDraw.Draw(sheet)
        pen.text((8, 7), f"slide {n}  V1", fill="black")
        pen.text((a.width + gap + 8, 7), f"slide {n}  V2", fill="black")
        path = out / "pairs" / f"pair-{n:02d}.png"
        sheet.save(path)
        made.append(path)
    print(f"{len(made)} side-by-side page(s) -> {out / 'pairs'}")
    for p in made:
        print(f"  {p}")
    print("Judge each pair at this size: where the eye lands, whether the evidence reads, "
          "and whether V2 is better or only different. KEEP V1's slide when it is not.")
    return 0


def accept(adapter: Adapter, args) -> int:
    work, run = _work(args.work)
    out = Path(args.output).resolve()
    if work.resolve() in out.parents:
        raise SystemExit("write the delivered deck outside the work folder")
    v1 = work / "v1" / run["deck"]
    fid = _load(work / "fidelity.json") if (work / "fidelity.json").exists() else None
    v2 = Path(fid["v2_path"]) if fid else None
    ok = bool(fid and fid["verdict"] == "pass" and v2.exists()
              and semantic.sha256(v2) == fid["v2"] and semantic.sha256(v1) == fid["v1"])
    src = v2 if ok else v1
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, out)
    for comp in adapter.companions(src):
        shutil.copyfile(comp, out.with_name(out.stem + "".join(comp.suffixes[-2:]))
                        if comp.name.endswith(".wp.json") else out.with_name(comp.name))
    if ok:
        print(f"delivered V2 -> {out}")
        if fid["cosmetic_only"]:
            print("report these as restyled, not redesigned: " + ", ".join(fid["cosmetic_only"]))
        if not fid["references"] and fid.get("mode") == "redesign":
            print("no reference decks were used: say that the style is your assumption")
        print("say what was checked (content fidelity, kit QA, LibreOffice render) and what "
              "was not (PowerPoint playback and fonts, the user's own preference)")
        return 0
    why = "no comparison on record" if not fid else \
        "the comparison failed" if fid["verdict"] != "pass" else \
        "V1 or V2 changed after the comparison; run compare again"
    print(f"delivered V1 -> {out} ({why})")
    return 1


def profile(adapter: Adapter, args) -> int:
    manifests = [adapter.read(Path(d)) for d in args.decks]
    prof = adapter.enrich_profile(semantic.profile(manifests), manifests)
    prof["created"] = _now()
    if args.output:
        _dump(Path(args.output), prof)
        print(f"profile of {len(manifests)} deck(s) -> {args.output}")
    else:
        print(json.dumps(prof, ensure_ascii=False, indent=1))
    print("These are measurements. Add what numbers cannot hold under `composition` and "
          "`exceptions` after looking at the rendered references.", file=sys.stderr)
    return 0


def main(adapter: Adapter, argv=None, doc=None) -> int:
    ap = argparse.ArgumentParser(description=doc or __doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("snapshot", help="freeze V1 and start a review plan")
    adapter.snapshot_args(p)
    p.add_argument("--work", help="work folder (default: <deck>-refine beside the deck)")
    p.add_argument("--mode", choices=MODES, default="polish",
                   help="polish: local styling only; redesign: art direction and composition")
    p.set_defaults(fn=snapshot)
    p = sub.add_parser("plan", help="check review.json before acting on it")
    p.add_argument("work")
    p.set_defaults(fn=plan)
    p = sub.add_parser("compare", help="gate V2 on content fidelity against V1")
    p.add_argument("work")
    p.add_argument("--v2", help="the rebuilt deck (default: <work>/v2/<deck name>)")
    p.set_defaults(fn=compare)
    p = sub.add_parser("pairs", help="render V1 and V2 side by side for the changed slides")
    p.add_argument("work")
    p.add_argument("--pages", help="e.g. 3,7")
    p.add_argument("--all", action="store_true")
    p.set_defaults(fn=pairs)
    p = sub.add_parser("accept", help="copy V2 out if it passed, V1 if it did not")
    p.add_argument("work")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=accept)
    p = sub.add_parser("diagnose", help="compare any two decks without a plan")
    p.add_argument("a")
    p.add_argument("b")
    p.add_argument("--json")
    p.set_defaults(fn=diagnose)
    p = sub.add_parser("inventory", help="object counts and per-slide observations")
    p.add_argument("decks", nargs="+")
    p.add_argument("--json")
    p.set_defaults(fn=inventory)
    p = sub.add_parser("profile", help="measure reference decks into a design profile")
    p.add_argument("decks", nargs="+")
    p.add_argument("-o", "--output")
    p.set_defaults(fn=profile)
    args = ap.parse_args(argv)
    return args.fn(adapter, args)
