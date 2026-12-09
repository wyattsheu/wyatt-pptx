#!/usr/bin/env python3
"""The opt-in refinement pass: V1 is kept, the plan must be actionable, a
restyle is not reported as a redesign, V2 ships only when nothing it says was
lost, and a reference profile becomes an ordinary Theme."""
import contextlib
import copy
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import qa  # noqa: E402
import refine  # noqa: E402
import refine_core  # noqa: E402
import semantic  # noqa: E402
from wp import THEMES, Deck, Theme  # noqa: E402

DEMO = HERE.parent / "examples" / "refine_demo.py"
WIREFRAMES = [{"name": "A", "sketch": "evidence leads on the left, the words read down beside it"},
              {"name": "B", "sketch": "evidence full width, one strip of explanation under it"}]


def run_script(script, variant, out_dir, cwd):
    env = dict(os.environ, WP_OUT_DIR=str(out_dir), PYTHONPATH=str(HERE))
    got = subprocess.run([sys.executable, str(script), variant, "deck.pptx"], cwd=cwd, env=env,
                         capture_output=True, text=True)
    if got.returncode:
        raise AssertionError(got.stdout + got.stderr)


def cli(*argv):
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = refine_core.main(refine.Wyatt(), [str(a) for a in argv])
    return code, out.getvalue()


def redesign(entry, **more):
    entry.update(decision="REDESIGN", level="composition",
                 issue="equal boxes repeat the caption instead of explaining the evidence",
                 wireframes=copy.deepcopy(WIREFRAMES), chosen="A",
                 reading_path="evidence first, then the words beside it",
                 protected=["every number and its unit", "the figure", "the code"],
                 rationale="the evidence carries the claim; the boxes competed with it")
    entry.update(more)


class Kit(unittest.TestCase):
    def test_tokens_rebuild_the_exact_theme(self):
        for name in THEMES:
            with self.subTest(theme=name):
                T = Theme(name)
                self.assertEqual(Theme(T.tokens()).tokens(), T.tokens())
        T = Theme("paper", accent="0057b8", cjk="Noto Sans TC", width=0.88, body_size=22)
        back = Theme(json.loads(json.dumps(T.tokens())))
        self.assertEqual((back.accent, back.cjk, back.width, back.body_size, back.name),
                         ("0057B8", "Noto Sans TC", 0.88, 22, "paper"))
        self.assertEqual(back.palette, T.palette)
        with self.assertRaises(ValueError):
            Theme({"bg": "FFFFFF", "ink": "111111"})                  # not a whole theme

    def test_sidecar_carries_what_a_later_pass_needs(self):
        with tempfile.TemporaryDirectory(prefix="wp-side-") as td:
            deck = Deck("swiss", title="t", width=0.9)
            deck.cover("A title that is long enough", id="cover")
            s = deck.slide("A chart keeps its numbers on record", id="result")
            s.chart({"type": "column", "categories": ["a", "b"], "source": "test",
                     "series": [{"name": "x", "values": [1, 2]}]})
            s.notes("Said out loud.")
            deck.slide("A slide with no id gets one by position")
            with self.assertRaises(ValueError):
                deck.slide("A duplicate id is refused here", id="result")
            out = deck.save(Path(td) / "t.pptx")
            side = json.loads(out.with_suffix(".wp.json").read_text(encoding="utf-8"))
            self.assertEqual(side["schema"], 2)
            self.assertEqual([s["id"] for s in side["slides"][:3]], ["cover", "result", "s03"])
            self.assertEqual(side["slides"][1]["notes_text"], "Said out loud.")
            self.assertIs(side["slides"][1]["notes"], True)
            self.assertEqual(side["slides"][1]["content"][0]["spec"]["series"][0]["values"], [1, 2])
            self.assertEqual(side["theme_tokens"]["width"], 0.9)
            self.assertEqual(qa.effective_theme(side).width, 0.9)
            self.assertEqual(qa.effective_theme({"theme": "swiss"}).width, 1.0)   # old sidecar
            self.assertIsNone(qa.effective_theme({"theme": "custom"}))
            self.assertEqual(qa.check(out)[0], [])

    def test_custom_theme_reaches_qa(self):
        custom = dict(THEMES["forest"], name="mine", bg="101418", surface="1B2228", ink="F2F5F7",
                      muted="A9B4BD", line="3A454E", dark=True)
        with tempfile.TemporaryDirectory(prefix="wp-custom-") as td:
            deck = Deck(custom, title="t")
            s = deck.slide("A custom theme is checked against its own colours")
            s.bullets(["one point that is easy to read", "another point"])
            out = deck.save(Path(td) / "c.pptx")
            side = json.loads(out.with_suffix(".wp.json").read_text(encoding="utf-8"))
            theme = qa.effective_theme(side)
            self.assertEqual((theme.name, theme.bg, theme.dark), ("mine", "101418", True))
            self.assertEqual(qa.check(out)[:2], ([], []))

    def test_out_dir_redirects_a_build(self):
        with tempfile.TemporaryDirectory(prefix="wp-out-") as td:
            run_script(DEMO, "v1", td, HERE)
            self.assertTrue((Path(td) / "deck.pptx").exists())
            self.assertTrue((Path(td) / "deck.wp.json").exists())
            self.assertFalse((HERE / "deck.pptx").exists())


class Flow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="wp-refine-test-"))
        cls.src = cls.tmp / "src"
        cls.src.mkdir()
        cls.script = cls.src / "deck.py"
        shutil.copyfile(DEMO, cls.script)
        run_script(cls.script, "v1", cls.src, cls.src)
        cls.deck = cls.src / "deck.pptx"

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def start(self, name, mode="redesign"):
        work = self.tmp / name
        code, _ = cli("snapshot", self.deck, "--src", self.script, "--work", work, "--mode", mode)
        self.assertEqual(code, 0)
        return work

    def plan(self, work, edit):
        path = work / "review.json"
        review = json.loads(path.read_text(encoding="utf-8"))
        review["brief"] = {k: "x" for k in refine_core.BRIEF + ("assumptions",)}
        edit(review, {s["id"]: s for s in review["slides"]})
        path.write_text(json.dumps(review), encoding="utf-8")

    def all_three(self, work):
        self.plan(work, lambda r, s: ([redesign(s[k]) for k in ("method", "result", "code")],
                                       r.update(pilot=["method", "result", "code"])))

    def test_snapshot_and_plan(self):
        work = self.start("snap", "polish")
        run = json.loads((work / "run.json").read_text())
        self.assertEqual(set(run["v1"]), {"deck.pptx", "deck.wp.json", "deck.py", "manifest.json"})
        self.assertEqual(run["kit"]["version"], refine.wp.__version__)
        review = json.loads((work / "review.json").read_text())
        self.assertEqual([s["id"] for s in review["slides"]],
                         ["cover", "method", "result", "code", "grid", "closing"])
        self.assertEqual({s["decision"] for s in review["slides"]}, {"KEEP"})
        by_id = {s["id"]: s["observations"] for s in review["slides"]}
        self.assertIn("discs:3", by_id["method"])
        self.assertIn("big-numbers:3", by_id["result"])
        manifest = json.loads((work / "v1" / "manifest.json").read_text())
        self.assertEqual(manifest["slides"][2]["source"]["content"][0]["block"], "chart")
        self.assertEqual(manifest["theme"]["head"], "Cambria")
        with self.assertRaises(SystemExit):
            cli("snapshot", self.deck, "--src", self.script, "--work", work)
        with self.assertRaises(SystemExit) as no_src:
            cli("snapshot", self.deck, "--work", self.tmp / "nosrc")
        self.assertIn("--src deck.py", str(no_src.exception))
        self.assertEqual(cli("plan", work)[0], 0)
        self.plan(work, lambda r, s: redesign(s["method"]))
        code, out = cli("plan", work)
        self.assertEqual(code, 1)
        self.assertIn("polish mode only refines", out)

    def test_skin_only_pass_is_named_cosmetic(self):
        work = self.start("cosmetic")
        self.all_three(work)
        run_script(work / "v2" / "deck.py", "v2", work / "v2", self.src)
        code, out = cli("compare", work)
        fid = json.loads((work / "fidelity.json").read_text())
        self.assertEqual((code, fid["verdict"]), (0, "pass"), out)
        self.assertEqual(fid["cosmetic_only"], ["method", "result", "code"])
        self.assertEqual(fid["levels"], {"unchanged": 3, "surface": 3})
        self.assertIn("icon-removed", out)
        self.assertIn("not a redesign", out)

    def test_redesign_passes_and_ships_with_its_sidecar(self):
        work = self.start("redesign")
        self.all_three(work)
        run_script(work / "v2" / "deck.py", "v4", work / "v2", self.src)
        code, out = cli("compare", work)
        fid = json.loads((work / "fidelity.json").read_text())
        self.assertEqual((code, fid["verdict"], fid["blocking"]), (0, "pass", 0), out)
        self.assertEqual(fid["levels"], {"unchanged": 3, "composition": 3})
        self.assertEqual(fid["cosmetic_only"], [])
        final = self.tmp / "out" / "final.pptx"
        code, out = cli("accept", work, "-o", final)
        self.assertEqual(code, 0)
        self.assertEqual(semantic.sha256(final), semantic.sha256(work / "v2" / "deck.pptx"))
        self.assertTrue(final.with_suffix(".wp.json").exists())
        self.assertIn("style is your assumption", out)
        self.assertEqual(semantic.sha256(work / "v1" / "deck.pptx"), semantic.sha256(self.deck))

    def test_wrong_redesign_fails_closed(self):
        work = self.start("bad")
        self.all_three(work)
        run_script(work / "v2" / "deck.py", "bad", work / "v2", self.src)
        code, out = cli("compare", work)
        fid = json.loads((work / "fidelity.json").read_text())
        self.assertEqual((code, fid["verdict"]), (1, "fail"))
        kinds = {s["id"]: {f["kind"] for f in s["findings"] if f["severity"] == "block"}
                 for s in fid["slides"]}
        self.assertLessEqual({"title-changed", "value-lost", "value-added", "text-added"},
                             kinds["result"])
        self.assertEqual(kinds["code"], {"code-changed"})
        self.assertEqual(kinds["grid"], set())
        final = self.tmp / "bad-final.pptx"
        self.assertEqual(cli("accept", work, "-o", final)[0], 1)
        self.assertEqual(semantic.sha256(final), semantic.sha256(self.deck))

    def test_kit_is_pinned_between_passes(self):
        work = self.start("pin", "polish")
        run_script(work / "v2" / "deck.py", "v1", work / "v2", self.src)
        self.assertEqual(cli("compare", work)[0], 0)
        run = json.loads((work / "run.json").read_text())
        run["kit"]["version"] = "0.0.1"
        (work / "run.json").write_text(json.dumps(run))
        code, out = cli("compare", work)
        self.assertEqual(code, 1)
        self.assertIn("kit-changed", out)


class Others(unittest.TestCase):
    def test_script_assets_are_found_and_hashed(self):
        with tempfile.TemporaryDirectory(prefix="wp-assets-") as td:
            td = Path(td)
            (td / "figs").mkdir()
            (td / "figs" / "a.png").write_bytes(b"png")
            (td / "data.csv").write_text("x\n1\n")
            script = td / "deck.py"
            script.write_text('s.image("figs/a.png")\nrows = open("data.csv")\n'
                              'missing = "figs/none.png"\nword = "not a file"\n')
            names = sorted(p.name for p in refine.script_assets([script]))
            self.assertEqual(names, ["a.png", "data.csv"])

    def test_profile_becomes_an_ordinary_theme(self):
        with tempfile.TemporaryDirectory(prefix="wp-profile-") as td:
            td = Path(td)
            run_script(DEMO, "v4", td, HERE)
            code, _ = cli("profile", td / "deck.pptx", "-o", td / "my.profile.json")
            self.assertEqual(code, 0)
            prof = json.loads((td / "my.profile.json").read_text())
            self.assertEqual(prof["schema"], "design-profile/1")
            self.assertEqual(prof["sources"][0]["name"], "deck.pptx")
            self.assertEqual(prof["theme"]["bg"], "FCFBF8")
            self.assertEqual(prof["theme"]["head"], "Cambria")
            self.assertEqual(prof["measured"]["east_asian_fonts"], ["Microsoft JhengHei"])
            self.assertNotIn("Matching happens", json.dumps(prof))      # statistics, not content
            T = Theme.from_profile(td / "my.profile.json", accent="0057B8")
            self.assertEqual((T.name, T.accent, T.bg), ("reference", "0057B8", "FCFBF8"))
            deck = Deck(T, title="from a profile")
            s = deck.slide("A profile theme builds like any other theme")
            s.cards([{"title": "A", "text": "one"}, {"title": "B", "text": "two", "highlight": True}])
            out = deck.save(td / "p.pptx")
            self.assertEqual(qa.check(out)[:2], ([], []))
            with self.assertRaises(ValueError):
                Theme.from_profile({"measured": {}})

    def test_any_pptx_can_be_diagnosed(self):
        with tempfile.TemporaryDirectory(prefix="wp-foreign-") as td:
            td = Path(td)

            def build(name, x):
                prs = Presentation()
                slide = prs.slides.add_slide(prs.slide_layouts[5])
                slide.shapes.title.text = "A deck made without the kit"
                box = slide.shapes.add_textbox(Inches(x), Inches(2), Inches(4), Inches(1))
                box.text_frame.text = "Accuracy reached 91.2% on the held-out split"
                prs.save(td / name)
                return td / name
            a, b = build("a.pptx", 0.5), build("b.pptx", 5.0)
            m = refine.Wyatt().read(a)
            self.assertEqual(m["slides"][0]["title"], "A deck made without the kit")
            self.assertIn("unverified", m["slides"][0]["source"])
            got = semantic.compare(m, refine.Wyatt().read(b))
            self.assertEqual((got["verdict"], got["levels"]), ("pass", {"composition": 1}))
            code, out = cli("inventory", a)
            self.assertEqual(code, 0)
            self.assertIn("text-only", out)

    def test_refinement_stays_opt_in(self):
        skill = (HERE.parent / "SKILL.md").read_text(encoding="utf-8")
        self.assertIn("references/refine.md", skill)
        workflow = skill.split("## Workflow")[1].split("## A build script")[0]
        self.assertNotIn("refine.py", workflow)          # the normal build is unchanged
        self.assertTrue((HERE.parent / "references" / "refine.md").exists())


if __name__ == "__main__":
    unittest.main()
