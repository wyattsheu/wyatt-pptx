#!/usr/bin/env python3
"""wyatt-pptx: themes, layout boxes, blocks that refuse to overflow, native
charts, and the QA script finding what it should."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pptx.oxml.ns import qn

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import qa  # noqa: E402
from wp import THEMES, Box, Deck, Theme, measure  # noqa: E402
from wp import charts  # noqa: E402
from wp.theme import contrast  # noqa: E402

DEMO = HERE.parent / "examples" / "demo_deck.py"


class Tokens(unittest.TestCase):
    def test_every_theme_is_readable(self):
        for name in THEMES:
            T = Theme(name)
            with self.subTest(theme=name):
                self.assertGreaterEqual(contrast(T.ink, T.bg), 7)
                self.assertGreaterEqual(contrast(T.on(T.accent), T.accent), 4.5)
                self.assertGreaterEqual(contrast(T.muted, T.surface), 4.5)
                self.assertGreaterEqual(contrast(T.mark(T.accent), T.bg), 4.5)
                self.assertGreaterEqual(contrast(T.mark(T.accent, T.ink), T.ink), 4.5)

    def test_overrides_and_unknown(self):
        self.assertEqual(Theme("swiss", accent="0057b8").accent, "0057B8")
        with self.assertRaises(ValueError):
            Theme("neon")
        with self.assertRaises(ValueError):
            Theme("swiss", accent="blue")


class Layout(unittest.TestCase):
    def test_box_splits(self):
        b = Box(1, 2, 10, 4)
        a, c = b.cols("7:3", gap=0.4)
        self.assertAlmostEqual(a.w + c.w + 0.4, 10)
        self.assertAlmostEqual(a.w / c.w, 7 / 3)
        self.assertEqual(len(b.cols(3)), 3)
        top, rest = b.top(1)
        self.assertAlmostEqual(top.h + rest.h + 0.3, 4)
        self.assertAlmostEqual(b.center(6).x, 3)
        with self.assertRaises(ValueError):
            b.cols("0:1")

    def test_measure_wraps_latin_and_cjk(self):
        self.assertEqual(measure.lines("short", 5, 20), 1)
        self.assertGreater(measure.lines("word " * 40, 5, 20), 2)
        self.assertGreaterEqual(measure.lines("中文測試一二三四五六七八九十", 2, 20), 2)
        self.assertAlmostEqual(measure.line_h(20), 20 * 1.2 / 72)


class Blocks(unittest.TestCase):
    def setUp(self):
        self.deck = Deck("paper", title="t")

    def test_blocks_refuse_to_overflow(self):
        s = self.deck.slide("A claim that fits on one line")
        with self.assertRaises(ValueError):
            s.bullets(["a long point " * 12] * 14)
        with self.assertRaises(ValueError):
            s.cards([{"title": "x", "text": "words " * 400}] * 3)
        with self.assertRaises(ValueError):
            s.table([["a", "b"]] * 40)
        with self.assertRaises(ValueError):
            self.deck.slide("too long " * 40)

    def test_callout_shrinks_body_and_cards_fit(self):
        s = self.deck.slide("Cards sit above the callout")
        before = s.body.h
        s.callout("the point", label="Key")
        self.assertLess(s.body.h, before)
        panels = s.cards([{"title": "A", "icon": "robot", "bullets": ["one", "two"]},
                          {"title": "B", "text": "body", "highlight": True}])
        self.assertEqual(len(panels), 2)
        bottom = max((p.top + p.height) / 914400 for p in panels)
        self.assertLessEqual(bottom, s.body.bottom + 0.01)

    def test_steps_are_glued(self):
        s = self.deck.slide("Steps stay linked when moved")
        s.steps([{"title": "A"}, {"title": "B"}, {"title": "C"}], highlight=1)
        glued = s.raw.shapes._spTree.xpath(".//p:cxnSp//a:stCxn")
        self.assertEqual(len(glued), 2)

    def test_chart_is_native_with_error_bars(self):
        s = self.deck.slide("A chart keeps its data")
        spec = {"type": "line", "categories": ["1", "2"], "end_labels": True,
                "series": [{"name": "Ours", "values": [1, 2], "errors": [.1, .2], "highlight": True},
                           {"name": "Base", "values": [1, 1.5]}],
                "error_note": "bars: std", "source": "test"}
        frame = s.chart(spec)
        chart = frame.chart
        self.assertIsNotNone(chart.part.chart_workbook.xlsx_part)
        self.assertEqual(len(chart._chartSpace.findall(".//" + qn("c:errBars"))), 1)
        self.assertFalse(chart.has_legend)
        for bad in ({"type": "pie"}, dict(spec, error_note=None),
                    dict(spec, series=[{"name": "x", "values": [1]}]),
                    dict(spec, type="column", end_labels=True)):
            with self.subTest(bad=bad.get("type")), self.assertRaises(ValueError):
                charts.validate(bad)

    def test_heatmap_and_layers(self):
        s = self.deck.slide("Grids and stacks are native shapes")
        top, bottom = s.body.rows(2)
        grid = s.heatmap([[1, 2], [3, None]], ["a", "b"], ["x", "y"], top, highlight=(1, 0))
        self.assertEqual(grid[1][1].text_frame.text, "")
        cells = s.layers([{"label": "L", "cells": ["one", "two"]}], bottom, highlight="two")
        self.assertEqual(set(cells), {"one", "two"})
        with self.assertRaises(ValueError):
            s.heatmap([[1]], ["a", "b"], ["x"], top)


class Decks(unittest.TestCase):
    def test_demo_builds_clean_in_every_theme(self):
        with tempfile.TemporaryDirectory(prefix="wp-test-") as td:
            for name in THEMES:
                out = Path(td) / f"{name}.pptx"
                subprocess.run([sys.executable, str(DEMO), name, str(out)], check=True,
                               capture_output=True)
                errors, warns, _, n = qa.check(out)
                with self.subTest(theme=name):
                    self.assertEqual((errors, warns), ([], []))
                    self.assertEqual(n, 17)
                    self.assertTrue(out.with_suffix(".wp.json").exists())

    def test_qa_finds_real_problems(self):
        with tempfile.TemporaryDirectory(prefix="wp-test-") as td:
            deck = Deck("swiss", title="bad")
            deck.terms({"3DGS": ["3D-GS"]})
            s = deck.slide("Results")                                   # a label, not a claim
            s.shape("rect", (12.5, 6.5, 2, 2), fill="EEEEEE", name="runaway")
            s.text("tiny", (1, 3, 3, 0.4), size=9, name="tiny")
            s.text("faint words here", (1, 4, 4, 0.4), size=16, color="E8E8E8", name="faint")
            s.text("We use 3D-GS here", (1, 5, 6, 0.4), size=16, name="term")
            s.text("far too many words " * 30, (6, 2.2, 3, 0.5), size=16, name="spill")
            out = Path(td) / "bad.pptx"
            deck.save(out)
            errors, warns, hints, _ = qa.check(out)
            joined = "\n".join(warns)
            self.assertTrue(any("runaway" in e for e in errors))
            self.assertIn("9pt", joined)
            self.assertIn("'faint'", joined)
            self.assertIn("'3D-GS'", joined)
            self.assertIn("'spill'", joined)
            self.assertTrue(any("label" in h for h in hints))


if __name__ == "__main__":
    unittest.main()
