"""Design tokens. A theme is the deck's locked design spec: colours, type,
panel treatment and the frame motif. Pick one per deck and do not mix."""
from __future__ import annotations


def rgb(h: str) -> tuple[int, int, int]:
    h = str(h).lstrip("#").upper()
    if len(h) != 6 or any(c not in "0123456789ABCDEF" for c in h):
        raise ValueError(f"colour must be a 6-digit hex value, got {h!r}")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def hexc(h: str) -> str:
    return "%02X%02X%02X" % rgb(h)


def mix(a: str, b: str, t: float) -> str:
    """Blend a toward b: t=0 is a, t=1 is b."""
    ra, rb = rgb(a), rgb(b)
    return "%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(ra, rb))


def _lum(h: str) -> float:
    def chan(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (chan(v) for v in rgb(h))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(fg: str, bg: str) -> float:
    a, b = sorted((_lum(fg), _lum(bg)))
    return (b + 0.05) / (a + 0.05)


LIGHT_HUES = ["2563EB", "D97706", "059669", "7C3AED", "DB2777", "0891B2"]
DARK_HUES = ["60A5FA", "FBBF24", "34D399", "A78BFA", "F472B6", "22D3EE"]

# width: how wide the face sets compared with the built-in metrics (Arial = 1.0)
THEMES = {
    "swiss": dict(
        about="White, black and one red. Strong grid, heavy titles. Talks, proposals.",
        bg="FFFFFF", surface="F2F3F5", ink="111111", muted="5B6169", line="D4D8DD",
        accent="E4002B", accent2="111111", head="Arial", body="Arial", width=1.0,
        title_size=34, motif="bar", radius=0.0, dark=False),
    "paper": dict(
        about="Warm white, navy ink, serif titles. Research talks and reading groups.",
        bg="FCFBF8", surface="F1EFE9", ink="1C2733", muted="5D6875", line="D9D5CB",
        accent="1F5FA8", accent2="B4532A", head="Cambria", body="Calibri", width=0.93,
        head_width=0.98,
        title_size=34, motif="rule", radius=0.05, dark=False),
    "midnight": dict(
        about="Deep navy with cyan and amber. Tech talks, demos, dark rooms.",
        bg="0E1525", surface="1A2540", ink="F2F5FA", muted="A3B1C6", line="33415F",
        accent="4CC9F0", accent2="F9C74F", head="Calibri", body="Calibri", width=0.93,
        title_size=36, motif="band", radius=0.08, dark=True),
    "editorial": dict(
        about="Cream page, serif headlines, terracotta. Narrative and essay-like decks.",
        bg="F6F1E7", surface="EBE3D3", ink="2A2420", muted="6B6058", line="D6CCB9",
        accent="A8481F", accent2="2F5D62", head="Georgia", body="Calibri", width=0.95,
        head_width=1.06,
        title_size=34, motif="rule", radius=0.0, dark=False),
    "blueprint": dict(
        about="Engineering blue with yellow marks. Architecture and system walkthroughs.",
        bg="0B3C6F", surface="14508F", ink="FFFFFF", muted="C2D5EB", line="3F72AC",
        accent="FFD166", accent2="7FE0C3", head="Trebuchet MS", body="Trebuchet MS", width=1.0,
        title_size=34, motif="corner", radius=0.03, dark=True),
    "forest": dict(
        about="White with deep green and ochre. Calm reports, teaching, updates.",
        bg="FFFFFF", surface="EEF3EC", ink="1E2A22", muted="5C6B60", line="D2DCD3",
        accent="2F6B4F", accent2="C7862B", head="Trebuchet MS", body="Trebuchet MS", width=1.0,
        title_size=32, motif="bar", radius=0.08, dark=False),
    "graphite": dict(
        about="Charcoal with amber. Showcase, product and portfolio decks.",
        bg="1D1F23", surface="2B2E34", ink="F4F4F2", muted="A9ADB5", line="454952",
        accent="F59E0B", accent2="38BDF8", head="Arial", body="Arial", width=1.0,
        title_size=36, motif="rule", radius=0.06, dark=True),
    "lavender": dict(
        about="White with violet and pink, rounded panels. Friendly explainers, class talks.",
        bg="FFFFFF", surface="F3F0FA", ink="221B3A", muted="625B78", line="DDD7EC",
        accent="6C4BD8", accent2="E5548C", head="Calibri", body="Calibri", width=0.93,
        title_size=34, motif="none", radius=0.12, dark=False),
}

DEFAULTS = dict(mono="Consolas", cjk="Microsoft JhengHei", body_size=20, small_size=14,
                kicker_size=13, footer_size=11)
REQUIRED = ("bg", "surface", "ink", "muted", "line", "accent", "accent2", "head", "body",
            "width", "title_size", "motif", "radius")


class Theme:
    """Resolved tokens plus the colour helpers blocks use."""

    def __init__(self, name="swiss", **overrides):
        if isinstance(name, dict):
            base, self.name = dict(name), name.get("name", "custom")
        else:
            if name not in THEMES:
                raise ValueError(f"unknown theme {name!r}; choose from {', '.join(THEMES)}")
            base, self.name = dict(THEMES[name]), name
        spec = {**DEFAULTS, **base, **overrides}
        missing = [k for k in REQUIRED if k not in spec]
        if missing:
            raise ValueError(f"theme is missing {', '.join(missing)}")
        for key in ("bg", "surface", "ink", "muted", "line", "accent", "accent2"):
            spec[key] = hexc(spec[key])
        spec.setdefault("dark", _lum(spec["bg"]) < 0.2)
        self._keys = [k for k in spec if k != "name"]
        self.__dict__.update(spec)
        self.head_width = spec.get("head_width") or spec["width"]
        hues = [hexc(h) for h in spec.get("palette") or (DARK_HUES if self.dark else LIGHT_HUES)]
        self.palette = [self.accent, self.accent2] + [h for h in hues
                                                      if h not in (self.accent, self.accent2)]
        if contrast(self.ink, self.bg) < 7:
            raise ValueError("theme ink on bg must reach 7:1 contrast")

    def soft(self, color: str, amount: float = 0.86) -> str:
        """A panel tint of `color`: mostly background, a little hue."""
        return mix(color, self.bg, amount)

    def on(self, fill: str) -> str:
        """Readable ink on a fill: the theme's dark or light text colour."""
        dark = self.bg if self.dark else self.ink
        light = self.ink if self.dark else self.bg
        return dark if contrast(dark, fill) >= contrast(light, fill) else light

    def mark(self, color: str, on: str | None = None, ratio: float = 4.5) -> str:
        """`color` pushed toward the readable end until it works as text on `on`."""
        on = on or self.bg
        c = hexc(color)
        toward = self.ink if contrast(self.ink, on) >= contrast(self.bg, on) else self.bg
        for step in range(0, 21):
            cand = mix(c, toward, step / 20)
            if contrast(cand, on) >= ratio:
                return cand
        return toward

    def scale(self, color: str, n: int) -> list[str]:
        """n steps from a faint tint to the full colour (for heatmaps)."""
        return [mix(self.soft(color, 0.9), color, i / max(1, n - 1)) for i in range(n)]

    def hue(self, i: int) -> str:
        return self.palette[i % len(self.palette)]

    def tokens(self) -> dict:
        """Every resolved token, overrides included. `Theme(tokens)` rebuilds
        this exact theme, which is how qa.py and a later pass see what the
        deck was really built with."""
        out = {"name": self.name}
        out.update({k: getattr(self, k) for k in self._keys})
        out["head_width"] = self.head_width
        out["palette"] = list(self.palette)
        return out

    @classmethod
    def from_profile(cls, profile, **overrides):
        """The theme a reference profile suggests (`refine.py profile`), from a
        path or the loaded dict. Overrides win, as everywhere."""
        if not isinstance(profile, dict):
            import json
            from pathlib import Path
            profile = json.loads(Path(profile).read_text(encoding="utf-8"))
        theme = profile.get("theme")
        if not isinstance(theme, dict):
            raise ValueError("this profile carries no `theme`; measure it with refine.py profile")
        return cls(dict(theme), **overrides)

    def spec(self) -> str:
        return (f"theme={self.name} | bg {self.bg} ink {self.ink} accent {self.accent} "
                f"accent2 {self.accent2} | head {self.head} body {self.body} cjk {self.cjk} | "
                f"title {self.title_size}pt body {self.body_size}pt | radius {self.radius}in "
                f"motif {self.motif}")
