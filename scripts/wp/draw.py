"""Primitives: shapes, text, lines, glued connectors, pictures, icons.
Everything is a native PowerPoint object; coordinates are inches."""
from __future__ import annotations

import re
import tempfile
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .theme import hexc

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
ICON_DIR = Path(__file__).resolve().parents[2] / "assets" / "icons"
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
SHAPES = {
    "rect": MSO_SHAPE.RECTANGLE, "rounded": MSO_SHAPE.ROUNDED_RECTANGLE, "circle": MSO_SHAPE.OVAL,
    "chevron": MSO_SHAPE.CHEVRON, "pentagon": MSO_SHAPE.PENTAGON, "arrow": MSO_SHAPE.RIGHT_ARROW,
    "diamond": MSO_SHAPE.DIAMOND, "hexagon": MSO_SHAPE.HEXAGON,
    "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE, "cylinder": MSO_SHAPE.CAN,
    "parallelogram": MSO_SHAPE.PARALLELOGRAM, "cloud": MSO_SHAPE.CLOUD,
    "left_brace": MSO_SHAPE.LEFT_BRACE, "right_brace": MSO_SHAPE.RIGHT_BRACE,
}
SITES = {"top": 0, "left": 1, "bottom": 2, "right": 3}
_BOLD = re.compile(r"\*\*(.+?)\*\*")


def color(h: str) -> RGBColor:
    return RGBColor.from_string(hexc(h))


def _strip_style(shp) -> None:
    style = shp._element.find(qn("p:style"))
    if style is not None:
        shp._element.remove(style)


def shape(slide, kind, box, *, fill=None, line=None, width=1.0, radius=None, dash=False,
          shadow=False, rotation=0, name=None):
    """An auto shape. `radius` is the corner radius in inches (rounded only)."""
    if kind not in SHAPES:
        raise ValueError(f"unknown shape {kind!r}; choose from {', '.join(SHAPES)}")
    x, y, w, h = box
    if min(w, h) <= 0:
        raise ValueError(f"shape box must have positive size, got {tuple(round(v, 2) for v in box)}")
    if kind == "rounded" and not radius:
        kind = "rect"
    s = slide.shapes.add_shape(SHAPES[kind], Inches(x), Inches(y), Inches(w), Inches(h))
    _strip_style(s)
    if kind == "rounded":
        s.adjustments[0] = max(0.0, min(0.5, radius / min(w, h)))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = color(fill)
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = color(line)
        s.line.width = Pt(width)
        if dash:
            s.line.dash_style = 4          # MSO_LINE.DASH
    if shadow:
        fx = etree.fromstring(
            f'<a:effectLst xmlns:a="{A}"><a:outerShdw blurRad="88900" dist="25400" dir="5400000" '
            'algn="t" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="16000"/></a:srgbClr>'
            '</a:outerShdw></a:effectLst>')
        s._element.spPr.append(fx)
    s.rotation = rotation
    if name:
        s.name = name
    return s


def _segments(text: str):
    pos = 0
    for m in _BOLD.finditer(text):
        if m.start() > pos:
            yield text[pos:m.start()], False
        yield m.group(1), True
        pos = m.end()
    if pos < len(text):
        yield text[pos:], False


def write(frame, T, content, *, size, color_hex, bold=False, italic=False, align="left",
          anchor="top", font="body", spacing=1.0, tracking=0.0, margin=0.0):
    """Fill a text frame. `content` is a string or a list of paragraphs; a
    paragraph is a string or {"text", "bullet", "level", "bold", "color",
    "size", "space_before"}. `**words**` inside any text are bold."""
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = ANCHOR[anchor]
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(frame, side, Inches(margin))
    faces = {"body": T.body, "head": T.head, "mono": T.mono}
    paras = content if isinstance(content, (list, tuple)) else [content]
    for i, para in enumerate(paras):
        spec = para if isinstance(para, dict) else {"text": para}
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.alignment = ALIGN[align]
        p.line_spacing = spec.get("spacing", spacing)
        face = faces.get(spec.get("font", font), spec.get("font", font))
        if spec.get("space_before"):
            p.space_before = Pt(spec["space_before"])
        pt = spec.get("size", size)
        ppr = p._p.get_or_add_pPr()
        if spec.get("bullet"):
            level = int(spec.get("level", 0))
            ppr.set("marL", str(int(Inches(0.3 + 0.32 * level))))
            ppr.set("indent", str(-int(Inches(0.3))))
            mark_hex = hexc(spec.get("bullet_color", T.accent))
            mark_char = "\u2022" if level == 0 else "\u2013"
            for xml in (f'<a:buClr xmlns:a="{A}"><a:srgbClr val="{mark_hex}"/></a:buClr>',
                        f'<a:buFont xmlns:a="{A}" typeface="Arial"/>',
                        f'<a:buChar xmlns:a="{A}" char="{mark_char}"/>'):
                ppr.append(etree.fromstring(xml))
        else:
            ppr.append(etree.fromstring(f'<a:buNone xmlns:a="{A}"/>'))
        for seg, seg_bold in _segments(str(spec.get("text", ""))):
            r = p.add_run()
            r.text = seg
            f = r.font
            f.size = Pt(pt)
            f.bold = bool(bold or seg_bold or spec.get("bold"))
            f.italic = bool(italic or spec.get("italic"))
            f.color.rgb = color(spec.get("color", color_hex))
            f.name = face
            rpr = r._r.get_or_add_rPr()
            latin = rpr.find(qn("a:latin"))
            latin.addnext(etree.fromstring(f'<a:ea xmlns:a="{A}" typeface="{T.cjk}"/>'))
            if tracking:
                rpr.set("spc", str(int(tracking * 100)))
    return frame


def text(slide, T, content, box, *, size=None, color_hex=None, name=None, **kw):
    x, y, w, h = box
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(max(0.05, w)), Inches(max(0.05, h)))
    write(tb.text_frame, T, content, size=size or T.body_size, color_hex=color_hex or T.ink, **kw)
    if name:
        tb.name = name
    return tb


def label(shp, T, content, *, size=16, color_hex=None, align="center", anchor="middle",
          margin=0.08, **kw):
    """Text inside a shape (centred by default)."""
    write(shp.text_frame, T, content, size=size, color_hex=color_hex or T.ink, align=align,
          anchor=anchor, margin=margin, **kw)
    return shp


def _ends(conn, arrow):
    ln = conn.line._get_or_add_ln()
    for tag, on in (("a:headEnd", arrow in ("start", "both")), ("a:tailEnd", arrow in ("end", "both"))):
        if on:
            ln.append(etree.fromstring(f'<{tag} xmlns:a="{A}" type="triangle" w="med" len="med"/>'))


def line(slide, p1, p2, *, color_hex, width=1.5, dash=False, arrow=None, name=None):
    """A straight line between two points; arrow: None, 'end', 'start', 'both'."""
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(p1[0]), Inches(p1[1]),
                                   Inches(p2[0]), Inches(p2[1]))
    _strip_style(c)
    c.line.color.rgb = color(color_hex)
    c.line.width = Pt(width)
    if dash:
        c.line.dash_style = 4
    _ends(c, arrow)
    if name:
        c.name = name
    return c


def connect(slide, a, b, *, start="right", end="left", color_hex, width=1.5, dash=False,
            arrow="end", kind="elbow", name=None):
    """A connector glued to two rectangle-like shapes; it follows them when moved."""
    kinds = {"elbow": MSO_CONNECTOR.ELBOW, "straight": MSO_CONNECTOR.STRAIGHT,
             "curve": MSO_CONNECTOR.CURVE}
    c = slide.shapes.add_connector(kinds[kind], 0, 0, 0, 0)
    _strip_style(c)
    c.begin_connect(a, SITES[start])
    c.end_connect(b, SITES[end])
    c.line.color.rgb = color(color_hex)
    c.line.width = Pt(width)
    if dash:
        c.line.dash_style = 4
    _ends(c, arrow)
    if name:
        c.name = name
    return c


def picture(slide, path, box, *, fit="contain", radius=0.0, name=None):
    """Place an image. contain: whole image inside the box, centred. cover:
    fill the box and crop the overflow. Returns (shape, (x, y, w, h))."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"image not found: {path}")
    with Image.open(path) as im:
        iw, ih = im.size
    x, y, w, h = box
    if fit == "contain":
        k = min(w / iw, h / ih)
        fw, fh = iw * k, ih * k
        rect = (x + (w - fw) / 2, y + (h - fh) / 2, fw, fh)
        pic = slide.shapes.add_picture(str(path), *(Inches(v) for v in rect))
    elif fit == "cover":
        rect = (x, y, w, h)
        pic = slide.shapes.add_picture(str(path), *(Inches(v) for v in rect))
        ri, rb = iw / ih, w / h
        if ri > rb:
            pic.crop_left = pic.crop_right = (1 - rb / ri) / 2
        else:
            pic.crop_top = pic.crop_bottom = (1 - ri / rb) / 2
    else:
        raise ValueError("fit must be 'contain' or 'cover'")
    if radius:
        geom = pic._element.spPr.find(qn("a:prstGeom"))
        geom.set("prst", "roundRect")
        av = geom.find(qn("a:avLst"))
        if av is None:
            av = etree.SubElement(geom, qn("a:avLst"))
        adj = int(50000 * min(1.0, 2 * radius / min(rect[2], rect[3])))
        av.append(etree.fromstring(f'<a:gd xmlns:a="{A}" name="adj" fmla="val {adj}"/>'))
    if name:
        pic.name = name
    return pic, rect


def icon_names() -> list[str]:
    return sorted(p.stem for p in ICON_DIR.glob("*.png"))


def icon_file(name: str, color_hex: str) -> Path:
    """The glyph tinted to `color_hex` (the bundled glyphs are white)."""
    src = ICON_DIR / f"{name}.png"
    if not src.exists():
        raise ValueError(f"unknown icon {name!r}; see wp.draw.icon_names()")
    out = Path(tempfile.gettempdir()) / "wp-icons" / f"{name}-{hexc(color_hex)}.png"
    if not out.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
        with Image.open(src) as im:
            alpha = im.convert("RGBA").split()[3]
        tinted = Image.new("RGBA", alpha.size, tuple(int(hexc(color_hex)[i:i + 2], 16)
                                                      for i in (0, 2, 4)) + (0,))
        tinted.putalpha(alpha)
        tinted.save(out)
    return out


def icon(slide, T, name, xy, d=0.7, *, color_hex=None, disc=True, obj_name=None):
    """An icon at top-left `xy`, `d` inches across: a glyph on a disc, or the
    bare glyph in `color_hex` when disc=False."""
    c = color_hex or T.accent
    x, y = xy
    if disc:
        shape(slide, "circle", (x, y, d, d), fill=c, name=obj_name or f"wp:icon:{name}")
        g = d * 0.52
        glyph = icon_file(name, T.on(c))
        pic = slide.shapes.add_picture(str(glyph), Inches(x + (d - g) / 2), Inches(y + (d - g) / 2),
                                       Inches(g), Inches(g))
    else:
        pic = slide.shapes.add_picture(str(icon_file(name, c)), Inches(x), Inches(y),
                                       Inches(d), Inches(d))
    pic.name = f"wp:icon-glyph:{name}"
    return pic
