"""Native charts in the deck's theme. The data lives in the chart's embedded
workbook, so the audience's numbers stay editable in PowerPoint."""
from __future__ import annotations

from math import isfinite

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from . import draw, measure
from .theme import mix

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = draw.A
KINDS = {"bar": XL_CHART_TYPE.BAR_CLUSTERED, "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
         "line": XL_CHART_TYPE.LINE, "scatter": XL_CHART_TYPE.XY_SCATTER,
         "area": XL_CHART_TYPE.AREA, "doughnut": XL_CHART_TYPE.DOUGHNUT}
STACKED = {("bar", True): XL_CHART_TYPE.BAR_STACKED, ("bar", "percent"): XL_CHART_TYPE.BAR_STACKED_100,
           ("column", True): XL_CHART_TYPE.COLUMN_STACKED,
           ("column", "percent"): XL_CHART_TYPE.COLUMN_STACKED_100,
           ("area", True): XL_CHART_TYPE.AREA_STACKED, ("area", "percent"): XL_CHART_TYPE.AREA_STACKED_100}
SIDES = {"above": XL_LABEL_POSITION.ABOVE, "below": XL_LABEL_POSITION.BELOW,
         "left": XL_LABEL_POSITION.LEFT, "right": XL_LABEL_POSITION.RIGHT}


def _num(v):
    return not isinstance(v, bool) and isinstance(v, (int, float)) and isfinite(v)


def validate(spec):
    kind = spec.get("type")
    if kind not in KINDS:
        raise ValueError(f"chart.type must be one of {', '.join(KINDS)}")
    series = spec.get("series")
    if not isinstance(series, list) or not series:
        raise ValueError("chart needs a nonempty series list")
    scatter = kind == "scatter"
    cats = spec.get("categories")
    if not scatter and (not isinstance(cats, list) or not cats):
        raise ValueError("chart needs categories")
    for i, s in enumerate(series):
        if not s.get("name"):
            raise ValueError(f"chart.series[{i}] needs a name")
        vals = s.get("points") if scatter else s.get("values")
        if not isinstance(vals, list) or not vals:
            raise ValueError(f"chart.series[{i}] needs {'points' if scatter else 'values'}")
        flat = [v for p in vals for v in p] if scatter else vals
        if not all(_num(v) for v in flat):
            raise ValueError("chart values must be finite numbers; never fill in missing data")
        if not scatter and len(vals) != len(cats):
            raise ValueError(f"chart.series[{i}] has {len(vals)} values for {len(cats)} categories")
        if "errors" in s:
            if kind not in ("bar", "column", "line", "scatter") or spec.get("stacked"):
                raise ValueError("series.errors applies to unstacked bar, column, line or scatter")
            if len(s["errors"]) != len(vals) or not all(_num(v) and v >= 0 for v in s["errors"]):
                raise ValueError("series.errors needs one non-negative half-width per value")
    if any("errors" in s for s in series) and not spec.get("error_note"):
        raise ValueError('chart.error_note must say what the bars are, e.g. "bars: std over 5 seeds"')
    if spec.get("stacked") and (kind, spec["stacked"]) not in STACKED:
        raise ValueError("chart.stacked (true or 'percent') applies to bar, column or area")
    if spec.get("end_labels") and kind != "line":
        raise ValueError("chart.end_labels applies only to line")
    for k, lab in enumerate(spec.get("point_labels") or []):
        ok = (isinstance(lab, dict) and str(lab.get("text", "")).strip()
              and isinstance(lab.get("series"), int) and 0 <= lab["series"] < len(series))
        if ok:
            pts = series[lab["series"]].get("points" if scatter else "values")
            ok = isinstance(lab.get("index"), int) and 0 <= lab["index"] < len(pts)
        if not ok or lab.get("position", "above") not in SIDES:
            raise ValueError(f"chart.point_labels[{k}] needs series, index, text (and a valid position)")


def _error_bars(series, errors, kind, color_hex):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v!r}</c:v></c:pt>' for i, v in enumerate(errors))
    lit = f'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{len(errors)}"/>{pts}</c:numLit>'
    direction = "" if kind == "bar" else '<c:errDir val="y"/>'
    xml = (f'<c:errBars xmlns:c="{C}" xmlns:a="{A}">{direction}<c:errBarType val="both"/>'
           f'<c:errValType val="cust"/><c:noEndCap val="0"/><c:plus>{lit}</c:plus><c:minus>{lit}</c:minus>'
           f'<c:spPr><a:ln w="15875" cap="flat"><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
           '<a:round/></a:ln></c:spPr></c:errBars>')
    ser = series._element
    anchor = ser.find(qn("c:xVal" if kind == "scatter" else "c:cat"))
    if anchor is None:
        anchor = ser.find(qn("c:yVal" if kind == "scatter" else "c:val"))
    anchor.addprevious(etree.fromstring(xml))


def _point_label(T, series, index, textv, color_hex, position, size=14):
    lab = series.points[index].data_label
    frame = lab.text_frame
    frame.text = str(textv)
    for run in frame.paragraphs[0].runs:
        run.font.size = Pt(size); run.font.bold = True
        run.font.name = T.body
        run.font.color.rgb = draw.color(color_hex)
    lab.position = position


def _no_fill(element):
    element.append(etree.fromstring(
        f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'))


def render(slide, spec, box):
    T = slide.T
    validate(spec)
    kind = spec["type"]
    scatter = kind == "scatter"
    x, y, w, h = box
    footer = " | ".join(str(v) for v in (spec.get("caption"), spec.get("error_note"),
                                         spec.get("source")) if v)
    foot_h = (measure.height_in(footer, w, 12, False, T.width) + 0.12) if footer else 0
    if h - foot_h < 1.5:
        raise ValueError(f"slide {slide.number}: a chart needs at least 1.5in of height")
    data = XyChartData() if scatter else CategoryChartData()
    if not scatter:
        data.categories = spec["categories"]
    for s in spec["series"]:
        if scatter:
            ser = data.add_series(s["name"])
            for px, py in s["points"]:
                ser.add_data_point(px, py)
        else:
            data.add_series(s["name"], s["values"])
    xl = STACKED[(kind, spec["stacked"])] if spec.get("stacked") else KINDS[kind]
    frame = slide.raw.shapes.add_chart(xl, Inches(x), Inches(y), Inches(w), Inches(h - foot_h), data)
    frame.name = "wp:chart"
    chart = frame.chart
    chart.has_title = False
    chart.font.name = T.body
    chart.font.size = Pt(14)
    chart.font.color.rgb = draw.color(T.ink)
    space = chart._chartSpace
    area_pr = etree.fromstring(
        f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>')
    space.chart.addnext(area_pr)                      # before c:txPr, after c:chart
    _no_fill(space.chart.plotArea)
    end_labels = bool(spec.get("end_labels"))
    many = len(spec["series"]) > 1 or kind == "doughnut"
    legend = spec.get("legend", False if end_labels else ("bottom" if many else False))
    chart.has_legend = bool(legend)
    if legend:
        chart.legend.position = {"bottom": XL_LEGEND_POSITION.BOTTOM, "right": XL_LEGEND_POSITION.RIGHT,
                                 "top": XL_LEGEND_POSITION.TOP}[legend]
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(14)
        chart.legend.font.color.rgb = draw.color(T.ink)
    if kind != "doughnut":
        for axis, title in ((chart.category_axis, spec.get("x_title")),
                            (chart.value_axis, spec.get("y_title"))):
            axis.tick_labels.font.size = Pt(13)
            axis.tick_labels.font.color.rgb = draw.color(T.muted)
            axis.format.line.color.rgb = draw.color(T.line)
            if title:
                axis.has_title = True
                axis.axis_title.text_frame.text = title
                for r in axis.axis_title.text_frame.paragraphs[0].runs:
                    r.font.size = Pt(14); r.font.bold = False
                    r.font.color.rgb = draw.color(T.muted)
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = draw.color(T.line)
        va.major_gridlines.format.line.width = Pt(0.6)
        if "minimum" in spec:
            va.minimum_scale = spec["minimum"]
        if "maximum" in spec:
            va.maximum_scale = spec["maximum"]
        if spec.get("number_format"):
            va.tick_labels.number_format = spec["number_format"]
            va.tick_labels.number_format_is_linked = False
    # colour: one series lit and the rest quiet, or the theme palette in order
    any_lit = any(s.get("highlight") for s in spec["series"])
    quiet = [mix(T.muted, T.bg, t) for t in (0.15, 0.45, 0.65, 0.3, 0.55)]
    used = []
    qi = 0
    for i, (ser, s) in enumerate(zip(chart.series, spec["series"])):
        if s.get("color"):
            c = s["color"]
        elif s.get("highlight"):
            c = T.accent
        elif any_lit:
            c = quiet[qi % len(quiet)]; qi += 1
        else:
            c = T.hue(i)
        used.append(c)
        ser.format.fill.solid(); ser.format.fill.fore_color.rgb = draw.color(c)
        ser.format.line.color.rgb = draw.color(c)
        ser.format.line.width = Pt(2.5 if s.get("highlight") or not any_lit else 1.75)
        if kind in ("bar", "column"):
            ser.format.line.fill.background()
        if kind == "line":
            ser.smooth = bool(spec.get("smooth"))
            if spec.get("markers", True):
                ser.marker.style = XL_MARKER_STYLE.CIRCLE
                ser.marker.size = 7
                ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = draw.color(c)
                ser.marker.format.line.color.rgb = draw.color(c)
        if scatter:
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 8
            ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = draw.color(c)
            ser.format.line.fill.background()
    plot = chart.plots[0]
    if kind in ("bar", "column"):
        plot.gap_width = spec.get("gap_width", 60)
        if len(chart.series) == 1:
            for i in spec.get("highlight_points") or []:
                pt = chart.series[0].points[i]
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = draw.color(T.accent)
            if spec.get("highlight_points"):
                for i in range(len(spec["categories"])):
                    if i not in spec["highlight_points"]:
                        pt = chart.series[0].points[i]
                        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = draw.color(quiet[1])
    if kind == "doughnut":
        for i, pt_ in enumerate(chart.series[0].points):
            pt_.format.fill.solid(); pt_.format.fill.fore_color.rgb = draw.color(T.hue(i))
    if spec.get("data_labels", kind in ("bar", "column", "doughnut")) and not end_labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(14)
        dl.font.color.rgb = draw.color(T.ink)
        if kind == "doughnut":
            dl.show_percentage = True; dl.show_value = False
            dl.font.color.rgb = draw.color(T.on(T.hue(0)))
        elif spec.get("stacked"):
            dl.position = XL_LABEL_POSITION.CENTER
            dl.font.color.rgb = draw.color(T.on(used[0]))
        elif kind in ("bar", "column"):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        if spec.get("number_format"):
            dl.number_format = spec["number_format"]; dl.number_format_is_linked = False
    if end_labels:
        widest = max(measure.width_in(s["name"], 14, True, T.width) for s in spec["series"])
        room = min(0.34, (widest + 0.3) / w)
        px = 0.10 + (0.04 if spec.get("y_title") else 0)
        ph = 0.80 - (0.07 if spec.get("x_title") else 0)
        layout = etree.fromstring(
            f'<c:layout xmlns:c="{C}"><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/>'
            f'<c:yMode val="edge"/><c:x val="{px:.3f}"/><c:y val="0.040"/>'
            f'<c:w val="{max(0.3, 1 - px - room):.3f}"/><c:h val="{ph:.3f}"/></c:manualLayout></c:layout>')
        plot_area = space.chart.plotArea
        for old in plot_area.findall(qn("c:layout")):
            plot_area.remove(old)
        plot_area.insert(0, layout)
        for ser, s, c in zip(chart.series, spec["series"], used):
            _point_label(T, ser, len(s["values"]) - 1, s["name"], T.mark(c), XL_LABEL_POSITION.RIGHT)
    for lab in spec.get("point_labels") or []:
        where = XL_LABEL_POSITION.OUTSIDE_END if kind in ("bar", "column") \
            else SIDES[lab.get("position", "above")]
        _point_label(T, chart.series[lab["series"]], lab["index"], lab["text"],
                     T.mark(T.accent), where)
    for ser, s in zip(chart.series, spec["series"]):
        if "errors" in s:
            _error_bars(ser, s["errors"], kind, T.muted)
    if footer:
        draw.text(slide.raw, T, footer, (x, y + h - foot_h + 0.06, w, foot_h), size=12,
                  color_hex=T.muted, name="wp:chart:source")
    return frame

