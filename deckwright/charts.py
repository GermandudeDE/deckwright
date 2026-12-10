"""The chart engine.

Every chart type is now a **native PowerPoint object**:

- **17 chart parts** (column, bar, stacked, line, area, pie, doughnut,
  scatter, marker scatter, bubble, radar, filled radar, slope, pyramid,
  waterfall, ...): real PPTX chart XML — right-click, Edit Data, move it,
  recolor it; nothing is baked.
- **5 shape-composed charts** (heatmap, funnel, treemap, gantt, waffle):
  built from ordinary PowerPoint shapes and text boxes, so every cell, bar
  and label is individually selectable, movable and editable.

All colors and fonts come from the active theme, including dark themes: axis
ink, gridlines and data labels are re-inked so a chart never appears with
default black-on-dark or white-on-white parts.
"""

from __future__ import annotations

import math
from copy import deepcopy

from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from .theme import Theme, rgb

NATIVE_TYPES = ("column", "bar", "stacked_column", "stacked_bar", "line",
                "area", "area_stacked", "pie", "doughnut", "scatter",
                "scatter_markers", "bubble", "radar", "radar_filled",
                "slope", "pyramid", "waterfall")
SHAPE_TYPES = ("heatmap", "funnel", "treemap", "gantt", "waffle")
CHART_TYPES = (*NATIVE_TYPES, *SHAPE_TYPES)


class ChartError(ValueError):
    """Raised with a message an agent can act on."""

def add_chart(slide, theme: Theme, chart_type: str, x: float, y: float,
              w: float, h: float, *,
              categories: list | None = None,
              series: list[dict] | None = None,
              value_suffix: str = "",
              legend: bool | None = None,
              title: str = ""):
    """Place a themed chart on *slide*. Returns the added shape.

    ``series`` items are ``{"name": str, "values": [numbers]}`` (or
    ``{"name", "points": [[x, y], ...]}`` for scatter; ``{"name", "values"}``
    plus top-level ``row_labels``/``col_labels``+``matrix`` for heatmap).
    """
    chart_type = str(chart_type or "").strip().lower()
    from .chart_validation import validate_chart_data
    validate_chart_data(chart_type, categories, series)
    series = series or []

    if chart_type in NATIVE_TYPES:
        return _native(slide, theme, chart_type, x, y, w, h,
                       categories or [], series, value_suffix, legend, title)
    return _shapes(slide, theme, chart_type, x, y, w, h,
                   categories or [], series, value_suffix)


# --------------------------------------------------------------------------- #
# Native python-pptx charts
# --------------------------------------------------------------------------- #

_XL = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "area_stacked": XL_CHART_TYPE.AREA_STACKED,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "scatter": XL_CHART_TYPE.XY_SCATTER_LINES,
    "scatter_markers": XL_CHART_TYPE.XY_SCATTER,
    "bubble": XL_CHART_TYPE.BUBBLE,
    "radar": XL_CHART_TYPE.RADAR,
    "radar_filled": XL_CHART_TYPE.RADAR_FILLED,
    "slope": XL_CHART_TYPE.LINE_MARKERS,
    "pyramid": XL_CHART_TYPE.BAR_CLUSTERED,
    "waterfall": XL_CHART_TYPE.COLUMN_STACKED,
}


def _native(slide, theme: Theme, kind: str, x, y, w, h,
            categories, series, value_suffix, legend, title):
    if kind in ("scatter", "scatter_markers"):
        chart_data = _xy_chart_data(series)
    elif kind == "bubble":
        chart_data = _bubble_chart_data(series)
    elif kind == "waterfall":
        chart_data = _waterfall_chart_data(categories, series)
    elif kind == "pyramid":
        chart_data = _pyramid_chart_data(categories, series)
    else:
        if not categories:
            raise ChartError(f"Chart {kind!r} needs 'categories': a list of labels.")
        chart_data = CategoryChartData()
        chart_data.categories = [str(c) for c in categories]
        for s in series:
            _check_series(s, needs="values")
            chart_data.add_series(str(s.get("name") or f"Series {series.index(s) + 1}"),
                                  tuple(float(v) for v in s["values"]))

    shape = slide.shapes.add_chart(_XL[kind], Inches(x), Inches(y),
                                   Inches(w), Inches(h), chart_data)
    chart = shape.chart
    chart.font.size = Pt(14)
    chart.font.color.rgb = theme.c("ink")
    chart.font.name = theme.font_body
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        tf = chart.chart_title.text_frame.paragraphs[0].runs[0].font
        tf.size, tf.bold, tf.color.rgb = Pt(16), True, theme.c("ink")
        tf.name = theme.font_heading
    else:
        chart.has_title = False

    multi = len(series) > 1
    if legend is None:
        legend = multi
    chart.has_legend = bool(legend)
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(13)
        chart.legend.font.color.rgb = theme.c("ink_soft")

    plot = chart.plots[0]
    if kind in ("column", "bar", "stacked_column", "stacked_bar", "waterfall"):
        plot.gap_width = 70 if kind != "waterfall" else 40

    if kind == "waterfall":
        chart.has_legend = False
        _style_axes(chart, theme)
        base, up, down = chart.series
        base.format.fill.background()
        base.format.line.fill.background()
        up.format.fill.solid()
        up.format.fill.fore_color.rgb = theme.c("accent")
        up.format.line.fill.background()
        down.format.fill.solid()
        down.format.fill.fore_color.rgb = theme.c("warn")
        down.format.line.fill.background()
    elif kind in ("column", "bar", "stacked_column", "stacked_bar", "line",
                  "slope", "pyramid", "area", "area_stacked"):
        _style_axes(chart, theme)
        for i, s in enumerate(chart.series):
            col = rgb(theme.series_color(i))
            if kind in ("line", "slope"):
                s.smooth = False
                s.format.line.color.rgb = col
                s.format.line.width = Pt(2.5)
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = col
                s.format.line.fill.background()
        if kind == "pyramid":
            # mirrored bars: negatives render left, abs() on the axis labels
            va = chart.value_axis
            va.tick_labels.number_format = "#,##0;#,##0"
            va.tick_labels.number_format_is_linked = False
        if len(chart.series) == 1 and kind in ("column", "bar"):
            plot.has_data_labels = True
            _style_labels(plot.data_labels, theme, value_suffix)
    elif kind in ("pie", "doughnut"):
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        chart.legend.font.color.rgb = theme.c("ink")
        pts = chart.series[0].points
        for i, pt in enumerate(pts):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = rgb(theme.series_color(i))
            pt.format.line.color.rgb = theme.c("bg")
            pt.format.line.width = Pt(1.25)
    elif kind in ("radar", "radar_filled"):
        chart.has_legend = True
        for i, s in enumerate(chart.series):
            col = rgb(theme.series_color(i))
            s.format.line.color.rgb = col
            s.format.line.width = Pt(2.25)
            if kind == "radar_filled":
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = col
    elif kind in ("scatter", "scatter_markers", "bubble"):
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        _style_axes(chart, theme)
        for i, s in enumerate(chart.series):
            col = rgb(theme.series_color(i))
            if kind == "scatter":
                s.format.line.color.rgb = col
                s.format.line.width = Pt(2.0)
            else:
                # marker-only scatter and bubbles: no connecting line,
                # default markers/points re-inked per series
                s.format.line.fill.background()

    return shape


def _style_axes(chart, theme: Theme) -> None:
    soft = theme.c("ink_soft")
    for axis_name in ("value_axis", "category_axis"):
        axis = getattr(chart, axis_name, None)
        if axis is None:
            continue
        axis.tick_labels.font.size = Pt(13)
        axis.tick_labels.font.color.rgb = soft
        axis.format.line.color.rgb = soft
        axis.format.line.width = Pt(0.75)
    try:
        chart.value_axis.has_major_gridlines = True
        gl = chart.value_axis.major_gridlines.format.line
        gl.color.rgb = theme.c("bg_alt")
        gl.width = Pt(0.75)
    except (AttributeError, ValueError):
        pass


def _style_labels(data_labels, theme: Theme, value_suffix: str) -> None:
    data_labels.font.size = Pt(13)
    data_labels.font.color.rgb = theme.c("ink_soft")
    data_labels.font.name = theme.font_mono
    data_labels.number_format = f'#,##0"{value_suffix}"'
    data_labels.number_format_is_linked = False


def _xy_chart_data(series) -> "XyChartData":
    data = XyChartData()
    for i, s in enumerate(series):
        _check_series(s, needs="points")
        ser = data.add_series(str(s.get("name") or f"Series {i + 1}"))
        for pt in s["points"]:
            x, y = pt[0], pt[1]
            ser.add_data_point(float(x), float(y))
    return data


def _bubble_chart_data(series) -> "BubbleChartData":
    data = BubbleChartData()
    for i, s in enumerate(series):
        _check_series(s, needs="points")
        ser = data.add_series(str(s.get("name") or f"Series {i + 1}"))
        for pt in s["points"]:
            x, y, size = pt[0], pt[1], pt[2]
            ser.add_data_point(float(x), float(y), float(size))
    return data


def _waterfall_chart_data(categories, series) -> "CategoryChartData":
    """Stacked column with an invisible base series: the classic editable
    waterfall — a human can right-click and change the step values."""
    _check_series(series[0], needs="values")
    if not categories:
        raise ChartError("Waterfall needs 'categories' for the step labels.")
    vals = [float(v) for v in series[0]["values"]]
    if len(categories) != len(vals):
        raise ChartError(
            f"Waterfall needs exactly one category per step: {len(vals)} "
            f"values but {len(categories)} categories.")
    data = CategoryChartData()
    data.categories = [str(c) for c in categories]
    bases, ups, downs = [], [], []
    running = 0.0
    for v in vals:
        if v >= 0:
            bases.append(running)
            ups.append(v)
            downs.append(None)
        else:
            bases.append(running + v)
            ups.append(None)
            downs.append(-v)
        running += v
    data.add_series("base", tuple(bases))
    data.add_series("increase", tuple(ups))
    data.add_series("decrease", tuple(downs))
    return data


def _pyramid_chart_data(categories, series) -> "CategoryChartData":
    """Mirrored bar chart: the first series is negated so its bars run left;
    the value-axis number format shows absolute values."""
    if len(series) < 2:
        raise ChartError("Pyramid needs two series with 'values', aligned "
                         "with 'categories'.")
    _check_series(series[0], needs="values")
    _check_series(series[1], needs="values")
    if not categories:
        raise ChartError("Pyramid needs 'categories' for the shared axis.")
    left = [float(v) for v in series[0]["values"]]
    right = [float(v) for v in series[1]["values"]]
    if len(left) != len(categories) or len(right) != len(categories):
        raise ChartError("Pyramid: both series must match the categories "
                         "length.")
    data = CategoryChartData()
    data.categories = [str(c) for c in categories]
    data.add_series(str(series[0].get("name") or "Left"),
                    tuple(-v for v in left))
    data.add_series(str(series[1].get("name") or "Right"), tuple(right))
    return data


def _check_series(s: dict, needs: str) -> None:
    if not isinstance(s, dict) or needs not in s or not s[needs]:
        raise ChartError(
            f"Each series must be a dict with a '{needs}' list, e.g. "
            '{"name": "Revenue", "' + needs + '": [...]}.')


# --------------------------------------------------------------------------- #
# Shape-composed charts: drawn as native PowerPoint shapes, so every
# element stays clickable, movable and editable after the build
# --------------------------------------------------------------------------- #


def _txt(slide, x, y, w, h, text, font, size, color_hex, bold=False,
         align=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    r = p.add_run()
    r.text = str(text)
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color_hex)
    return tb


_CELL_PROTOTYPES_ATTR = "_deckwright_cell_prototypes"


def _cell(slide, x, y, w, h, fill_hex, line_hex, radius=None):
    """Add an editable cell, cloning a slide-local styled ``p:sp``.

    Preset geometry, corner radius and outline form the prototype's style
    key. Fill is cell data, so a clone only rewrites its sRGB value; the
    line, shadow and adjustment XML are copied verbatim. The detached
    prototype never appears in the slide's shape tree.
    """
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    fill = str(rgb(fill_hex))
    line = str(rgb(line_hex))
    key = (shape_type, radius, line)
    prototypes = getattr(slide, _CELL_PROTOTYPES_ATTR, None)
    if prototypes is None:
        prototypes = {}
        setattr(slide, _CELL_PROTOTYPES_ATTR, prototypes)
        # All shape builders share python-pptx's incremental ID allocator.
        # Seed it once so interleaved cell/textbox creation stays unique
        # without rescanning the slide's XML for every cell.
        if slide.shapes._cached_max_shape_id is None:
            slide.shapes._cached_max_shape_id = slide.shapes._spTree.max_shape_id

    prototype = prototypes.get(key)
    if prototype is None:
        sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y),
                                    Inches(w), Inches(h))
        if radius:
            try:
                sh.adjustments[0] = radius
            except (IndexError, ValueError):
                pass
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(1.0)
        sh.shadow.inherit = False
        prototypes[key] = (deepcopy(sh._element),
                           sh.name.rsplit(" ", 1)[0])
        return sh

    sp = deepcopy(prototype[0])
    srgb = sp.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    srgb.set("val", fill)
    xfrm = sp.spPr.xfrm
    xfrm.off.set("x", str(Inches(x)))
    xfrm.off.set("y", str(Inches(y)))
    xfrm.ext.set("cx", str(Inches(w)))
    xfrm.ext.set("cy", str(Inches(h)))

    shape_id = slide.shapes._next_shape_id
    c_nv_pr = sp.nvSpPr.cNvPr
    c_nv_pr.set("id", str(shape_id))
    c_nv_pr.set("name", f"{prototype[1]} {shape_id - 1}")
    slide.shapes._spTree.insert_element_before(sp, "p:extLst")
    slide.shapes._recalculate_extents()
    return slide.shapes._shape_factory(sp)



def _contrast(a: str, b: str) -> float:
    """WCAG contrast ratio between two ``#RRGGBB`` strings."""
    def lum(h: str) -> float:
        def ch(v: int) -> float:
            x = v / 255.0
            return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4
        r, g, b_ = (int(h[i:i + 2], 16) for i in (1, 3, 5))
        return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b_)

    hi, lo = max(lum(a), lum(b)), min(lum(a), lum(b))
    return (hi + 0.05) / (lo + 0.05)


def _label_on(fill_hex: str, ink: str, bg: str) -> str:
    """The label colour that reads best on *fill_hex*.

    Shape charts used to hardcode "white once a cell is dark enough", which
    left mid-tone cells below WCAG AA; this chooses by measured contrast.
    """
    return ink if _contrast(ink, fill_hex) >= _contrast(bg, fill_hex) else bg
def _blend(hex_a, hex_b, frac):
    """Linear blend between two hex colors, frac 0..1."""
    a = [int(hex_a[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(hex_b[i:i + 2], 16) for i in (1, 3, 5)]


    return "#" + "".join(
        f"{round(a[k] + (b[k] - a[k]) * max(0.0, min(1.0, frac))):02X}"
        for k in range(3))


def _shapes(slide, theme: Theme, kind: str, x, y, w, h,
            categories, series, value_suffix):
    """Heatmap, funnel, treemap, gantt and waffle as native shapes."""
    hexes = theme.hexes()
    ink, soft, bg = hexes["ink"], hexes["ink_soft"], hexes["bg"]

    if kind == "heatmap":
        _check_heatmap(series, categories)
        rows_spec = series[0]
        matrix = rows_spec["matrix"]
        rlabels = rows_spec.get("row_labels") or [
            str(i + 1) for i in range(len(matrix))]
        if len(rlabels) != len(matrix):
            raise ChartError(
                f"Heatmap has {len(matrix)} matrix rows but "
                f"{len(rlabels)} 'row_labels'.")
        clabels = rows_spec.get("col_labels") or [
            str(j + 1) for j in range(len(matrix[0]))]
        if len(clabels) != len(matrix[0]):
            raise ChartError(
                f"Heatmap has {len(matrix[0])} columns but "
                f"{len(clabels)} 'col_labels'.")
        vmax = max(max(r) for r in matrix) or 1.0
        label_w, label_h = min(1.7, w * 0.22), 0.34
        gx, gy = x + label_w + 0.08, y + label_h + 0.05
        gw, gh = w - label_w - 0.16, h - label_h - 0.1
        cw, chh = gw / len(clabels), gh / len(rlabels)
        for j, c in enumerate(clabels):
            _txt(slide, gx + j * cw, y, cw, label_h, c, theme.font_mono, 12,
                 soft, align=PP_ALIGN.CENTER)
        for i, rlabel in enumerate(rlabels):
            _txt(slide, x, gy + i * chh + chh / 2 - 0.15, label_w - 0.08,
                 0.3, rlabel, theme.font_body, 12, soft,
                 align=PP_ALIGN.RIGHT)
            for j in range(len(clabels)):
                v = matrix[i][j]
                frac = float(v) / vmax
                fill = _blend(hexes["tint"], hexes["accent"], frac)
                _cell(slide, gx + j * cw + 0.02, gy + i * chh + 0.02,
                      cw - 0.04, chh - 0.04, fill, bg)
                _txt(slide, gx + j * cw, gy + i * chh + chh / 2 - 0.15,
                     cw, 0.3, f"{v:g}{value_suffix}", theme.font_mono, 14,
                     _label_on(fill, ink, bg), bold=True,
                     align=PP_ALIGN.CENTER)
    elif kind == "funnel":
        _check_series(series[0], needs="values")
        if not categories:
            raise ChartError("Funnel needs 'categories' for the stage labels.")
        vals = [float(v) for v in series[0]["values"]]
        if len(categories) < len(vals):
            raise ChartError(
                f"Funnel has {len(vals)} values but only {len(categories)} "
                f"'categories' (one stage label per value).")
        vmax = max(vals) or 1.0
        label_w = min(2.4, w * 0.3)
        cx = x + label_w + (w - label_w) / 2
        max_bar = (w - label_w) * 0.66
        stage_h = min(0.75, h / max(len(vals), 1) * 0.7)
        top = y + (h - stage_h * len(vals)) / 2
        for i, v in enumerate(vals):
            bw = max(0.3, max_bar * v / vmax)
            color = theme.series_color(i % 2)
            _cell(slide, cx - bw / 2, top + i * stage_h, bw,
                  stage_h * 0.78, color, bg)
            _txt(slide, x, top + i * stage_h + stage_h * 0.14, label_w - 0.1,
                 0.35, categories[i], theme.font_body, 13, ink,
                 align=PP_ALIGN.RIGHT)
            vx = cx + max_bar / 2 + 0.12
            _txt(slide, vx, top + i * stage_h + stage_h * 0.14,
                 max(0.4, x + w - vx), 0.35,
                 f"{v:g}{value_suffix}", theme.font_mono, 13, soft)
    elif kind == "treemap":
        if not categories or not series or "values" not in series[0]:
            raise ChartError("Treemap needs 'categories' (labels) and one "
                             "series with 'values'.")
        vals = [float(v) for v in series[0]["values"]]
        labels = [str(c) for c in categories]
        if len(labels) < len(vals):
            labels += [""] * (len(vals) - len(labels))
        pairs = sorted(zip(vals, labels), reverse=True)
        vals = [p[0] for p in pairs]
        labels = [p[1] for p in pairs]
        if any(v < 0 for v in vals):
            raise ChartError("Treemap values must be zero or positive "
                             "(a rectangle has no negative size).")
        if sum(vals) <= 0:
            raise ChartError("Treemap needs at least one positive value.")
        # a zero-value slice would be a zero-area rectangle; sorted() already
        # put them last, so dropping them keeps bigger slices' labels intact
        keep = [(v, l) for v, l in zip(vals, labels) if v > 0]
        vals = [k[0] for k in keep]
        labels = [k[1] for k in keep]
        rects = _squarify(vals, 0.0, 0.0, 100.0, 100.0)
        for i, (rx, ry, rw, rh) in enumerate(rects):
            sx, sy = x + rx / 100 * w, y + ry / 100 * h
            sw, sh = rw / 100 * w, rh / 100 * h
            _cell(slide, sx + 0.03, sy + 0.03, sw - 0.06, sh - 0.06,
                  theme.series_color(i), bg)
            if sw > 1.4 and sh > 0.9:
                on_fill = _label_on(theme.series_color(i), ink, bg)
                _txt(slide, sx + 0.08, sy + sh / 2 - 0.35, sw - 0.16, 0.34,
                     labels[i], theme.font_heading, 14, on_fill, bold=True,
                     align=PP_ALIGN.CENTER)
                _txt(slide, sx + 0.08, sy + sh / 2 + 0.03, sw - 0.16, 0.3,
                     f"{vals[i]:g}{value_suffix}", theme.font_mono, 14,
                     on_fill, bold=True, align=PP_ALIGN.CENTER)
    elif kind == "gantt":
        if not series or not isinstance(series[0], dict):
            raise ChartError("Gantt needs 'series': "
                             "[{'name': task, 'start': day, 'end': day}].")
        tasks = []
        for i, s in enumerate(series):
            if not isinstance(s, dict) or "name" not in s or "start" not in s:
                raise ChartError(f"series[{i}] for gantt must be "
                                 "{'name', 'start', 'end'}.")
            start = float(s["start"])
            end = float(s.get("end", start + 1))
            if end < start:
                raise ChartError(
                    f"series[{i}] for gantt ends before it starts: "
                    f"start={start:g}, end={end:g}.")
            tasks.append((str(s["name"]), start, end))
        label_w = min(1.9, w * 0.26)
        gx, gw = x + label_w + 0.1, w - label_w - 0.2
        end_max = max(t[2] for t in tasks) or 1.0
        scale = gw / (end_max * 1.06)
        bar_h = min(0.55, (h - 0.5) / max(len(tasks), 1) * 0.62)
        row_h = (h - 0.5) / max(len(tasks), 1)
        for i, (name, start, end) in enumerate(tasks):
            color = (theme.series_color(i) if len(tasks) > 1
                     else hexes["accent"])
            _cell(slide, gx + start * scale, y + i * row_h + row_h / 2 -
                  bar_h / 2, max(0.08, (end - start) * scale), bar_h,
                  color, bg)
            _txt(slide, x, y + i * row_h + row_h / 2 - 0.15, label_w, 0.3,
                 name, theme.font_body, 13, ink, align=PP_ALIGN.RIGHT)
            dx = gx + end * scale + 0.1
            _txt(slide, dx, y + i * row_h + row_h / 2 - 0.15,
                 max(0.4, x + w - dx), 0.3,
                 f"{end - start:g}", theme.font_mono, 12, soft)
        _cell(slide, gx, y + h - 0.4, gw, 0.025, hexes["ink_soft"],
              hexes["ink_soft"])
        _txt(slide, gx, y + h - 0.36, gw, 0.3,
             str(categories[0]) if categories else "days",
             theme.font_mono, 12, soft)
    elif kind == "waffle":
        if not categories or not series or "values" not in series[0]:
            raise ChartError("Waffle needs 'categories' and one series "
                             "with 'values'.")
        vals = [float(v) for v in series[0]["values"]]
        if any(v < 0 for v in vals):
            raise ChartError(
                "Waffle values must be zero or positive "
                "(each square is a count, so there is no negative square).")
        labels = [str(c) for c in categories]
        if len(labels) < len(vals):
            raise ChartError(
                f"Waffle has {len(vals)} values but only {len(labels)} "
                f"'categories' (one label per series value).")
        unit = float(series[0].get("unit") or 0)
        if unit < 0:
            raise ChartError("Waffle 'unit' must be a positive number.")
        unit = unit or max(1.0, sum(vals) / 100.0)
        counts = [max(1, int(round(v / unit))) for v in vals]
        cols = 10
        side = min(0.32, (w - 0.2) / cols - 0.05,
                   (h - 0.7 - 0.5 * len(labels)) / max(
                       math.ceil(sum(counts) / cols), 1) - 0.05)
        gap = side * 0.22
        for i, n in enumerate(counts):
            color = theme.series_color(i)
            for k in range(n):
                r, c = divmod(k, cols)
                _cell(slide, x + c * (side + gap),
                      y + r * (side + gap), side, side, color, bg,
                      radius=0.18)
        for i, (label, v) in enumerate(zip(labels, vals)):
            ly = y + h - 0.55 - (len(labels) - 1 - i) * 0.5
            _cell(slide, x, ly + 0.04, 0.18, 0.18,
                  theme.series_color(i), bg, radius=0.25)
            _txt(slide, x + 0.3, ly - 0.04, w - 0.4, 0.3,
                 f"{label}  ·  {v:g}{value_suffix}", theme.font_mono, 13, ink)
    return None

def _check_heatmap(series, categories) -> None:
    ok = (isinstance(series, list) and series and isinstance(series[0], dict)
          and isinstance(series[0].get("matrix"), list) and series[0]["matrix"]
          and isinstance(series[0]["matrix"][0], list))
    if not ok:
        raise ChartError(
            "Heatmap needs 'series': [{'matrix': [[...], ...], "
            "'row_labels': [...], 'col_labels': [...]}]. "
            "Pass an empty 'series': [] for a heatmap.")
    matrix = series[0]["matrix"]
    ncols = len(matrix[0])
    bad = next((i for i, row in enumerate(matrix)
                if not isinstance(row, list) or len(row) != ncols), None)
    if bad is not None:
        raise ChartError(
            f"Heatmap matrix rows must all be the same length "
            f"(row 0 has {ncols}). Row {bad} has "
            f"{len(matrix[bad]) if isinstance(matrix[bad], list) else '?'}.")
    for i, row in enumerate(matrix):
        for v in row:
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                raise ChartError(
                    f"Heatmap values must be numbers; row {i} has {v!r}.")


def _squarify(values, x, y, dx, dy):
    """The squarified treemap layout (Bruls, Huizing & van Wijk).

    *values* are proportional areas (any scale); returns a list of
    (x, y, w, h) rectangles filling (x, y, dx, dy), y growing downward.
    """
    vals = [float(v) for v in values]
    if any(v < 0 for v in vals):
        raise ValueError("squarify areas must be zero or positive.")
    total = sum(vals) or 1.0
    sizes = [v * (dx * dy) / total for v in vals]
    rects, row = [], []

    def worst(row, side):
        s = sum(row)
        if not row or s <= 0 or side <= 0:
            return float("inf")
        mx, mn = max(row), min(row)
        if mn <= 0:  # a zero-area rect would divide by zero here
            return float("inf")
        return max(side * side * mx / (s * s), s * s / (side * side * mn))

    def flush(row, x, y, dx, dy):
        s = sum(row)
        out = []
        if dx >= dy:  # stack the row vertically along the left edge
            w = s / dy if dy else 0
            cy = y
            for r in row:
                h = r / w if w else 0
                out.append((x, cy, w, h))
                cy += h
            return out, x + w, y, dx - w, dy
        h = s / dx if dx else 0
        cx = x
        for r in row:
            w = r / h if h else 0
            out.append((cx, y, w, h))
            cx += w
        return out, x, y + h, dx, dy - h

    for size in sizes:
        side = min(dx, dy)
        if not row:
            row.append(size)
        elif worst(row + [size], side) <= worst(row, side):
            row.append(size)
        else:
            placed, x, y, dx, dy = flush(row, x, y, dx, dy)
            rects.extend(placed)
            row = [size]
    if row:
        placed, _, _, _, _ = flush(row, x, y, dx, dy)
        rects.extend(placed)
    return rects
