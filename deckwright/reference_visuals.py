"""Reference-derived native visual treatments for Deckwright.

The dense Style Flex looks are translated into compound DrawingML geometry:
one editable autoshape can carry many closed paths, avoiding hundreds of
separate objects while keeping every motif native and selectable.
"""

from __future__ import annotations

from dataclasses import replace
import math

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches

from . import visuals as v

REFERENCE_MOTIFS = {
    "targets", "markup", "columns", "primary", "repeat", "sunburst",
    "starburst", "routes", "confetti", "speedlines", "dotmatrix", "glitch",
    "fireworks",
}
REFERENCE_LAYOUTS = {
    "masthead", "asymmetric", "brutalist", "markup", "synthwave", "data",
    "broadsheet", "bauhaus", "blueprint", "repeat", "deco", "overprint",
    "starburst", "code", "negative", "route", "taxonomy", "stat", "maximal",
    "warp", "spreadsheet", "chrome", "glitch", "fireworks",
}




def _clip_polygon(poly, left=0.0, top=0.0, right=None, bottom=None):
    right = v.W if right is None else right
    bottom = v.H if bottom is None else bottom
    points = list(poly)
    for axis, boundary, keep_greater in ((0, left, True), (0, right, False),
                                         (1, top, True), (1, bottom, False)):
        if not points:
            break
        output = []
        previous = points[-1]
        previous_inside = previous[axis] >= boundary if keep_greater else previous[axis] <= boundary
        for current in points:
            current_inside = current[axis] >= boundary if keep_greater else current[axis] <= boundary
            if current_inside != previous_inside:
                delta = current[axis] - previous[axis]
                ratio = (boundary - previous[axis]) / delta if delta else 0
                intersection = [previous[0] + (current[0] - previous[0]) * ratio,
                                previous[1] + (current[1] - previous[1]) * ratio]
                intersection[axis] = boundary
                output.append(tuple(intersection))
            if current_inside:
                output.append(current)
            previous, previous_inside = current, current_inside
        points = output
    return points

def compound_polygons(slide, polygons, color, *, opacity=1.0, label="Compound"):
    """Emit one native autoshape with many closed custom-geometry paths."""
    polygons = [clipped for poly in polygons if len(poly) >= 3
                for clipped in [_clip_polygon(poly)] if len(clipped) >= 3]
    if not polygons:
        return None
    xs = [p[0] for poly in polygons for p in poly]
    ys = [p[1] for poly in polygons for p in poly]
    left, top = min(xs), min(ys)
    width, height = max(xs) - left, max(ys) - top
    if width <= 0 or height <= 0:
        return None
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top),
                                   Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color.lstrip("#").upper())
    if opacity < 1:
        srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        v._alpha(srgb, opacity)
    shape.line.fill.background()
    sp_pr = shape._element.spPr
    old = sp_pr.find(qn("a:prstGeom"))
    index = list(sp_pr).index(old) if old is not None else 1
    if old is not None:
        sp_pr.remove(old)
    custom = etree.Element(qn("a:custGeom"))
    for tag in ("a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"):
        etree.SubElement(custom, qn(tag))
    rect = etree.SubElement(custom, qn("a:rect"))
    for key in ("l", "t", "r", "b"):
        rect.set(key, "0")
    paths = etree.SubElement(custom, qn("a:pathLst"))

    def point(x, y):
        return (round((x - left) / width * 100000),
                round((y - top) / height * 100000))

    for poly in polygons:
        path = etree.SubElement(paths, qn("a:path"))
        path.set("w", "100000")
        path.set("h", "100000")
        x, y = point(*poly[0])
        move = etree.SubElement(path, qn("a:moveTo"))
        etree.SubElement(move, qn("a:pt"), x=str(x), y=str(y))
        for px, py in poly[1:]:
            x, y = point(px, py)
            line = etree.SubElement(path, qn("a:lnTo"))
            etree.SubElement(line, qn("a:pt"), x=str(x), y=str(y))
        etree.SubElement(path, qn("a:close"))
    sp_pr.insert(index, custom)
    return v._name(shape, label)


def _circle(cx, cy, radius, steps=14):
    return [(cx + radius * math.cos(2 * math.pi * i / steps),
             cy + radius * math.sin(2 * math.pi * i / steps)) for i in range(steps)]


def _rect(x, y, w, h):
    return [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]


def _segment(x1, y1, x2, y2, width):
    length = math.hypot(x2 - x1, y2 - y1) or 1
    nx, ny = -(y2 - y1) / length * width / 2, (x2 - x1) / length * width / 2
    return [(x1 + nx, y1 + ny), (x2 + nx, y2 + ny),
            (x2 - nx, y2 - ny), (x1 - nx, y1 - ny)]


def _ray(cx, cy, inner, outer, angle, width):
    return _segment(cx + inner * math.cos(angle), cy + inner * math.sin(angle),
                    cx + outer * math.cos(angle), cy + outer * math.sin(angle), width)


def _star(cx, cy, inner, outer, points=32):
    out = []
    for i in range(points * 2):
        radius = outer if i % 2 == 0 else inner
        angle = math.pi * i / points
        out.append((cx + radius * math.cos(angle), cy + radius * math.sin(angle)))
    return out


def _palette(theme):
    return [str(color).lstrip("#").upper()
            for color in (theme.accent, theme.accent2, *theme.chart_palette)]


def apply_reference_motif(slide, theme, style, variant="content"):
    kind = style.background_motif
    cover = variant == "cover"
    opacity = min(.46, max(.045, style.motif_opacity * (1.45 if cover else .62)))
    color = v._hex(theme, style.motif_token)
    x0, x1 = (0.0, v.W) if cover else (7.55, v.W)
    y0, y1 = (0.0, v.H) if cover else (.45, 7.0)
    cx, cy = (10.4, 3.7) if cover else (10.45, 3.65)

    if kind == "targets":
        for i in range(3):
            size = 1.25 + i * .82
            v._ring(slide, cx - size / 2, cy - size / 2, size, size,
                    color, opacity * (1 - i * .18), label="Target Ring")
        v.solid(slide, cx - .16, cy - .16, .32, .32, color,
                opacity=opacity * 1.6, shape_type=MSO_SHAPE.OVAL, label="Target Core")
    elif kind == "markup":
        polys = [_segment(x0 + .2, 1.2, x1 - .3, 1.05, .07),
                 _segment(x0 + .4, 5.9, x1 - .7, 6.08, .05),
                 _rect(x1 - 1.3, 2.4, .85, .18)]
        compound_polygons(slide, polys, color, opacity=opacity, label="Markup Strikes")
    elif kind == "columns":
        polys = []
        for i in range(4):
            x = x0 + i * (x1 - x0) / 4
            polys.append(_rect(x, y0, (x1 - x0) / 4 - .06, y1 - y0))
        compound_polygons(slide, polys, color, opacity=opacity * .42, label="Columns")
    elif kind == "primary":
        compound_polygons(slide, [_circle(cx, cy - .7, .7)], color,
                          opacity=opacity, label="Primary Circle")
        compound_polygons(slide, [_rect(cx - 1.25, cy + .2, 1.15, 1.15)], color,
                          opacity=opacity * .72, label="Primary Square")
        compound_polygons(slide, [[(cx + .45, cy + 1.35), (cx + 1.55, cy + 1.35),
                                   (cx + 1.0, cy + .25)]], color,
                          opacity=opacity * .88, label="Primary Triangle")
    elif kind == "repeat":
        for i in range(5):
            inset = i * .28
            v._ring(slide, x0 + inset, .7 + inset, x1 - x0 - 2 * inset,
                    5.9 - 2 * inset, color, opacity * (1 - i * .13),
                    shape_type=MSO_SHAPE.RECTANGLE, label="Echo Frame")
    elif kind == "sunburst":
        polys = [_ray(cx, cy, .35, 4.6, 2 * math.pi * i / 28, .055)
                 for i in range(28)]
        compound_polygons(slide, polys, color, opacity=opacity, label="Sunburst Rays")
    elif kind == "starburst":
        compound_polygons(slide, [_star(cx, cy, 1.15, 2.35, 18)], color,
                          opacity=opacity, label="Starburst")
    elif kind == "routes":
        polys = []
        for i in range(4):
            y = y0 + .55 + i * 1.25
            xs = [x0 + .1, x0 + 1.2, x0 + 2.0, x1 - .2]
            for a, b in zip(xs, xs[1:]):
                polys.append(_segment(a, y + .2 * math.sin(i + a), b,
                                      y + .2 * math.cos(i + b), .09))
            for x in xs[1:-1]:
                polys.append(_circle(x, y, .12, 10))
        compound_polygons(slide, polys, color, opacity=opacity, label="Route Network")
    elif kind == "confetti":
        colors = _palette(theme)
        buckets = [[] for _ in range(5)]
        for i in range(70):
            x = x0 + ((i * 37) % 101) / 101 * (x1 - x0)
            y = y0 + ((i * 61) % 103) / 103 * (y1 - y0)
            angle = (i * 29) % 180
            w, h = .07 + (i % 4) * .025, .16 + (i % 3) * .035
            buckets[i % 5].append(_rect(x, y, w, h))
        for i, polys in enumerate(buckets):
            compound_polygons(slide, polys, colors[i], opacity=opacity,
                              label=f"Confetti {i + 1}")
    elif kind == "speedlines":
        for bucket in range(2):
            polys = [_ray(cx, cy, .15 + (i % 5) * .08, 7.8,
                          bucket * math.pi + 2 * math.pi * i / 46,
                          .018 + (i % 3) * .009) for i in range(46)]
            compound_polygons(slide, polys, color, opacity=opacity * (.8 if bucket == 0 else .45),
                              label=f"Speed Lines {bucket + 1}")
    elif kind == "dotmatrix":
        polys = []
        cols, rows = 22, 12
        for row in range(rows):
            for col in range(cols):
                x = x0 + .15 + col * (x1 - x0 - .3) / (cols - 1)
                y = y0 + .2 + row * (y1 - y0 - .4) / (rows - 1)
                radius = .025 + ((row * 7 + col * 3) % 4) * .009
                polys.append(_circle(x, y, radius, 8))
        compound_polygons(slide, polys, color, opacity=opacity, label="Dot Matrix")
    elif kind == "glitch":
        colors = [theme.accent2, theme.accent, theme.ink]
        for i, paint in enumerate(colors):
            polys = [_rect(x0 + .1 + (i * .17), y0 + .7 + j * .61,
                           (x1 - x0) * (.55 + ((j + i) % 3) * .14),
                           .07 + (j % 2) * .035) for j in range(8)]
            compound_polygons(slide, polys, paint, opacity=opacity * (.8 - i * .15),
                              label=f"Glitch Bars {i + 1}")
    elif kind == "fireworks":
        colors = _palette(theme)
        for i in range(5):
            bx = x0 + (i + .5) * (x1 - x0) / 5
            by = y0 + (.28 + (i % 3) * .22) * (y1 - y0)
            polys = [_ray(bx, by, .12, .65 + (i % 3) * .25,
                          2 * math.pi * j / 22, .028) for j in range(22)]
            polys.append(_circle(bx, by, .08, 10))
            compound_polygons(slide, polys, colors[i], opacity=opacity,
                              label=f"Firework Burst {i + 1}")


def apply_reference_cover(slide, theme, style):
    layout = style.cover_layout
    accent, alt = v._hex(theme, "accent"), v._hex(theme, "accent2")
    bg, ink = v._hex(theme, "bg"), v._hex(theme, "ink")
    colors = _palette(theme)

    if layout == "masthead":
        for y in (.42, 6.92):
            v.solid(slide, .42, y, v.W - .84, .07, ink, label="Masthead Rule")
        for i in range(3):
            size = 1.45 + i * .9
            v._ring(slide, 10.55 - size / 2, 3.55 - size / 2, size, size,
                    colors[i], .78 - i * .14, width=2.2, label="Masthead Target")
        v.solid(slide, 10.37, 3.37, .36, .36, colors[1],
                shape_type=MSO_SHAPE.OVAL, label="Masthead Core")
    elif layout == "asymmetric":
        v.solid(slide, 8.35, 0, 4.95, 4.95, accent,
                shape_type=MSO_SHAPE.OVAL, label="Asymmetric Circle")
        polys = [_segment(.6 + i * 1.28, .55, .6 + i * 1.28, 6.95, .018)
                 for i in range(6)]
        polys += [_segment(.55, .8 + i * 1.35, 7.9, .8 + i * 1.35, .018)
                  for i in range(5)]
        compound_polygons(slide, polys, v._hex(theme, "ink_soft"), opacity=.20,
                          label="Swiss Grid")
    elif layout == "brutalist":
        v.solid(slide, 8.0, 1.18, 4.35, 4.65, ink, label="Brutal Shadow")
        v.solid(slide, 7.68, .88, 4.35, 4.65, bg, line=ink, line_width=3.2,
                label="Brutal Panel")
        v.solid(slide, 10.85, 2.15, 2.05, 1.55, alt, line=ink, line_width=3.2,
                rotation=-8, label="Brutal Offset Box")
        v.solid(slide, 8.25, 4.82, 2.8, .36, ink, label="Brutal Bar")
    elif layout == "markup":
        polys = [_segment(7.7, 1.25, 12.55, 1.08, .09),
                 _segment(8.05, 5.98, 12.25, 6.10, .07),
                 _rect(11.35, 2.35, 1.05, .22)]
        compound_polygons(slide, polys, accent, opacity=.82, label="Red Pen Marks")
        v.line(slide, 7.9, 3.0, 12.35, 3.0, accent, width=2.2,
               opacity=.55, label="Red Pen Divider")
    elif layout == "synthwave":
        v.gradient(slide, 8.05, .62, 4.55, 4.55,
                   (accent, v._blend(accent, alt, .5), alt, .96, .88, .72),
                   kind="linear", angle=90, label="Synthwave Sun",
                   shape_type=MSO_SHAPE.OVAL)
        horizon = 4.75
        v.line(slide, 7.2, horizon, v.W, horizon, alt, width=2.2,
               opacity=.85, label="Synthwave Horizon")
        polys = [_segment(6.7 + i * .55, horizon, min(v.W, 4.2 + i * .92), v.H, .025)
                 for i in range(11)]
        polys += [_segment(6.5, horizon + .35 + i * .43, v.W,
                           horizon + .35 + i * .43, .022) for i in range(5)]
        compound_polygons(slide, polys, accent, opacity=.38, label="Synthwave Grid")
    elif layout == "data":
        heights = [1.2, 2.0, 1.55, 3.15, 2.35]
        muted, highlight = [], []
        for i, height in enumerate(heights):
            target = highlight if i == 3 else muted
            target.append(_rect(8.0 + i * .82, 5.75 - height, .56, height))
        muted.append(_segment(7.8, 5.78, 12.55, 5.78, .035))
        compound_polygons(slide, muted, v._blend(bg, ink, .22), opacity=.82,
                          label="Data Bars")
        compound_polygons(slide, highlight, accent, opacity=.96, label="Data Highlight")
    elif layout == "broadsheet":
        for y in (.62, 1.02, 6.42, 6.82):
            v.line(slide, .55, y, v.W - .55, y, ink, width=1.5 if y in (1.02, 6.42) else .6,
                   label="Broadsheet Rule")
        for x in (8.15, 9.55, 10.95):
            v.line(slide, x, 1.28, x, 6.12, ink, width=.6, opacity=.42,
                   label="Broadsheet Column")
        v.solid(slide, 8.15, 1.35, 4.55, .62, accent, label="Broadsheet Banner")
    elif layout == "bauhaus":
        v.solid(slide, 8.15, .9, 2.25, 2.25, accent,
                shape_type=MSO_SHAPE.OVAL, label="Bauhaus Circle")
        v.solid(slide, 10.65, 1.15, 2.15, 2.15, alt,
                label="Bauhaus Square")
        v.solid(slide, 8.45, 4.25, 2.25, 2.0, colors[2],
                shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE, rotation=180,
                label="Bauhaus Triangle")
        v.solid(slide, 10.85, 4.45, 1.75, 1.75, ink,
                shape_type=MSO_SHAPE.OVAL, label="Bauhaus Dot")
    elif layout == "blueprint":
        v._ring(slide, .36, .36, v.W - .72, v.H - .72, accent, .55,
                shape_type=MSO_SHAPE.RECTANGLE, width=1.2, label="Blueprint Frame")
        boxes = [(8.0, 1.1, 1.65, 1.0), (10.25, 2.05, 2.15, 1.35),
                 (8.45, 4.65, 2.4, 1.1)]
        for i, (x, y, w, h) in enumerate(boxes):
            v.solid(slide, x, y, w, h, bg, opacity=.35, line=accent,
                    line_width=1.2, label=f"Blueprint Box {i + 1}")
        for a, b in (((8.85, 2.1), (10.25, 2.72)), ((10.25, 3.4), (9.65, 4.65)),
                     ((8.85, 2.1), (9.65, 4.65))):
            v.line(slide, *a, *b, alt, width=1.4, opacity=.82,
                   label="Blueprint Connector")
    elif layout == "repeat":
        for i in range(5):
            inset = .45 + i * .42
            v._ring(slide, inset, .55 + i * .24, v.W - 2 * inset,
                    v.H - 1.1 - i * .48, colors[i % len(colors)],
                    .56 - i * .07, shape_type=MSO_SHAPE.RECTANGLE,
                    width=1.4, label="Encore Echo")
    elif layout == "deco":
        v._ring(slide, .34, .34, v.W - .68, v.H - .68, accent, .86,
                shape_type=MSO_SHAPE.RECTANGLE, width=2.0, label="Deco Outer Frame")
        v._ring(slide, .52, .52, v.W - 1.04, v.H - 1.04, accent, .52,
                shape_type=MSO_SHAPE.RECTANGLE, width=.9, label="Deco Inner Frame")
        polys = [_ray(6.67, 3.75, .3, 6.4, 2 * math.pi * i / 32, .045)
                 for i in range(32)]
        compound_polygons(slide, polys, accent, opacity=.34, label="Deco Sunburst")
    elif layout == "overprint":
        for i, (x, y, paint) in enumerate(((7.45, 1.0, accent), (9.1, 2.25, alt),
                                           (8.2, 3.85, colors[2]))):
            v.solid(slide, x, y, 3.35, 3.35, paint, opacity=.34,
                    shape_type=MSO_SHAPE.OVAL, label=f"Overprint Circle {i + 1}")
        v.solid(slide, 7.85, 2.72, 2.7, .22, accent, opacity=.45,
                label="Overprint Register Mark")
    elif layout == "starburst":
        compound_polygons(slide, [_star(10.35, 3.55, 1.25, 2.75, 20)], alt,
                          opacity=.94, label="Cover Starburst")
        v.solid(slide, 8.15, 2.55, 3.45, 1.75, bg, line=ink, line_width=3,
                rotation=-4, label="Starburst Panel")
        v.solid(slide, 8.55, 4.65, 3.0, .32, ink, label="Starburst Shadow")
    elif layout == "code":
        v.solid(slide, 7.75, 1.0, 4.95, 4.95, v._hex(theme, "bg_alt"),
                line=accent, line_width=1.5, label="Code Window")
        for i, paint in enumerate(colors[1:4]):
            v.solid(slide, 8.05 + i * .35, 1.28, .18, .18, paint,
                    shape_type=MSO_SHAPE.OVAL, label="Code Status Light")
        code_lines = [[], []]
        for i in range(6):
            code_lines[i % 2].append(_rect(8.1, 2.05 + i * .52,
                                          3.6 - (i % 3) * .55, .10))
        compound_polygons(slide, code_lines[0], alt, opacity=.62,
                          label="Code Lines Alt")
        compound_polygons(slide, code_lines[1], accent, opacity=.62,
                          label="Code Lines Accent")
    elif layout == "negative":
        v.solid(slide, 9.0, 1.55, 3.0, 3.0, accent,
                shape_type=MSO_SHAPE.OVAL, label="Negative Space Circle")
    elif layout == "route":
        routes = [((7.8, 5.75), (9.0, 4.7), (10.1, 4.95), (12.35, 2.25)),
                  ((7.8, 2.0), (9.25, 2.6), (10.55, 1.75), (12.35, 3.85))]
        for i, points in enumerate(routes):
            paint = accent if i == 0 else alt
            polys = [_segment(*a, *b, .16 if i == 0 else .10)
                     for a, b in zip(points, points[1:])]
            polys.extend(_circle(x, y, .12, 12) for x, y in points[1:-1])
            compound_polygons(slide, polys, paint, opacity=.84,
                              label=f"Cover Route {i + 1}")
    elif layout == "taxonomy":
        paints = [accent, alt, *colors[2:4]]
        for i, paint in enumerate(paints):
            x = 7.75 + i * 1.23
            v.solid(slide, x, 1.05 + (i % 2) * .48, 1.05, 4.95 - (i % 2) * .48,
                    paint, opacity=.88, label=f"Taxonomy Column {i + 1}")
    elif layout == "stat":
        numeral = [_rect(10.15, 1.15, .72, 4.65),
                   [(9.35, 1.75), (10.5, .75), (10.5, 2.0), (9.35, 2.55)],
                   _rect(9.25, 5.55, 2.55, .55)]
        compound_polygons(slide, numeral, accent, opacity=.96, label="Giant Index One")
        v.solid(slide, 11.45, 4.95, 1.15, .34, alt, label="Index Accent")
    elif layout == "maximal":
        polys = [_ray(6.67, 3.75, .4, 8.0, 2 * math.pi * i / 36, .07)
                 for i in range(36)]
        compound_polygons(slide, polys, accent, opacity=.42, label="Maximal Rays")
        apply_reference_motif(slide, theme, replace(
            style, background_motif="confetti",
            motif_opacity=max(.22, style.motif_opacity)), "cover")
    elif layout == "warp":
        v.solid(slide, 6.5, 3.5, .34, .34, bg, shape_type=MSO_SHAPE.OVAL,
                label="Warp Vanishing Point")
        apply_reference_motif(slide, theme, replace(
            style, background_motif="speedlines",
            motif_opacity=max(.18, style.motif_opacity)), "cover")
    elif layout == "spreadsheet":
        polys = [_rect(7.25 + i * .66, .65, .025, 6.2) for i in range(9)]
        polys += [_rect(7.1, .85 + i * .78, v.W - 7.65, .025) for i in range(8)]
        compound_polygons(slide, polys, accent, opacity=.25, label="Spreadsheet Grid")
    elif layout == "chrome":
        for i in range(4):
            size = 4.9 - i * .78
            x, y = 10.35 - size / 2, 3.55 - size / 2
            v.gradient(slide, x, y, size, size,
                       (accent, v._blend(accent, alt, .5), colors[2], .88, .52, .24),
                       kind="linear", angle=25 + i * 35,
                       shape_type=MSO_SHAPE.OVAL, label=f"Chrome Orbit {i + 1}")
        v.solid(slide, 9.95, 3.15, .8, .8, bg, shape_type=MSO_SHAPE.OVAL,
                label="Chrome Core")
    elif layout == "glitch":
        polys = [_rect(7.4 + (j % 2) * .28, 1.0 + j * .72,
                       min(4.4, v.W - 7.4 - (j % 2) * .28), .08 + (j % 2) * .04)
                 for j in range(8)]
        compound_polygons(slide, polys, alt, opacity=.34, label="Glitch Cover Bars")
        v.solid(slide, 8.0, 5.98, 4.25, .24, accent, opacity=.68,
                label="Glitch Block")
    elif layout == "fireworks":
        apply_reference_motif(slide, theme, replace(
            style, background_motif="fireworks",
            motif_opacity=max(.22, style.motif_opacity)), "cover")



def reference_cover_geometry(style, *, has_image=False, image_style="side"):
    if has_image:
        return {"x": .78, "y": 1.82, "w": 6.75, "h": 3.8,
                "align": "left", "rule_w": min(1.1, style.cover_rule_w)}
    centered = {"overprint", "fireworks",
                "synthwave", "warp", "repeat", "deco"}
    if style.cover_layout in centered:
        return {"x": 1.05, "y": 1.92, "w": v.W - 2.1, "h": 3.8,
                "align": "center", "rule_w": style.cover_rule_w}
    return {"x": .76, "y": 1.82, "w": 7.25, "h": 3.8,
            "align": "left", "rule_w": style.cover_rule_w}
