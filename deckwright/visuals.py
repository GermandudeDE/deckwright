"""Native, editable visual identities for Deckwright slides.

Themes own color; styles choose how that color behaves.  This module only
writes PowerPoint geometry and DrawingML fills: gradients, blobs, rules,
motifs and cover structures remain editable in PowerPoint.  Raster image
finishing lives in :mod:`deckwright.images`, never here.
"""

from __future__ import annotations

import math

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

W, H, M = 13.333, 7.5, .62
CW = W - 2 * M
DECORATION = "Deckwright Decoration"


def _hex(theme, token: str) -> str:
    return str(getattr(theme, token, token)).lstrip("#").upper()


def _blend(a: str, b: str, amount: float) -> str:
    amount = max(0.0, min(1.0, amount))
    av = [int(a[i:i + 2], 16) for i in (0, 2, 4)]
    bv = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * amount):02X}"
                   for x, y in zip(av, bv))


def _name(shape, label: str):
    shape.name = f"{DECORATION} {label}"
    shape.shadow.inherit = False
    return shape


def _alpha(color, opacity: float):
    """Add OOXML alpha to an ``a:srgbClr`` element (1.0 is opaque)."""
    opacity = max(0.0, min(1.0, opacity))
    for old in color.findall(qn("a:alpha")):
        color.remove(old)
    node = etree.SubElement(color, qn("a:alpha"))
    node.set("val", str(round(opacity * 100000)))


def solid(slide, x, y, w, h, color, *, opacity=1.0,
          shape_type=MSO_SHAPE.RECTANGLE, label="Block", line=None,
          line_width=1.0, rotation=0):
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    if opacity < 1:
        srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        _alpha(srgb, opacity)
    if line:
        shape.line.color.rgb = RGBColor.from_string(line)
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    shape.rotation = rotation
    return _name(shape, label)


def line(slide, x1, y1, x2, y2, color, *, width=1.0, opacity=1.0,
         label="Line"):
    from pptx.enum.shapes import MSO_CONNECTOR
    shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),
                                       Inches(y1), Inches(x2), Inches(y2))
    shape.line.color.rgb = RGBColor.from_string(color)
    shape.line.width = Pt(width)
    if opacity < 1:
        srgb = shape._element.spPr.find(qn("a:ln")).find(qn("a:solidFill")).find(qn("a:srgbClr"))
        _alpha(srgb, opacity)
    return _name(shape, label)


def _gradient_xml(shape, colors, kind: str, angle: float):
    sp_pr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
                "a:pattFill", "a:grpFill"):
        for node in list(sp_pr.findall(qn(tag))):
            sp_pr.remove(node)
    grad = etree.Element(qn("a:gradFill"))
    grad.set("rotWithShape", "1")
    stops = etree.SubElement(grad, qn("a:gsLst"))
    for pos, color, opacity in ((0, colors[0], colors[3]),
                                (48000, colors[1], colors[4]),
                                (100000, colors[2], colors[5])):
        stop = etree.SubElement(stops, qn("a:gs"))
        stop.set("pos", str(pos))
        srgb = etree.SubElement(stop, qn("a:srgbClr"))
        srgb.set("val", color)
        _alpha(srgb, opacity)
    if kind == "radial":
        path = etree.SubElement(grad, qn("a:path"))
        path.set("path", "circle")
        fill = etree.SubElement(path, qn("a:fillToRect"))
        for key in ("l", "t", "r", "b"):
            fill.set(key, "50000")
    else:
        linear = etree.SubElement(grad, qn("a:lin"))
        linear.set("ang", str(round((angle % 360) * 60000)))
        linear.set("scaled", "1")
    # DrawingML order: geometry, fill, line, effects.
    index = 0
    for i, child in enumerate(list(sp_pr)):
        if child.tag in {qn("a:ln"), qn("a:effectLst"), qn("a:scene3d"),
                         qn("a:sp3d"), qn("a:extLst")}:
            index = i
            break
        index = i + 1
    sp_pr.insert(index, grad)


def gradient(slide, x, y, w, h, colors, *, kind="linear", angle=0,
             label="Gradient", shape_type=MSO_SHAPE.RECTANGLE):
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    _gradient_xml(shape, colors, kind, angle)
    shape.line.fill.background()
    return _name(shape, label)


def polygon(slide, points, color, *, opacity=1.0, label="Polygon"):
    points = [(max(0.0, min(W, x)), max(0.0, min(H, y))) for x, y in points]
    scale = Inches(1) / 100
    builder = slide.shapes.build_freeform(points[0][0] * 100,
                                          points[0][1] * 100, scale=scale)
    builder.add_line_segments([(x * 100, y * 100) for x, y in points[1:]],
                              close=True)
    shape = builder.convert_to_shape()
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    if opacity < 1:
        srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        _alpha(srgb, opacity)
    shape.line.fill.background()
    return _name(shape, label)


def blob(slide, cx, cy, rx, ry, colors, *, angle=0, label="Blob"):
    points = []
    for i in range(32):
        t = 2 * math.pi * i / 32
        wobble = 1 + .13 * math.sin(3 * t + .7) + .08 * math.sin(5 * t - .4)
        points.append((cx + rx * wobble * math.cos(t),
                       cy + ry * wobble * math.sin(t)))
    shape = polygon(slide, points, colors[0], label=label)
    _gradient_xml(shape, colors, "linear", angle)
    return shape


def half_dot(slide, cx, cy, radius, color, opacity, *, flip=False):
    points = [(cx, cy)]
    for i in range(13):
        t = math.pi * i / 12
        if flip:
            t = math.pi - t
        points.append((cx + radius * math.cos(t), cy + radius * math.sin(t)))
    return polygon(slide, points, color, opacity=opacity, label="Half Dot")


def _ring(slide, x, y, w, h, color, opacity, *, width=1.2, label="Ring",
          shape_type=MSO_SHAPE.OVAL):
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    shape.fill.background()
    shape.line.color.rgb = RGBColor.from_string(color)
    shape.line.width = Pt(width)
    srgb = shape._element.spPr.find(qn("a:ln")).find(qn("a:solidFill")).find(qn("a:srgbClr"))
    _alpha(srgb, opacity)
    return _name(shape, label)


def _colors(theme, style):
    start = _hex(theme, style.gradient_from)
    end = _hex(theme, style.gradient_to)
    return start, _blend(start, end, .52), end


def _gradient_colors(theme, style, opacity):
    start, mid, end = _colors(theme, style)
    return start, mid, end, opacity, opacity * .92, opacity * .72


def _motif(slide, theme, style, variant: str):
    kind = style.background_motif
    if kind == "none":
        return
    from .reference_visuals import REFERENCE_MOTIFS, apply_reference_motif

    if kind in REFERENCE_MOTIFS:
        return apply_reference_motif(slide, theme, style, variant)

    cover = variant == "cover"
    color = _hex(theme, style.motif_token)
    opacity = style.motif_opacity * (1.45 if cover else .62)
    opacity = min(.46, max(.045, opacity))
    if kind == "grid":
        step = .58 if cover else .72
        columns = math.floor((W - 8.15) / step) + 1
        for x in [8.15 + i * step for i in range(columns)]:
            line(slide, x, 0, x, H, color, width=.65, opacity=opacity,
                 label="Grid Vertical")
        rows = math.floor((H - .35) / step) + 1
        for y in [.35 + i * step for i in range(rows)]:
            line(slide, 7.65, y, W, y, color, width=.65, opacity=opacity,
                 label="Grid Horizontal")
    elif kind == "chevrons":
        # Evil's cover deliberately carries three oversized chevrons.
        for i in range(3):
            x = 7.90 + i * (.85 if cover else .55)
            y = 1.18 + i * .42
            solid(slide, x, y, 3.5 if cover else 2.0,
                  1.25 if cover else .72, color, opacity=opacity,
                  shape_type=MSO_SHAPE.CHEVRON, label="Chevron")
    elif kind == "triangles":
        for i in range(4):
            x = 7.95 + i * 1.0
            y = .55 + (i % 2) * 2.25
            solid(slide, x, y, 2.25 if cover else 1.35,
                  2.0 if cover else 1.25, color, opacity=opacity * .72,
                  shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE,
                  label="Triangle", rotation=180 if i % 2 else 0)
    elif kind == "hexagons":
        for row in range(3):
            for col in range(3):
                x = 8.55 + col * 1.18 + (row % 2) * .58
                y = .72 + row * 1.30
                solid(slide, x, y, 1.12, 1.25, color,
                      opacity=opacity * .34, shape_type=MSO_SHAPE.HEXAGON,
                      label="Hexagon", line=color, line_width=.8)
    elif kind == "circles":
        for i in range(4):
            size = 1.8 + i * .95
            _ring(slide, 10.85 - size / 2, 3.7 - size / 2,
                  size, size, color, opacity * (1 - i * .16),
                  width=1.1 if cover else .7, label="Orbit")
        solid(slide, 10.95, 3.5, .4, .4, color, opacity=opacity * 1.8,
              shape_type=MSO_SHAPE.OVAL, label="Orbit Core")
    elif kind == "diagonal":
        for i in range(6):
            x = 7.4 + i * 1.0
            top = min(W, x + 2.38)
            polygon(slide, [(x, H), (x + .38, H), (top, 0),
                            (max(0, top - .38), 0)], color, opacity=opacity,
                    label="Diagonal Stripe")
    elif kind == "waves":
        for band in range(3):
            points = []
            for i in range(25):
                x = 7.1 + i * .24
                y = 4.15 + band * .52 + .30 * math.sin(i * .58 + band)
                points.append((x, y))
            for i in range(24, -1, -1):
                x = 7.1 + i * .24
                y = 4.32 + band * .52 + .30 * math.sin(i * .58 + band)
                points.append((x, y))
            polygon(slide, points, color, opacity=opacity, label="Wave")
    elif kind == "dots":
        for row in range(5):
            for col in range(5):
                half_dot(slide, 8.55 + col * .78, 1.0 + row * .92,
                         .20 if cover else .14, color, opacity,
                         flip=(row + col) % 2 == 1)
    elif kind == "blocks":
        blocks = [(8.25, .55, 2.15, 1.15), (10.55, .55, 2.15, 2.45),
                  (8.25, 1.85, 2.15, 1.15), (10.55, 3.15, 2.15, 1.15),
                  (8.25, 3.15, 2.15, 2.55)]
        for i, (x, y, w, h) in enumerate(blocks):
            solid(slide, x, y, w, h, color,
                  opacity=opacity * (.9 if i in (1, 4) else .42),
                  label="Geometric Block")


def apply_background(slide, theme, style, variant="content") -> None:
    """Paint a style's native gradient and geometric motif behind content."""
    if style.name == "classic" and style.gradient_kind == "none" \
            and style.background_motif == "none":
        return
    cover = variant == "cover"
    if style.gradient_kind == "blob":
        if cover:
            blob(slide, 10.0, 3.85, 3.25, 3.55,
                 _gradient_colors(theme, style, .88), angle=style.gradient_angle,
                 label="Blob Gradient")
            blob(slide, 11.6, 6.15, 1.65, 1.30,
                 _gradient_colors(theme, style, .46), angle=style.gradient_angle + 35,
                 label="Blob Gradient Echo")
        else:
            blob(slide, 11.7, 6.2, 1.55, 1.25,
                 _gradient_colors(theme, style, .20), angle=style.gradient_angle,
                 label="Blob Gradient Corner")
    elif style.gradient_kind in {"linear", "radial"}:
        opacity = .27 if cover else .13
        gradient(slide, 0, 0, W, H,
                 _gradient_colors(theme, style, opacity),
                 kind=style.gradient_kind, angle=style.gradient_angle,
                 label=f"{style.gradient_kind.title()} Gradient")
    # Reference covers own their complete motif. Painting the content motif
    # again here duplicates geometry and lets valid overrides explode the
    # cover shape budget; content slides still use the configured motif.
    from .reference_visuals import REFERENCE_LAYOUTS
    if not (cover and style.cover_layout in REFERENCE_LAYOUTS):
        _motif(slide, theme, style, variant)


def cover_structure(slide, theme, style) -> None:
    """Add the structural geometry that distinguishes non-classic covers."""
    layout = style.cover_layout
    from .reference_visuals import REFERENCE_LAYOUTS, apply_reference_cover

    if layout in REFERENCE_LAYOUTS:
        return apply_reference_cover(slide, theme, style)

    if layout in {"classic", "minimal"}:
        if layout == "minimal":
            solid(slide, M, .74, .58, .07, _hex(theme, "accent"),
                  label="Minimal Marker")
        return
    accent, alt = _hex(theme, "accent"), _hex(theme, "accent2")
    if layout == "split":
        gradient(slide, 8.25, 0, W - 8.25, H,
                 (alt, alt, _hex(theme, "bg_alt"), .94, .88, .76),
                 kind="linear", angle=90, label="Split Field")
        solid(slide, 8.08, 0, .17, H, accent, label="Split Seam")
    elif layout == "poster":
        solid(slide, 8.52, 0, W - 8.52, H, _hex(theme, "bg_alt"), opacity=.40,
              label="Poster Field")
        solid(slide, 8.52, 5.92, W - 8.52, .18, accent, label="Poster Bar")
        solid(slide, 8.52, 6.22, 3.15, .18, alt, label="Poster Bar")
        solid(slide, 8.52, 6.52, 1.48, .18, accent, label="Poster Bar")
    elif layout == "diagonal":
        polygon(slide, [(7.65, H), (9.15, H), (W, 1.0), (W, 0),
                        (11.45, 0)], alt, opacity=.20, label="Diagonal Field")
        line(slide, 8.0, H, W, .25, accent, width=3.0, opacity=.72,
             label="Diagonal Edge")
    elif layout == "spotlight":
        gradient(slide, 7.35, .45, 5.55, 6.6,
                 (accent, _blend(accent, alt, .5), alt, .42, .22, .06),
                 kind="radial", label="Spotlight Bloom", shape_type=MSO_SHAPE.OVAL)
        _ring(slide, 8.05, 1.15, 4.15, 4.15, accent, .28,
              width=1.0, label="Spotlight Orbit")
    elif layout == "frame":
        _ring(slide, .34, .34, W - .68, H - .68, accent, .68,
              shape_type=MSO_SHAPE.RECTANGLE,
              width=1.6, label="Cover Frame")
        _ring(slide, .48, .48, W - .96, H - .96, alt, .26,
              shape_type=MSO_SHAPE.RECTANGLE,
              width=.7, label="Cover Inner Frame")
        for x, y in ((.34, .34), (W - .78, .34), (.34, H - .78),
                     (W - .78, H - .78)):
            solid(slide, x, y, .44, .44, accent, label="Frame Corner")
    elif layout == "centered":
        _ring(slide, 4.42, 1.22, 4.5, 4.5, accent, .18,
              width=1.0, label="Centered Halo")
        solid(slide, M, 6.46, 1.05, .08, accent, label="Centered Rule")
        solid(slide, W - M - 1.05, 6.46, 1.05, .08, alt,
              label="Centered Rule")


def cover_geometry(style, *, has_image=False, image_style="side") -> dict:
    """Return safe text geometry for each cover composition."""
    layout = style.cover_layout
    from .reference_visuals import REFERENCE_LAYOUTS, reference_cover_geometry

    if layout in REFERENCE_LAYOUTS:
        return reference_cover_geometry(style, has_image=has_image,
                                        image_style=image_style)

    if layout == "classic":
        return {"x": M, "y": 2.35, "w": CW - 1.0, "h": 2.25,
                "align": style.cover_align, "rule_w": style.cover_rule_w}
    if layout == "minimal":
        if style.cover_align == "center":
            return {"x": M, "y": 2.05, "w": CW, "h": 2.35,
                    "align": "center", "rule_w": style.cover_rule_w}
        return {"x": M + .12, "y": 2.05, "w": 8.7 if has_image else 10.8,
                "h": 2.35, "align": "left", "rule_w": style.cover_rule_w}
    if layout == "split":
        return {"x": M + .12, "y": 1.82, "w": 6.75, "h": 2.65,
                "align": "left", "rule_w": 1.15}
    if layout == "poster":
        return {"x": M, "y": 1.38, "w": 7.55, "h": 3.25,
                "align": "left", "rule_w": 1.65}
    if layout == "diagonal":
        return {"x": M + .10, "y": 1.92, "w": 7.15, "h": 2.7,
                "align": "left", "rule_w": 1.28}
    if layout == "spotlight":
        if style.cover_align == "center":
            return {"x": M, "y": 1.90, "w": CW, "h": 2.75,
                    "align": "center", "rule_w": style.cover_rule_w}
        return {"x": M + .10, "y": 1.90, "w": 7.35, "h": 2.75,
                "align": "left", "rule_w": style.cover_rule_w}
    if layout == "frame":
        return {"x": 1.28, "y": 2.0, "w": W - 2.56, "h": 2.6,
                "align": "center", "rule_w": 1.0}
    return {"x": 1.45, "y": 2.02, "w": W - 2.9, "h": 2.6,
            "align": "center", "rule_w": 1.0}


def cover_text_ground(slide, theme, style, geometry, *, enabled=True, bottom=None) -> None:
    """Keep reference-cover typography readable over dense native artwork."""
    if not enabled:
        return
    from .reference_visuals import REFERENCE_LAYOUTS

    if style.cover_layout not in REFERENCE_LAYOUTS:
        return
    x, y = geometry["x"] - .22, geometry["y"] - .18
    w = geometry["w"] + .44
    h = max(.5, min(H, H if bottom is None else bottom) - y)
    solid(slide, x, y, w, h, _hex(theme, "bg"), opacity=1.0,
          label="Cover Text Ground")
