"""Editable native process diagrams for linear, branching and parallel stories."""

from __future__ import annotations

import math

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .audit import contrast_ratio
from .fit import fit_size

W, H, M = 13.333, 7.5, .62
CW = W - 2 * M
LAYOUTS = ("linear", "sequential", "parallel", "converge", "fanout", "stepped")


def _rgb(theme, token: str) -> RGBColor:
    return theme.c(token if token in theme.hexes() else "accent")


def _on_fill(theme, token: str) -> RGBColor:
    fill = _rgb(theme, token)
    choices = [theme.c("ink"), theme.c("bg"), RGBColor(0, 0, 0),
               RGBColor(255, 255, 255)]
    return max(choices, key=lambda color: contrast_ratio(tuple(color), tuple(fill)))


def _alt(shape, text: str) -> None:
    c_nv_pr = shape._element.find(".//" + qn("p:cNvPr"))
    if c_nv_pr is not None:
        c_nv_pr.set("descr", text[:250])


def _textbox(slide, x, y, w, h, text, size, color, bold=False,
             align=PP_ALIGN.LEFT, font="Aptos", name="", language="en-US"):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(.04)
    tf.margin_top = tf.margin_bottom = Inches(.02)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run._r.get_or_add_rPr().set("lang", language)
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def _node(slide, theme, style, x, y, w, h, label, detail, index,
          token="tint", name_prefix="Process Node", language="en-US"):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if style.card_radius else MSO_SHAPE.RECTANGLE
    node = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    node.name = f"{name_prefix} {index}"
    if style.card_radius:
        try:
            node.adjustments[0] = min(.35, style.card_radius)
        except (IndexError, ValueError):
            pass
    node.fill.solid()
    node.fill.fore_color.rgb = _rgb(theme, token)
    node.line.color.rgb = _rgb(theme, "ink_soft")
    node.line.width = Pt(.8)
    node.shadow.inherit = False
    _alt(node, f"Step {index}: {label}" + (f". {detail}" if detail else ""))
    on_fill = _on_fill(theme, token)
    pad = .14
    if h < .90:
        combined = str(label) + (f" — {detail}" if detail else "")
        size = fit_size([(combined, 0)], w - 2 * pad, h - .16,
                        max_pt=13.5, min_pt=9.5)
        _textbox(slide, x + pad, y + .08, w - 2 * pad, h - .16,
                 combined, size, on_fill, True, font=theme.font_body,
                 name=f"{node.name} Label", language=language)
        return node
    label_size = fit_size([(str(label), 0)], w - 2 * pad, .42,
                          max_pt=16, min_pt=11)
    _textbox(slide, x + pad, y + .10, w - 2 * pad, .42, label,
             label_size, on_fill, True, font=theme.font_heading,
             name=f"{node.name} Label", language=language)
    if detail:
        detail_size = fit_size([(str(detail), 0)], w - 2 * pad, h - .60,
                               max_pt=12.5, min_pt=9.5)
        _textbox(slide, x + pad, y + .52, w - 2 * pad, max(.24, h - .60),
                 detail, detail_size, on_fill, font=theme.font_body,
                 name=f"{node.name} Detail", language=language)
    return node


def _connector(slide, theme, x1, y1, x2, y2, arrow=True, color="accent2"):
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    connector.line.color.rgb = _rgb(theme, color)
    connector.line.width = Pt(1.6)
    if arrow:
        ln = connector._element.spPr.get_or_add_ln()
        tail = ln.find(qn("a:tailEnd"))
        if tail is None:
            tail = ln.makeelement(qn("a:tailEnd"), {})
            ln.append(tail)
        tail.set("type", "triangle")
        tail.set("w", "sm")
        tail.set("len", "sm")
    return connector


def _clean_steps(steps) -> list[dict]:
    cleaned = []
    for index, item in enumerate(steps or [], 1):
        if isinstance(item, str):
            cleaned.append({"label": item, "detail": "", "lane": index})
        elif isinstance(item, dict):
            cleaned.append({"label": str(item.get("label", f"Step {index}")),
                            "detail": str(item.get("detail", "")),
                            "lane": item.get("lane", index)})
        else:
            cleaned.append({"label": str(item), "detail": "", "lane": index})
    return cleaned


def _linear(slide, theme, style, steps, area, language):
    x, y, w, h = area
    n, gap = len(steps), .34
    node_w = min(2.25, (w - gap * (n - 1)) / n)
    node_h = min(2.15, h * .64)
    total = n * node_w + (n - 1) * gap
    x0, y0 = x + (w - total) / 2, y + (h - node_h) / 2
    for i, step in enumerate(steps):
        nx = x0 + i * (node_w + gap)
        if i:
            _connector(slide, theme, nx - gap + .04, y0 + node_h / 2,
                       nx - .04, y0 + node_h / 2)
        _node(slide, theme, style, nx, y0, node_w, node_h, step["label"],
              step["detail"], i + 1, "tint" if i % 2 == 0 else "tint2",
              language=language)


def _sequential(slide, theme, style, steps, area, language):
    x, y, w, h = area
    n = len(steps)
    gap = min(.20, h / (n * 2.4))
    node_h = min(.72, (h - gap * (n - 1)) / n)
    nx, nw = x + 1.15, w - 1.30
    total = n * node_h + (n - 1) * gap
    y0 = y + (h - total) / 2
    for i, step in enumerate(steps):
        ny = y0 + i * (node_h + gap)
        if i:
            _connector(slide, theme, nx + nw / 2, ny - gap + .02,
                       nx + nw / 2, ny - .02)
        _node(slide, theme, style, nx, ny, nw, node_h, step["label"],
              step["detail"], i + 1, "tint" if i % 2 == 0 else "tint2",
              language=language)


def _parallel(slide, theme, style, steps, area, language):
    x, y, w, h = area
    lanes = []
    for step in steps:
        if step["lane"] not in lanes:
            lanes.append(step["lane"])
    lanes = lanes[:4]
    groups = [[step for step in steps if step["lane"] == lane] for lane in lanes]
    row_h = min(1.25, h / len(groups))
    y0 = y + (h - len(groups) * row_h) / 2
    for row, group in enumerate(groups):
        ny = y0 + row * row_h
        _textbox(slide, x, ny + row_h / 2 - .20, 1.0, .40, str(lanes[row]), 12,
                 _rgb(theme, "accent"), True, PP_ALIGN.RIGHT, theme.font_mono,
                 f"Process Lane {row + 1}", language)
        gap = .28
        node_w = min(2.35, (w - 1.25 - gap * (len(group) - 1)) / len(group))
        x0 = x + 1.25
        for col, step in enumerate(group):
            nx = x0 + col * (node_w + gap)
            if col:
                _connector(slide, theme, nx - gap + .03, ny + row_h / 2,
                           nx - .03, ny + row_h / 2)
            _node(slide, theme, style, nx, ny, node_w, row_h - .12,
                  step["label"], step["detail"], row * 10 + col + 1,
                  "tint" if row % 2 == 0 else "tint2", "Parallel Node", language)


def _branch(slide, theme, style, steps, area, converging, language):
    x, y, w, h = area
    n = len(steps)
    center_w, center_h = min(3.0, w * .27), min(1.45, h * .34)
    center_x, center_y = x + (w - center_w) / 2, y + (h - center_h) / 2
    side_w, gap = min(3.25, w * .28), .12
    side_h = min(.86, (h - gap * (n - 1)) / n)
    total = n * side_h + (n - 1) * gap
    y0 = center_y + center_h / 2 - total / 2
    for i, step in enumerate(steps):
        ny = y0 + i * (side_h + gap)
        if converging:
            _node(slide, theme, style, x, ny, side_w, side_h, step["label"],
                  step["detail"], i + 1, "tint", "Input Node", language)
            _connector(slide, theme, x + side_w, ny + side_h / 2,
                       center_x, center_y + center_h / 2)
        else:
            sx = x + w - side_w
            _node(slide, theme, style, sx, ny, side_w, side_h, step["label"],
                  step["detail"], i + 1, "tint2", "Output Node", language)
            _connector(slide, theme, center_x + center_w, center_y + center_h / 2,
                       sx, ny + side_h / 2)
    _node(slide, theme, style, center_x, center_y, center_w, center_h,
          "Converge" if converging else "Fan out",
          "One shared outcome" if converging else "Several parallel outcomes",
          1, "accent", "Branch Node", language)


def _edge_toward(cx, cy, width, height, tx, ty):
    dx, dy = tx - cx, ty - cy
    if dx == 0 and dy == 0:
        return cx, cy
    scale = min(width / 2 / abs(dx) if dx else math.inf,
                height / 2 / abs(dy) if dy else math.inf)
    return cx + dx * scale, cy + dy * scale


def _stepped(slide, theme, style, steps, area, language):
    x, y, w, h = area
    cols = min(3, max(2, math.ceil(math.sqrt(len(steps)))))
    rows = math.ceil(len(steps) / cols)
    gap_x, gap_y = min(.55, w * .06), min(.70, h * .14)
    node_w = (w - gap_x * (cols - 1)) / cols
    node_h = min(1.65, (h - gap_y * (rows - 1)) / rows)
    y0 = y + (h - (rows * node_h + (rows - 1) * gap_y)) / 2
    positions = []
    for i, step in enumerate(steps):
        row, col = divmod(i, cols)
        if row % 2:
            col = cols - 1 - col
        nx, ny = x + col * (node_w + gap_x), y0 + row * (node_h + gap_y)
        positions.append((nx, ny))
        _node(slide, theme, style, nx, ny, node_w, node_h, step["label"],
              step["detail"], i + 1, "tint" if i % 2 == 0 else "tint2",
              "Step Node", language)
    for (x1, y1), (x2, y2) in zip(positions, positions[1:]):
        c1 = (x1 + node_w / 2, y1 + node_h / 2)
        c2 = (x2 + node_w / 2, y2 + node_h / 2)
        start = _edge_toward(*c1, node_w, node_h, *c2)
        end = _edge_toward(*c2, node_w, node_h, *c1)
        _connector(slide, theme, *start, *end)


def draw_process(slide, theme, style, steps, layout="linear", language="en-US",
                 area=None) -> list:
    """Draw a native editable process diagram and return its top-level shapes."""
    layout = str(layout or "linear").strip().lower()
    if layout not in LAYOUTS:
        raise ValueError(f"Unknown process layout {layout!r}. Valid: {', '.join(LAYOUTS)}.")
    cleaned = _clean_steps(steps)
    if not 2 <= len(cleaned) <= 8:
        raise ValueError("process needs 2-8 steps.")
    area = tuple(area or (M, 1.75, CW, 5.0))
    if len(area) != 4 or any(not isinstance(v, (int, float)) for v in area):
        raise ValueError("process area must be (x, y, width, height) in inches.")
    x, y, w, h = area
    if x < 0 or y < 0 or w <= 0 or h <= 0 or x + w > W + .01 or y + h > H + .01:
        raise ValueError("process area must stay inside the 16:9 slide.")
    before_count = len(slide.shapes)
    if layout == "linear":
        _linear(slide, theme, style, cleaned, area, language)
    elif layout == "sequential":
        _sequential(slide, theme, style, cleaned, area, language)
    elif layout == "parallel":
        _parallel(slide, theme, style, cleaned, area, language)
    elif layout == "converge":
        _branch(slide, theme, style, cleaned, area, True, language)
    elif layout == "fanout":
        _branch(slide, theme, style, cleaned, area, False, language)
    else:
        _stepped(slide, theme, style, cleaned, area, language)
    return list(slide.shapes)[before_count:]
