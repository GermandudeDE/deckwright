"""Graphic/poster concept layouts built as editable PowerPoint geometry.

A concept layout owns its decorations and any special text/content shapes.
Ordinary role text is represented by ``Rect`` regions for the compiler to
fill; shapes the layout creates itself are listed in ``LayoutPlan.names`` so
those roles are not drawn twice.
"""

from __future__ import annotations

import copy
import hashlib
import importlib
import inspect
import math
import random
import sys
from dataclasses import fields, is_dataclass
from typing import Any, Mapping, Sequence

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from . import reference_visuals as rv
from .fit import fit_size
from . import visuals as v
from .visual_ir import LayoutPlan, Rect

try:  # The scene module is imported lazily as well so late additions are seen.
    from .procedural_scenes import render_scene
except ImportError:  # pragma: no cover - exercised only by isolated imports.
    render_scene = None


W_FALLBACK, H_FALLBACK = v.W, v.H
W, H = W_FALLBACK, H_FALLBACK


def _slide_size(slide):
    """Read the real presentation size in inches, falling back to 16:9."""
    candidates = []
    if hasattr(slide, "slide_width"):
        candidates.append(slide)
    try:
        candidates.append(slide.part.package.presentation_part.presentation)
    except (AttributeError, TypeError, ValueError):
        pass
    for source in candidates:
        try:
            w = float(source.slide_width) / 914400.0
            h = float(source.slide_height) / 914400.0
        except (AttributeError, TypeError, ValueError):
            continue
        if 5.0 <= w <= 30.0 and 3.0 <= h <= 20.0:
            return round(w, 3), round(h, 3)
    return W_FALLBACK, H_FALLBACK

CONCEPTS = (
    "layered_masthead",
    "asymmetric_bleed",
    "hard_shadow_statement",
    "synthwave_environment",
    "geometric_playground",
    "typographic_echo",
    "art_deco_frame",
    "risograph_overlap",
    "negative_space",
    "comic_callout",
    "extreme_index",
    "maximum_confetti",
    "warp_speed",
    "spreadsheet_noir",
    "chrome_future",
    "system_overload",
    "neon_fireworks",
)
SCENE_CONCEPTS = {
    "synthwave_environment": "grid",
    "maximum_confetti": "confetti",
    "warp_speed": "speedlines",
    "risograph_overlap": "risograph",
    "chrome_future": "sunburst",
    "system_overload": "glitch",
    "neon_fireworks": "fireworks",
}
MAX_DECORATIONS = 18

BASE_W, BASE_H = 13.333, 7.5
MOTIF_RED = "E4322B"      # poster red for the negative-space disc
MOTIF_LIME = "C6FF00"     # cropped index numeral
MOTIF_AMBER = "F2A93B"    # cinematic noir poster light
MOTIF_GOLD = "C8A24A"     # art deco frame and tracked headline
MOTIF_DECO_NIGHT = "0F1720"
MOTIF_CREAM = "F3E7D2"    # risograph paper ground
MOTIF_RISO_PINK = "D43E6A"
MOTIF_RISO_BLUE = "285FA8"
MOTIF_RISO_YELLOW = "EFC24A"

# Concepts that measure their composition in slide fractions rather than the
# legacy 13.333 x 7.5 poster grid.
AREA_RELATIVE_CONCEPTS = frozenset({
    "layered_masthead", "hard_shadow_statement", "typographic_echo",
    "art_deco_frame", "risograph_overlap", "negative_space",
    "comic_callout", "extreme_index", "maximum_confetti",
    "warp_speed", "spreadsheet_noir", "chrome_future", "system_overload",
    "neon_fireworks",
})


def _nf(fx, fy, fw, fh):
    """Legacy-grid slot expressed as slide fractions."""
    return fx * BASE_W, fy * BASE_H, fw * BASE_W, fh * BASE_H


def _box(ctx, fx, fy, fw, fh):
    """Area-relative box in inches for the current slide size."""
    return (fx * ctx.W, fy * ctx.H, fw * ctx.W, fh * ctx.H)


def _point(ctx, fx, fy):
    return fx * ctx.W, fy * ctx.H


_TEXT_KEYS = ("text", "title", "label", "value", "content", "name", "detail")
_ROLE_HINTS = (
    ("kicker", ("kicker", "eyebrow", "overline", "section", "eyebrowtext")),
    ("stat_label", ("statlabel", "stat_label", "unit", "measure", "caption")),
    ("title", ("title", "headline", "heading", "headline_text")),
    ("subtitle", ("subtitle", "deck", "strap", "summary", "detail", "subhead")),
    ("body", ("body", "text", "paragraph", "description", "content", "intro")),
    ("support", ("support", "supporting", "standfirst", "subtext")),
    ("bullets", ("bullet", "items", "list", "steps", "features", "agenda")),
    ("quote", ("quote", "pullquote", "pull_quote", "testimonial")),
    ("attribution", ("attribution", "source", "credit", "author", "byline")),
    ("stat_value", ("stat", "value", "number", "metric", "index", "figure", "kpi")),
    ("callout", ("callout", "badge", "annotation", "note", "tagline", "label")),
    ("data", ("data", "chart", "table", "series", "category", "code")),
    ("footer", ("footer", "footnote", "page", "date", "legal")),
)
_ROLE_SLOT = {
    "eyebrow": "kicker", "headline": "title", "subhead": "subtitle",
    "body": "body", "proof": "data", "annotation": "callout",
    "label": "stat_label", "cta": "footer", "detail": "caption",
    "support": "support", "caption": "caption",
}


def _number(value: Any, default: float) -> float:
    try:
        result = float(value)
    except (TypeError, ValueError):
        return default
    return result if math.isfinite(result) else default


def _clamped(x, y, w, h, width=W, height=H):
    min_w, min_h = 0.02, 0.02
    x = max(0.0, min(width - min_w, _number(x, 0)))
    y = max(0.0, min(height - min_h, _number(y, 0)))
    w = max(min_w, min(_number(w, 1), width - x))
    h = max(min_h, min(_number(h, 1), height - y))
    return x, y, w, h


def _make_rect(x, y, w, h, width=W, height=H):
    """Build ``Rect`` without depending on its exact field-name convention."""
    x, y, w, h = _clamped(x, y, w, h, width, height)
    if is_dataclass(Rect):
        names = [field.name for field in fields(Rect)]
        if ["x", "y", "w", "h"] == names[:4]:
            return Rect(x, y, w, h)
        lowered = {name.lower(): name for name in names}
        if {"left", "top", "width", "height"} <= set(lowered):
            return Rect(**{
                lowered["left"]: x, lowered["top"]: y,
                lowered["width"]: w, lowered["height"]: h,
            })
        if {"left", "top", "right", "bottom"} <= set(lowered):
            return Rect(**{
                lowered["left"]: x, lowered["top"]: y,
                lowered["right"]: x + w, lowered["bottom"]: y + h,
            })
    try:
        return Rect(x, y, w, h)
    except TypeError:
        return Rect(x=x, y=y, w=w, h=h)


def _token(theme: Any, token: str) -> str:
    return v._hex(theme, token)


def _palette(theme: Any) -> list[str]:
    return rv._palette(theme)


def _text_of(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float, bool)):
        return str(value)
    if isinstance(value, Mapping):
        parts = [_text_of(value[key]) for key in _TEXT_KEYS if key in value]
        return " — ".join(part for part in parts if part)
    if isinstance(value, Sequence):
        return " / ".join(_text_of(item) for item in value if item is not None)
    return str(value)


def _items_of(value: Any) -> list[dict]:
    """Normalize documented label/detail item payloads without mutating them."""
    if value is None:
        return []
    if isinstance(value, Mapping):
        if any(key in value for key in ("items", "lines", "columns")):
            return _items_of(value.get("items", value.get("lines", value.get("columns"))))
        return [dict(value)] if any(key in value for key in _TEXT_KEYS) else []
    if isinstance(value, Sequence) and not isinstance(value, str):
        items = []
        for entry in value:
            if isinstance(entry, Mapping):
                items.append(dict(entry))
            elif entry is not None and _text_of(entry):
                items.append({"label": _text_of(entry)})
        return items
    text = _text_of(value)
    return [{"label": text}] if text else []


def _item_text(item: Mapping) -> str:
    label = _text_of(item.get("label", item.get("title", item.get("text", item.get("name", "")))))
    detail = _text_of(item.get("detail", item.get("value", "")))
    if detail and _key(detail) != _key(label):
        return f"{label} — {detail}" if label else detail
    return label or detail


def _normalize_roles(roles: Any) -> dict[str, Any]:
    """Accept a role->text mapping or role records, preserving structured items."""
    if not roles:
        return {}
    if isinstance(roles, Mapping):
        return {str(key): copy.deepcopy(value) for key, value in roles.items()}
    if isinstance(roles, Sequence) and not isinstance(roles, str):
        result: dict[str, Any] = {}
        for item in roles:
            if not isinstance(item, Mapping):
                continue
            key = item.get("role") or item.get("name") or item.get("key")
            if key is None:
                continue
            result[str(key)] = copy.deepcopy(item.get("text", item.get("value", "")))
        return result
    return {}


def _draw_document_items(ctx: _Context, rect, *, limit: int = 4) -> None:
    """Own and draw item lists as readable label/detail chips, never reprs."""
    role = next((name for name in ctx.roles if _slot_key(name) == "bullets"
                 and _items_of(ctx.roles[name])), "")
    if not role:
        return
    items = _items_of(ctx.roles[role])[:limit]
    x, y, w, h = v_safebox(*rect, ctx.W, ctx.H)
    ctx.solid(x, y, w, h, _color(ctx, "bg"), opacity=.94,
              line=_color(ctx, "ink_soft"), line_width=.7,
              label=f"{role.title()} Strip")
    slot = w / max(1, len(items))
    for i, item in enumerate(items):
        text = _item_text(item)
        if not text:
            continue
        size = max(8.5, min(11.5, 11.5 * 15.0 / max(15.0, float(len(text)))))
        ctx.text((x + i * slot + 0.04, y + 0.05, slot - 0.08, h - 0.10), text,
                 role=role, size=size, color="ink", bold=False,
                 align="center", suffix=f"Item {i + 1}")
    ctx.regions[role] = _make_rect(x, y, w, h, ctx.W, ctx.H)


def _key(role: str) -> str:
    return "".join(ch for ch in role.lower() if ch.isalnum())


def _slot_key(role: str) -> str | None:
    normalized = _key(role)
    if normalized in _ROLE_SLOT:
        return _ROLE_SLOT[normalized]
    for slot, hints in _ROLE_HINTS:
        if any(hint in normalized for hint in hints):
            return slot
    return None


def _default_slots() -> dict[str, tuple[float, float, float, float]]:
    return {
        "kicker": (.78, .38, 7.45, .36),
        "title": (.78, 1.02, 7.45, 1.72),
        "subtitle": (.80, 2.90, 7.10, .70),
        "body": (.80, 3.72, 7.05, 2.16),
        "bullets": (.80, 3.72, 7.05, 2.30),
        "quote": (1.05, 2.55, 7.60, 1.55),
        "attribution": (1.05, 4.20, 7.20, .42),
        "stat_value": (8.05, 1.72, 4.42, 2.10),
        "stat_label": (8.12, 3.88, 4.24, .58),
        "callout": (8.10, 4.62, 4.18, 1.22),
        "data": (.80, 4.05, 7.05, 1.92),
        "footer": (.80, 6.94, 11.70, .34),
        "support": (.80, 4.12, 7.05, .40),
        "caption": (.80, 6.28, 7.05, .36),
    }


def _slots_for(concept: str, width=W, height=H) -> dict[str, tuple[float, float, float, float]]:
    slots = _default_slots()
    overrides: dict[str, dict[str, tuple[float, float, float, float]]] = {
        "layered_masthead": {
            "kicker": _nf(.06, .085, .46, .045),
            "title": _nf(.055, .15, .50, .255),
            "subtitle": _nf(.055, .44, .46, .075),
            "support": _nf(.055, .48, .46, .06),
            "body": _nf(.055, .55, .46, .22),
            "caption": _nf(.055, .80, .46, .05),
        },
        "asymmetric_bleed": {
            "title": (.62, 1.00, 6.15, 1.80),
            "subtitle": (.64, 2.94, 5.90, .68),
            "body": (.64, 3.76, 5.85, 2.16),
            "bullets": (.64, 3.76, 5.85, 2.24),
        },
        "hard_shadow_statement": {
            "kicker": _nf(.06, .075, .45, .045),
            "title": _nf(.055, .17, .48, .25),
            "subtitle": _nf(.055, .46, .46, .075),
            "body": _nf(.055, .55, .45, .20),
            "caption": _nf(.61, .70, .35, .055),
        },
        "synthwave_environment": {
            "kicker": (1.15, 1.82, 11.00, .34),
            "title": (1.10, 2.32, 11.14, 1.26),
            "subtitle": (1.22, 3.62, 10.90, .62),
            "body": (2.05, 4.38, 9.20, 1.28),
            "stat_value": (8.55, 5.58, 3.40, .82),
            "stat_label": (8.55, 6.40, 3.40, .40),
        },
        "geometric_playground": {
            "title": (.82, .88, 7.15, 1.52),
            "subtitle": (.84, 2.52, 6.80, .62),
            "body": (.84, 3.44, 6.55, 2.32),
            "bullets": (.84, 3.44, 6.55, 2.42),
        },
        "typographic_echo": {
            "title": _nf(.02, .18, 1.28, .58),
            "kicker": _nf(.04, .055, .48, .045),
            "subtitle": _nf(.04, .79, .48, .075),
            "support": _nf(.04, .88, .48, .055),
            "body": _nf(.04, .875, .48, .06),
            "caption": _nf(.04, .94, .48, .035),
        },
        "art_deco_frame": {
            "kicker": _nf(.09, .055, .82, .04),
            "subtitle": _nf(.09, .105, .82, .045),
            "title": _nf(.02, .65, .96, .185),
            "caption": _nf(.02, .845, .96, .055),
            "body": _nf(.02, .91, .96, .035),
            "quote": _nf(.02, .65, .96, .185),
            "attribution": _nf(.02, .845, .96, .055),
        },
        "risograph_overlap": {
            "kicker": _nf(.06, .055, .55, .04),
            "subtitle": _nf(.06, .10, .60, .05),
            "title": _nf(.06, .50, .88, .36),
            "body": _nf(.06, .865, .88, .12),
            "caption": _nf(.06, .02, .60, .025),
        },
        "negative_space": {
            "kicker": _nf(.07, .50, .42, .05),
            "title": _nf(.07, .64, .56, .20),
            "support": _nf(.07, .615, .50, .04),
            "subtitle": _nf(.07, .845, .46, .05),
            "body": _nf(.07, .90, .50, .05),
            "caption": _nf(.07, .955, .50, .035),
        },
        "comic_callout": {
            "kicker": _nf(.06, .08, .45, .045),
            "title": _nf(.055, .15, .48, .24),
            "subtitle": _nf(.06, .43, .45, .075),
            "body": _nf(.06, .54, .45, .22),
            "callout": _nf(.58, .64, .36, .15),
        },
        "extreme_index": {
            "stat_value": _nf(-.055, .065, .86, .88),
            "title": _nf(.59, .14, .40, .19),
            "subtitle": _nf(.59, .35, .36, .09),
            "body": _nf(.59, .47, .36, .31),
            "stat_label": _nf(.59, .80, .36, .07),
            "support": _nf(.59, .88, .36, .06),
            "kicker": _nf(.59, .065, .36, .05),
        },
        "maximum_confetti": {
            "kicker": _nf(.08, .10, .84, .05),
            "title": _nf(.04, .17, .92, .52),
            "subtitle": _nf(.10, .72, .80, .07),
            "support": _nf(.10, .80, .80, .05),
            "body": _nf(.12, .88, .76, .045),
        },
        "warp_speed": {
            "kicker": _nf(.08, .12, .84, .05),
            "title": _nf(.08, .25, .84, .20),
            "subtitle": _nf(.10, .49, .80, .08),
            "support": _nf(.10, .58, .80, .05),
            "body": _nf(.12, .67, .76, .13),
        },
        "spreadsheet_noir": {
            "kicker": _nf(.07, .08, .44, .05),
            "title": _nf(.07, .18, .50, .22),
            "subtitle": _nf(.07, .44, .46, .07),
            "body": _nf(.07, .54, .44, .22),
            "data": _nf(.57, .34, .36, .22),
            "stat_value": _nf(.56, .14, .38, .15),
            "stat_label": _nf(.56, .56, .38, .06),
            "caption": _nf(.56, .64, .38, .075),
            "callout": _nf(.56, .74, .38, .16),
        },
        "chrome_future": {
            "kicker": _nf(.055, .08, .46, .045),
            "title": _nf(.055, .17, .48, .24),
            "subtitle": _nf(.055, .45, .46, .07),
            "body": _nf(.055, .55, .44, .22),
            "stat_value": _nf(.66, .80, .28, .08),
            "stat_label": _nf(.66, .89, .28, .04),
        },
        "system_overload": {
            "kicker": _nf(.06, .07, .42, .05),
            "title": _nf(.06, .16, .46, .18),
            "subtitle": _nf(.06, .39, .44, .07),
            "body": _nf(.06, .48, .44, .23),
            "data": _nf(.56, .25, .38, .26),
            "callout": _nf(.56, .64, .38, .16),
        },
        "neon_fireworks": {
            "kicker": _nf(.08, .10, .84, .05),
            "title": _nf(.08, .22, .84, .20),
            "subtitle": _nf(.10, .46, .80, .08),
            "support": _nf(.10, .55, .80, .05),
            "body": _nf(.12, .64, .76, .13),
            "stat_value": _nf(.68, .80, .25, .07),
            "stat_label": _nf(.68, .89, .25, .04),
        },
    }
    slots.update(overrides.get(concept, {}))
    if concept in AREA_RELATIVE_CONCEPTS:
        sx, sy = width / BASE_W, height / BASE_H
        slots = {key: (x * sx, y * sy, w * sx, h * sy)
                 for key, (x, y, w, h) in slots.items()}
    for alias, base in _ROLE_SLOT.items():
        slots[alias] = slots[base]
    return slots


class _Context:
    def __init__(self, slide, theme, style, options, seed, roles):
        self.slide = slide
        self.theme = theme
        self.style = style
        self.options = options
        self.seed = seed
        self.roles = roles
        self.W, self.H = _slide_size(slide)
        self.names: dict[str, list[str]] = {}
        self.named_roles: set[str] = set()
        self.regions: dict[str, Rect] = {}
        self.metadata: dict[str, Any] = {}
        self.variants: dict[str, float] = {}
        self.rng = random.Random(
            int.from_bytes(hashlib.sha256(str(seed).encode("utf-8")).digest()[:8], "big")
        )

    def record(self, role: str, shape):
        if shape is None:
            return None
        final = str(shape.name)
        self.names.setdefault(role, []).append(final)
        return final

    def solid(self, x, y, w, h, color, **kwargs):
        box = v_safebox(x, y, w, h, self.W, self.H)
        shape = v.solid(self.slide, *box, color, **kwargs)
        return self.record("decoration", shape)

    def gradient(self, x, y, w, h, colors, **kwargs):
        box = v_safebox(x, y, w, h, self.W, self.H)
        shape = v.gradient(self.slide, *box, colors, **kwargs)
        return self.record("decoration", shape)

    def line(self, x1, y1, x2, y2, color, **kwargs):
        ends = v_safeends(x1, y1, x2, y2, self.W, self.H)
        shape = v.line(self.slide, *ends, color, **kwargs)
        return self.record("decoration", shape)

    def compound(self, polygons, color, **kwargs):
        clipped = [rv._clip_polygon(poly, 0.0, 0.0, self.W, self.H)
                   for poly in polygons]
        shape = rv.compound_polygons(self.slide, clipped, color, **kwargs)
        return self.record("decoration", shape)

    def ring(self, x, y, w, h, color, opacity, **kwargs):
        box = v_safebox(x, y, w, h, self.W, self.H)
        shape = v._ring(self.slide, *box, color, opacity, **kwargs)
        return self.record("decoration", shape)

    def text(self, rect, text, *, role="", size=24.0, color="ink",
             font=None, bold=True, italic=False, align="left",
             suffix="Text", rotation=0):
        x, y, w, h = v_safebox(*rect, self.W, self.H)
        shape = self.slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        label = suffix if suffix != "Text" else (role.title() if role else "Text")
        shape.rotation = max(-45.0, min(45.0, _number(rotation, 0)))
        shape.name = f"Deckwright Graphic {label}"
        frame = shape.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = Inches(.04)
        frame.margin_top = frame.margin_bottom = Inches(.02)
        alignment = {
            "left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT,
        }.get(str(align).lower(), PP_ALIGN.LEFT)
        display_font = font or (
            self.theme.font_heading
            if _slot_key(role) in {"title", "stat_value", "quote"}
            else self.theme.font_body
        )
        for index, line in enumerate(str(text).split("\n")):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.text = line
            paragraph.alignment = alignment
            for run in paragraph.runs:
                run.font.name = display_font
                run.font.size = Pt(_number(size, 24.0))
                run.font.bold = bold
                run.font.italic = bool(italic)
                run.font.color.rgb = RGBColor.from_string(_token(self.theme, color))
        self.record(role or "decoration", shape)
        return shape


def v_safebox(x, y, w, h, width=W, height=H):
    return _clamped(_number(x, 0), _number(y, 0), _number(w, 1),
                    _number(h, 1), width, height)


def v_safeends(x1, y1, x2, y2, width=W, height=H):
    x1 = max(0.0, min(width, _number(x1, 0)))
    x2 = max(0.0, min(width, _number(x2, 0)))
    y1 = max(0.0, min(height, _number(y1, 0)))
    y2 = max(0.0, min(height, _number(y2, 0)))
    return x1, y1, x2, y2
def _color(ctx: _Context, token: str) -> str:
    return _token(ctx.theme, token)


def _claim(ctx: _Context, role: str) -> str:
    ctx.named_roles.add(role)
    return _text_of(ctx.roles.get(role, ""))


def _scene_renderer():
    if render_scene is not None:
        return render_scene
    module = sys.modules.get("deckwright.procedural_scenes")
    if module is not None and hasattr(module, "render_scene"):
        return module.render_scene
    try:
        return importlib.import_module("deckwright.procedural_scenes").render_scene
    except ImportError:  # pragma: no cover - exercised only by isolated imports.
        return None


_SCENE_OPTION_KEYS = frozenset({
    "variant", "intensity", "opacity", "glow", "depth", "launch", "sprite",
})


def _call_scene(ctx: _Context, concept: str) -> bool:
    """Draw the concept's named native scene through ``render_scene``."""
    function = _scene_renderer()
    if function is None:
        return False
    scene = SCENE_CONCEPTS[concept]
    raw = ctx.options
    scene_options = {key: copy.deepcopy(value) for key, value in raw.items()
                     if key in _SCENE_OPTION_KEYS}
    # The grid renderer's perspective node layer is not a closed polygon.
    if scene == "grid" and scene_options.get("variant") == "perspective":
        scene_options.pop("variant", None)
    density = raw.get("density", raw.get("scene_density", "medium"))
    if str(density).strip().lower() not in {"low", "medium", "high"}:
        density = "medium"
    region = raw.get("region", raw.get("scene_region"))
    if not isinstance(region, (list, tuple)) or len(region) != 4:
        region = (0.0, 0.0, ctx.W, ctx.H)
    else:
        region = v_safebox(*region, ctx.W, ctx.H)
    kwargs = {
        "region": region,
        "density": str(density).strip().lower(),
        "seed": ctx.seed,
        "options": scene_options,
        "foreground": False,
    }
    try:
        parameters = inspect.signature(function).parameters
    except (TypeError, ValueError):
        parameters = None
    if parameters is not None:
        accepts_kwargs = any(p.kind is inspect.Parameter.VAR_KEYWORD
                             for p in parameters.values())
        kwargs = {key: value for key, value in kwargs.items()
                  if accepts_kwargs or key in parameters}
    result = function(ctx.slide, ctx.theme, ctx.style, scene, **kwargs)
    shapes = result if isinstance(result, (list, tuple)) else ()
    for shape in shapes:
        if hasattr(shape, "name"):
            ctx.record("scene", shape)
    if isinstance(result, Mapping):
        for key in ("names", "shapes"):
            for item in result.get(key, ()):
                if isinstance(item, str):
                    ctx.names.setdefault("scene", []).append(item)
                elif hasattr(item, "name"):
                    ctx.record("scene", item)
    return True


def _varied(ctx: _Context, key: str, low: float, high: float) -> float:
    """Record a bounded, seed-derived composition parameter."""
    value = ctx.rng.uniform(float(low), float(high))
    ctx.variants[key] = round(value, 4)
    return value


def _varied_int(ctx: _Context, key: str, low: int, high: int) -> int:
    value = ctx.rng.randint(int(low), int(high))
    ctx.variants[key] = value
    return value


def _role_text(ctx: _Context, slot: str, aliases=()) -> tuple[str, str]:
    """Find the first non-empty role for a semantic slot (aliases win)."""
    candidates = [*aliases, *(role for role in ctx.roles
                               if _slot_key(role) == slot and role not in aliases)]
    for role in candidates:
        text = _text_of(ctx.roles.get(role, "")).strip()
        if text:
            return role, text
    return "", ""


def _type_layers(ctx: _Context, role: str, text: str, rect, *, colors,
                 shifts, rotations=(), size_cap=None, min_pt=12.0,
                 suffix="Type Echo", align="left") -> float:
    """Draw offset/rotated type copies from one role with fitted point size."""
    x, y, w, h = rect
    cap = _number(size_cap if size_cap is not None else
                  getattr(ctx.style, "cover_max_pt", 64), 64.0)
    size = fit_size([text], max(1.0, w - .18), max(.24, h - .14),
                    max(float(min_pt), cap), float(min_pt))
    for i, color in enumerate(colors):
        dx, dy = shifts[i % len(shifts)]
        rotation = rotations[i % len(rotations)] if rotations else 0
        ctx.text((x + dx, y + dy, w - abs(dx), h - abs(dy)), text,
                 role=role, size=size, color=color, bold=True, align=align,
                 suffix=f"{suffix} {i + 1}", rotation=rotation)
    return size


def _track(shape, points: float) -> None:
    """Apply native DrawingML character tracking (1/100 pt) to a textbox."""
    value = str(int(round(max(0.0, _number(points, 0.0)) * 100)))
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run._r.get_or_add_rPr().set("spc", value)


def _front(shape) -> None:
    """Raise a native shape above previously drawn decorations/text."""
    element = shape._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)
        parent.append(element)


def _dot_field(ctx: _Context, x, y, cols, rows, step_x, step_y, color, *,
               label, opacity=.4, radius=.03, jitter=0.0):
    """One compound halftone/spark field with seeded dot drift."""
    dots = []
    for row in range(rows):
        for col in range(cols):
            jx = ctx.rng.uniform(-jitter, jitter) if jitter else 0.0
            jy = ctx.rng.uniform(-jitter, jitter) if jitter else 0.0
            size = radius * (1 + ((row + col) % 3) * .22)
            dots.append(rv._circle(x + col * step_x + jx,
                                   y + row * step_y + jy, size, 8))
    ctx.compound(dots, color, opacity=opacity, label=label)


def _stripes(ctx: _Context, x, y, w, h, color, *, count, label,
             opacity=.94, jitter=0.0):
    """Cutting bands for a striped sun; thickness grows toward the base."""
    bands = []
    for i in range(count):
        t = (i + 1) / (count + 1)
        band_h = max(.02, h * (.014 + .026 * t) +
                     (ctx.rng.uniform(-jitter, jitter) if jitter else 0.0))
        bands.append(rv._rect(x + .04, y + h * t, w - .08, band_h))
    ctx.compound(bands, color, opacity=opacity, label=label)


def _glow_rings(ctx: _Context, cx, cy, size, color, *, layers=3,
                opacity=.38, width=2.2, label="Glow Ring"):
    """Concentric editable rings reading as a native glow."""
    for i in range(layers):
        ring = size * (1 + i * .24)
        ctx.ring(cx - ring / 2, cy - ring / 2, ring, ring, color,
                 max(.08, opacity - i * .10), width=width,
                 label=f"{label} {i + 1}")


# ---------------------------------------------------------------------------
# Concept decorations
# ---------------------------------------------------------------------------

def _layered_masthead(ctx):
    """Stacked cover type crossing a plate, with eyebrow/support kept clear."""
    ink, accent, alt = (_color(ctx, t) for t in ("ink", "accent", "accent2"))
    top = ctx.H * (.065 + _varied(ctx, "masthead.top_rule", -.006, .006))
    bottom = ctx.H * (.925 - _varied(ctx, "masthead.bottom_rule", -.006, .006))
    ctx.solid(.04 * ctx.W, top, .92 * ctx.W, .009 * ctx.H, ink,
              label="Masthead Top Rule")
    ctx.solid(.04 * ctx.W, bottom, .92 * ctx.W, .009 * ctx.H, ink,
              label="Masthead Bottom Rule")

    cx = ctx.W * (.72 + _varied(ctx, "masthead.center_x", -.012, .012))
    cy = ctx.H * (.47 + _varied(ctx, "masthead.center_y", -.014, .014))
    tilt = _varied(ctx, "masthead.plate_tilt", -7.0, 7.0)
    pw, ph = .36 * ctx.W, .68 * ctx.H
    ctx.solid(cx - pw / 2, cy - ph / 2, pw, ph, _color(ctx, "tint"),
              opacity=.58, rotation=tilt, label="Masthead Cover Plate")

    band = ctx.H * (.225 + _varied(ctx, "masthead.band", -.012, .012))
    ctx.compound([rv._rect(ctx.W * .055, band, .43 * ctx.W, .015 * ctx.H),
                  rv._rect(ctx.W * .60, band + .05 * ctx.H, .36 * ctx.W,
                           .011 * ctx.H)], alt, opacity=.54,
                 label="Masthead Layer Bars")
    ctx.solid(ctx.W * .055, ctx.H * (.427 + _varied(ctx, "masthead.bar", -.01, .01)),
              ctx.W * (.32 + _varied(ctx, "masthead.bar_width", -.025, .025)),
              .012 * ctx.H, accent, opacity=.68, label="Masthead Accent Bar")

    colors = _palette(ctx.theme)
    for i in range(3):
        size = ctx.W * (.105 + i * .068 +
                        _varied(ctx, f"masthead.ring_{i}", -.008, .008))
        ctx.ring(cx - size / 2, cy - size / 2, size, size, colors[i],
                 .76 - i * .13, width=2.2, label=f"Masthead Ring {i + 1}")
    core = ctx.W * .027
    ctx.solid(cx - core / 2, cy - core / 2, core, core, alt,
              shape_type=MSO_SHAPE.OVAL, label="Masthead Core")

    role, text = _role_text(ctx, "title", ("headline", "title"))
    if role:
        ctx.named_roles.add(role)
        dx = ctx.W * (.012 + _varied(ctx, "masthead.type_dx", -.006, .010))
        dy = ctx.H * (.010 + _varied(ctx, "masthead.type_dy", -.006, .008))
        _type_layers(ctx, role, text, ctx.slots["title"],
                     colors=(accent, alt, "ink"),
                     shifts=((dx, dy), (dx * .45, dy * .45), (0.0, 0.0)),
                     rotations=(tilt * .4, tilt * .2, 0.0),
                     suffix="Masthead Title")

    eyebrow_role, eyebrow = _role_text(
        ctx, "kicker", ("eyebrow", "kicker"))
    if eyebrow_role:
        ctx.named_roles.add(eyebrow_role)
        rect = _box(ctx, .055, .088, .45, .045)
        ctx.text(rect, eyebrow, role=eyebrow_role,
                 size=fit_size([eyebrow], rect[2], rect[3], 15.0, 9.0),
                 color="accent2", suffix="Masthead Eyebrow")

    support_role, support = _role_text(
        ctx, "support", ("support", "supporting", "standfirst", "subtext"))
    if support_role:
        ctx.named_roles.add(support_role)
        parts = [_item_text(item) for item in _items_of(ctx.roles[support_role])]
        support = "  ·  ".join(part for part in parts if part) or support
        rect = _box(ctx, .055, .483, .45, .055)
        ctx.text(rect, support, role=support_role,
                 size=fit_size([support], rect[2], rect[3], 13.0, 8.5),
                 color="ink_soft", suffix="Masthead Support")

    ctx.metadata.update(layers=3, motif="concentric_masthead",
                        overlap=True, type_layered=bool(role),
                        eyebrow_owned=bool(eyebrow_role),
                        support_owned=bool(support_role),
                        support_clear_of_title=bool(support_role))


def _asymmetric_bleed(ctx):
    accent, alt, soft = (_color(ctx, t) for t in ("accent", "accent2", "ink_soft"))
    ctx.solid(8.35, 0, 4.98, 4.98, accent, opacity=.92,
              shape_type=MSO_SHAPE.OVAL, label="Asymmetric Bleed Disc")
    grid = [rv._segment(.60 + i * 1.28, .55, .60 + i * 1.28, 6.95, .018)
            for i in range(6)]
    grid += [rv._segment(.55, .80 + i * 1.35, 7.90, .80 + i * 1.35, .018)
             for i in range(5)]
    ctx.compound(grid, soft, opacity=.20, label="Asymmetric Swiss Grid")
    ctx.compound([rv._rect(7.86, 5.28, 4.28, .11),
                  rv._rect(9.18, 5.66, 3.96, .07)], alt, opacity=.82,
                 label="Asymmetric Bleed Bars")
    ctx.compound([rv._rect(.62, 6.46, 5.62, .08)], accent, opacity=.70,
                 label="Asymmetric Baseline")


def _hard_shadow_statement(ctx):
    """Loud line with hard shadows; the caption sits on the shadow strip."""
    ink, bg, accent, alt = (_color(ctx, t)
                            for t in ("ink", "bg", "accent", "accent2"))
    dx = ctx.W * (.055 + _varied(ctx, "hard_shadow.dx", -.008, .008))
    dy = ctx.H * (.065 + _varied(ctx, "hard_shadow.dy", -.008, .008))
    px = ctx.W * (.55 + _varied(ctx, "hard_shadow.panel_x", -.01, .01))
    py = ctx.H * (.11 + _varied(ctx, "hard_shadow.panel_y", -.008, .008))
    pw, ph = ctx.W * .36, ctx.H * .59
    stroke = _varied(ctx, "hard_shadow.stroke", 3.0, 4.6)
    ctx.solid(px + dx, py + dy, pw, ph, ink, label="Hard Shadow")
    ctx.solid(px, py, pw, ph, bg, line=ink, line_width=stroke,
              label="Statement Panel")
    tilt = _varied(ctx, "hard_shadow.box_tilt", -12.0, 12.0)
    if abs(tilt) < 5.0:
        tilt = -8.0 if tilt < 0 else 8.0
    box_w, box_h = ctx.W * .20, ctx.H * .20
    ctx.solid(min(ctx.W - box_w - .06, px + pw * .62),
              py + ph * .24 + ctx.H * _varied(ctx, "hard_shadow.box_y", -.016, .016),
              box_w, box_h, alt, line=ink, line_width=stroke, rotation=tilt,
              label="Statement Offset Box")
    ctx.solid(px + pw * .12, py + ph * .79 +
              ctx.H * _varied(ctx, "hard_shadow.bar", -.012, .012),
              pw * .64, ph * .08, ink, label="Statement Bar")

    role, text = _role_text(ctx, "title", ("headline", "title"))
    if role:
        ctx.named_roles.add(role)
        cap = _number(getattr(ctx.style, "cover_max_pt", 64), 64.0) * 1.15
        _type_layers(ctx, role, text, ctx.slots["title"],
                     colors=(alt, accent, "ink"),
                     shifts=((dx * .8, dy * .8), (dx * .4, dy * .4), (0.0, 0.0)),
                     size_cap=cap, suffix="Statement Shadow Type")

    caption_role, caption = _role_text(ctx, "caption", ("detail", "caption"))
    caption_on_shadow = False
    if caption_role:
        ctx.named_roles.add(caption_role)
        rect = (px + dx, py + ph + .012 * ctx.H, pw, .042 * ctx.H)
        ctx.text(rect, caption, role=caption_role,
                 size=fit_size([caption], rect[2], rect[3], 15.0, 9.0),
                 color="bg", suffix="Statement Shadow Caption")
        caption_on_shadow = True

    ctx.metadata.update(shadow_offset=(round(dx, 3), round(dy, 3)),
                        hard_edges=True, stroke_pt=round(stroke, 2),
                        box_tilt=round(tilt, 2), statement_owned=bool(role),
                        caption_on_shadow=caption_on_shadow)


def _synthwave_environment(ctx):
    ctx.call_scene = _call_scene(ctx, "synthwave_environment")
    accent, alt, bg = (_color(ctx, t) for t in ("accent", "accent2", "bg"))
    glow = max(0.0, min(1.0, _number(ctx.options.get("glow", .6), .6)))
    sun_x = 8.05 + _varied(ctx, "synthwave.sun_x", -.18, .18)
    sun_y = .72 + _varied(ctx, "synthwave.sun_y", -.12, .12)
    sun = 4.55 + _varied(ctx, "synthwave.sun_size", -.25, .25)
    _glow_rings(ctx, sun_x + sun / 2, sun_y + sun / 2, sun * .94, alt,
                layers=2, opacity=.24 + glow * .24, width=2.6,
                label="Synthwave Glow")
    ctx.gradient(sun_x, sun_y, sun, sun,
                 (accent, v._blend(accent, alt, .50), alt, .94, .86, .70),
                 kind="linear",
                 angle=_varied(ctx, "synthwave.sun_angle", 80.0, 100.0),
                 label="Synthwave Sun", shape_type=MSO_SHAPE.OVAL)
    stripes = _varied_int(ctx, "synthwave.stripes", 5, 7)
    _stripes(ctx, sun_x, sun_y + sun * .28, sun, sun * .68, bg,
             count=stripes, label="Synthwave Sun Stripes", jitter=.012)
    ctx.solid(1.02, 2.22, 11.28, 1.52, bg, opacity=.62,
              label="Synthwave Title Wash")

    horizon = ctx.H * .645 + _varied(ctx, "synthwave.horizon", -.12, .12)
    ctx.line(7.10, horizon, ctx.W, horizon, alt, width=2.2,
             opacity=.88, label="Synthwave Horizon")
    step = .55 + _varied(ctx, "synthwave.grid_step", -.05, .05)
    spread = .92 + _varied(ctx, "synthwave.grid_spread", -.06, .06)
    perspective = [rv._segment(6.70 + i * step, horizon,
                               min(ctx.W, 4.25 + i * spread), ctx.H, .025)
                   for i in range(11)]
    row_step = .43 + _varied(ctx, "synthwave.row_step", -.04, .04)
    perspective += [rv._segment(6.50, horizon + .34 + i * row_step, ctx.W,
                                horizon + .34 + i * row_step, .022)
                    for i in range(5)]
    ctx.compound(perspective, accent, opacity=.38, label="Synthwave Grid")
    jitter = _varied(ctx, "synthwave.skyline", -.10, .10)
    skyline = [rv._rect(7.42 + i * .43 + jitter,
                        3.66 - (i % 3) * .34, .30,
                        1.18 + (i % 3) * .34) for i in range(11)]
    ctx.compound(skyline, bg, opacity=.88, label="Synthwave Skyline")
    _draw_document_items(ctx, (1.22, 5.88, 6.85, .60))
    ctx.metadata.update(horizon=round(horizon, 3), stripes=stripes,
                        scene_rendered=ctx.call_scene)


def _geometric_playground(ctx):
    """Large primary circle/square/triangle tiles with seeded tilt and drift."""
    accent, alt, ink = (_color(ctx, t) for t in ("accent", "accent2", "ink"))
    colors = _palette(ctx.theme)
    cx = 8.22 + _varied(ctx, "geometry.circle_x", -.18, .18)
    cy = .88 + _varied(ctx, "geometry.circle_y", -.12, .12)
    ctx.solid(cx, cy, 2.18, 2.18, colors[0], shape_type=MSO_SHAPE.OVAL,
              opacity=.96, label="Playground Circle")
    tilt = _varied(ctx, "geometry.square_tilt", -14.0, 14.0)
    ctx.solid(min(ctx.W - 2.25, 10.48 + _varied(
        ctx, "geometry.square_x", -.16, .16)),
        1.10 + _varied(ctx, "geometry.square_y", -.14, .14),
        2.10, 2.10, colors[1], rotation=tilt, label="Playground Square")
    ctx.solid(8.48 + _varied(ctx, "geometry.triangle_x", -.16, .16),
              4.24 + _varied(ctx, "geometry.triangle_y", -.12, .12),
              2.20, 2.02, colors[2], shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE,
              rotation=180 + _varied(ctx, "geometry.triangle_tilt", -18.0, 18.0),
              opacity=.92, label="Playground Triangle")
    ctx.solid(10.86 + _varied(ctx, "geometry.dot_x", -.12, .12),
              4.48 + _varied(ctx, "geometry.dot_y", -.10, .10),
              1.72, 1.72, accent, shape_type=MSO_SHAPE.OVAL,
              opacity=.72, label="Playground Dot")
    base = 3.52 + _varied(ctx, "geometry.shards", -.10, .10)
    ctx.compound([rv._rect(7.72 + i * .64, base + (i % 2) * .12, .42, .11)
                  for i in range(7)], ink, opacity=.46,
                 label="Playground Shards")
    _dot_field(ctx, 10.76, 3.34, 4, 4, .38, .36, alt,
               label="Playground Tile Dots", opacity=.52, radius=.05, jitter=.02)
    _draw_document_items(ctx, (.84, 5.92, 6.55, .66))
    ctx.metadata.update(primary_geometry=3, square_tilt=round(tilt, 2))


def _typographic_echo(ctx):
    """Crisp primary wordmark in front of clean, unrotated spectral copies."""
    accent, alt, soft = (_color(ctx, t) for t in ("accent", "accent2", "ink_soft"))
    role, title = _role_text(ctx, "title", ("headline", "title"))
    x, y, w, h = ctx.slots["title"]

    # Seeded but subtle: echoes are a vertical spectrum behind one wordmark,
    # never rotated scribble shadows.
    step_dx = ctx.W * (.007 + _varied(ctx, "echo.type_dx", -.0015, .0015))
    step_dy = ctx.H * (.011 + _varied(ctx, "echo.type_dy", -.0015, .0015))
    spectral = (("accent", .28), ("accent2", .40), ("ink_soft", .50))
    spectral_shapes = []
    display_size = fit_size(
        [title], w - .12, h - .08,
        _number(getattr(ctx.style, "cover_max_pt", 64), 64) * 1.06, 22.0)
    for index, (paint, opacity) in enumerate(spectral, 1):
        ghost = ctx.text(
            (x - step_dx * index, y - step_dy * index, w, h), title,
            role="", size=display_size, color=paint,
            suffix=f"Title Echo {index}")
        # DrawingML alpha on each run keeps the spectral copies translucent
        # without introducing a synthetic shape fill behind editable text.
        for paragraph in ghost.text_frame.paragraphs:
            for run in paragraph.runs:
                color = run._r.get_or_add_rPr().find(
                    "{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
                if color is not None:
                    v._alpha(color[0], opacity)
        spectral_shapes.append(ghost)

    primary = None
    if role:
        ctx.named_roles.add(role)
        primary = ctx.text(
            ctx.slots["title"], title, role=role,
            size=fit_size([title], w - .12, h - .08,
                          _number(getattr(ctx.style, "cover_max_pt", 64), 64) * 1.06,
                          22.0),
            color="ink", suffix="Primary Wordmark")
    # Explicit z-order: ground is already behind; raise copies, then the crisp
    # primary last so no translucent edge can sit on top of the final type.
    for shape in spectral_shapes:
        _front(shape)
    if primary is not None:
        _front(primary)

    rule_y = y + h + .015 * ctx.H + ctx.H * _varied(ctx, "echo.rule_y", -.004, .006)
    ctx.compound([rv._rect(x + step_dx, rule_y + i * .009 * ctx.H,
                           w * (.92 - i * .14), .006 * ctx.H)
                  for i in range(4)], accent, opacity=.62,
                 label="Typographic Echo Rules")
    step_y = ctx.H * (.53 + _varied(ctx, "echo.steps", -.014, .014))
    ctx.compound([rv._rect(ctx.W * (.70 + i * .032), step_y + i * .035 * ctx.H,
                           ctx.W * .196, .014 * ctx.H)
                  for i in range(5)], alt, opacity=.46,
                 label="Typographic Echo Steps")
    base = ctx.H * (.78 + _varied(ctx, "echo.base", -.008, .008))
    ctx.line(ctx.W * .69, base, ctx.W * .92, base, soft, width=1.1,
             opacity=.55, label="Typographic Echo Base")
    ctx.metadata.update(echo_layers=3 if title else 0, title_owned=bool(role),
                        echo_type_rotation=0.0, clean_primary=bool(role),
                        spectral_copies=len(spectral_shapes), primary_last=True)


def _art_deco_frame(ctx):
    """Dark gilded poster: one upper-half sunburst, double frame, low title."""
    gold = MOTIF_GOLD
    night = v._blend(_color(ctx, "ink"), MOTIF_DECO_NIGHT, .86)
    ctx.solid(0, 0, ctx.W, ctx.H, night, label="Deco Night Ground")

    ix = ctx.W * (.015 + _varied(ctx, "deco.inset", -.003, .003))
    iy = ctx.H * (.028 + _varied(ctx, "deco.inset_y", -.004, .004))
    ctx.ring(ix, iy, ctx.W - 2 * ix, ctx.H - 2 * iy, gold, .86,
             shape_type=MSO_SHAPE.RECTANGLE, width=2.0,
             label="Deco Outer Frame")
    ctx.ring(ix + .014 * ctx.W, iy + .018 * ctx.H,
             ctx.W - 2 * ix - .028 * ctx.W,
             ctx.H - 2 * iy - .036 * ctx.H, gold, .52,
             shape_type=MSO_SHAPE.RECTANGLE, width=.9,
             label="Deco Inner Frame")

    cx = ctx.W * (.50 + _varied(ctx, "deco.center_x", -.008, .008))
    cy = ctx.H * (.075 + _varied(ctx, "deco.center_y", -.006, .006))
    spokes = _varied_int(ctx, "deco.spokes", 24, 32)
    phase = _varied(ctx, "deco.phase", -.02, .02)
    reach = min(.54 * ctx.W, .63 * ctx.H) * (
        1 + _varied(ctx, "deco.reach", -.018, .018))
    rays = [rv._ray(cx, cy, .025 * ctx.W, reach,
                    math.pi * i / max(1, spokes - 1) + phase, .003 * ctx.W)
            for i in range(spokes)]
    ctx.compound(rays, gold, opacity=.42, label="Deco Sunburst")

    step = ctx.W * .032
    # One custom-geometry shape per corner keeps sparse ornament from behaving
    # like a full-slide opaque panel to contrast/audit readers.
    corner_index = 0
    for sx in (ix + .006 * ctx.W, ctx.W - ix - step - .006 * ctx.W):
        for sy in (iy + .008 * ctx.H, ctx.H - iy - step - .008 * ctx.H):
            corner_index += 1
            polys = []
            for i in range(3):
                polys.append(rv._rect(sx + i * step * .26, sy + i * step * .26,
                                      step - i * step * .26, step * .12))
                polys.append(rv._rect(sx + i * step * .26, sy + i * step * .26,
                                      step * .12, step - i * step * .26))
            ctx.compound(polys, gold, opacity=.74,
                         label=f"Deco Corner Steps {corner_index}")

    crown = []
    for i in range(3):
        half = ctx.W * (.105 - i * .028)
        y = ctx.H * (.042 + i * .016)
        crown.append([(cx - half, y), (cx, y + .018 * ctx.H),
                      (cx + half, y), (cx + half, y + .006 * ctx.H),
                      (cx, y + .026 * ctx.H), (cx - half, y + .006 * ctx.H)])
    ctx.compound(crown, gold, opacity=.82, label="Deco Pediment")

    title_role, title = _role_text(ctx, "title", ("headline", "title"))
    title_size = 0.0
    if title_role:
        ctx.named_roles.add(title_role)
        rect = ctx.slots["title"]
        display = title.upper()
        title_size = fit_size([display], rect[2] - .04, rect[3] - .02,
                              66.0, 24.0, char_w_em=.50)
        shape = ctx.text(rect, display, role=title_role, size=title_size,
                         color=gold, align="center", suffix="Deco Title")
        _track(shape, 1.0 + _varied(ctx, "deco.tracking", -.15, .15))

    caption_role, caption = _role_text(
        ctx, "caption", ("detail", "caption", "subtitle", "subhead"))
    if caption_role:
        ctx.named_roles.add(caption_role)
        rect = ctx.slots["caption"]
        ctx.text(rect, caption, role=caption_role,
                 size=fit_size([caption], rect[2], rect[3], 13.0, 9.0),
                 color=v._blend(gold, "FFFFFF", .48), align="center",
                 suffix="Deco Caption")

    ctx.metadata.update(sunburst_half=True, frame_lines=2, spokes=spokes,
                        corner_steps=corner_index, symmetric_frame=True,
                        tracked_title=bool(title_role),
                        title_pt=round(title_size, 1),
                        caption_owned=bool(caption_role), scrim=False)


def _risograph_overlap(ctx):
    """Cream risograph poster: three overlapping inks and a two-line headline."""
    # The delegated scene is a small registration texture; the poster itself is
    # carried by exactly three large native primary shapes below.
    ctx.options["region"] = [ctx.W * .015, ctx.H * .015,
                             ctx.W * .025, ctx.H * .025]
    ctx.solid(0, 0, ctx.W, ctx.H, MOTIF_CREAM, label="Riso Cream Ground")
    ctx.call_scene = _call_scene(ctx, "risograph_overlap")

    drift = ctx.W * (.010 + _varied(ctx, "riso.drift", -.004, .004))
    c1 = min(.42 * ctx.W, .55 * ctx.H) * (
        1 + _varied(ctx, "riso.size_1", -.02, .02))
    c2 = min(.38 * ctx.W, .51 * ctx.H) * (
        1 + _varied(ctx, "riso.size_2", -.02, .02))
    ctx.solid(ctx.W * (.39 + _varied(ctx, "riso.x_1", -.008, .008)) + drift,
              ctx.H * (.07 + _varied(ctx, "riso.y_1", -.008, .008)),
              c1, c1, MOTIF_RISO_PINK, opacity=.56,
              shape_type=MSO_SHAPE.OVAL, label="Riso Primary Circle 1")
    ctx.solid(ctx.W * (.53 + _varied(ctx, "riso.x_2", -.008, .008)) - drift,
              ctx.H * (.13 + _varied(ctx, "riso.y_2", -.008, .008)),
              c2, c2, MOTIF_RISO_BLUE, opacity=.52,
              shape_type=MSO_SHAPE.OVAL, label="Riso Primary Circle 2")
    ctx.solid(ctx.W * (.45 + _varied(ctx, "riso.x_3", -.008, .008)),
              ctx.H * (.21 + _varied(ctx, "riso.y_3", -.008, .008)),
              ctx.W * .40, ctx.H * .42, MOTIF_RISO_YELLOW, opacity=.48,
              shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE,
              rotation=180 + _varied(ctx, "riso.triangle_tilt", -8.0, 8.0),
              label="Riso Primary Triangle")

    _dot_field(ctx, ctx.W * .80, ctx.H * .08, 5, 5,
               ctx.W * .022, ctx.H * .030, MOTIF_RISO_BLUE,
               label="Riso Halftone Field", opacity=.28,
               radius=.0024 * ctx.W, jitter=.0012 * ctx.W)
    mark = ctx.W * .018
    ctx.compound([
        rv._segment(ctx.W * .90 - mark, ctx.H * .06,
                    ctx.W * .90 + mark, ctx.H * .06, .0015 * ctx.W),
        rv._segment(ctx.W * .90, ctx.H * .06 - mark,
                    ctx.W * .90, ctx.H * .06 + mark, .0015 * ctx.W),
    ], _color(ctx, "ink"), opacity=.56, label="Riso Register Marks")

    title_role, title = _role_text(ctx, "title", ("headline", "title"))
    if title_role:
        ctx.named_roles.add(title_role)
        words = str(title).lower().split()
        cut = max(1, len(words) // 2)
        lines = ([" ".join(words[:cut]), " ".join(words[cut:])]
                 if len(words) > 1 else [str(title).lower()])
        display = "\n".join(lines)
        rect = ctx.slots["title"]
        size = fit_size(lines, rect[2] - .08,
                        max(.30, rect[3] - .04), 70.0, 24.0)
        dx = ctx.W * (.005 + _varied(ctx, "riso.register_x", -.0015, .0015))
        dy = ctx.H * (.003 + _varied(ctx, "riso.register_y", -.001, .001))
        ctx.text((rect[0] + dx, rect[1] + dy, rect[2], rect[3]), display,
                 size=size, color=MOTIF_RISO_PINK,
                 suffix="Riso Headline Pink Misregister")
        ctx.text(rect, display, role=title_role, size=size,
                 color=MOTIF_RISO_BLUE, suffix="Riso Headline Blue")

    body_role, body_text = _role_text(
        ctx, "body", ("body", "text", "paragraph", "description", "content"))
    items = _items_of(ctx.roles.get("items"))[:4]
    item_lines = [_item_text(item) for item in items if _item_text(item)]
    lines = item_lines + ([body_text] if body_text else [])
    text_role = "items" if items else body_role
    if text_role and lines:
        ctx.named_roles.add(text_role)
        if body_role and body_role != text_role:
            ctx.named_roles.add(body_role)
        rect = ctx.slots["body"]
        shape = ctx.text(rect, "\n".join(lines), role=text_role,
                         size=fit_size(lines, rect[2], rect[3], 16.0, 10.0),
                         color=_color(ctx, "ink"), suffix="Riso Body Paragraph")
        if body_role and body_role != text_role:
            ctx.record(body_role, shape)
        if items:
            ctx.regions["items"] = _make_rect(*rect, ctx.W, ctx.H)

    ctx.metadata.update(cream_ground=True, primary_shapes=3,
                        primary_types="circle,circle,triangle",
                        multiply_like=True, registration_drift=round(drift, 3),
                        off_register=bool(title_role), body_paragraph=bool(lines),
                        scene_rendered=ctx.call_scene)


def _negative_space(ctx):
    """Large red disc upper-right, quiet serif statement in the lower left."""
    ink, soft = (_color(ctx, t) for t in ("ink", "ink_soft"))
    size = min(.44 * ctx.W, .60 * ctx.H) * (
        1 + _varied(ctx, "negative.disc_scale", -.025, .025))
    x = ctx.W * (.945 + _varied(ctx, "negative.disc_x", -.012, .012)) - size
    y = ctx.H * (.035 + _varied(ctx, "negative.disc_y", -.008, .008))
    ctx.solid(x, y, size, size, MOTIF_RED, shape_type=MSO_SHAPE.OVAL,
              label="Negative Space Red Disc")

    role, text = _role_text(ctx, "title", ("headline", "title"))
    if role:
        ctx.named_roles.add(role)
        rect = ctx.slots["title"]
        size_pt = fit_size([text], rect[2] - .10, rect[3] - .08,
                           _number(getattr(ctx.style, "cover_max_pt", 64), 64) * 1.12,
                           20.0)
        ctx.text(rect, text, role=role, size=size_pt, font="Georgia",
                 color=ink, suffix="Negative Space Statement")
    eyebrow_role, eyebrow = _role_text(ctx, "kicker", ("eyebrow", "kicker"))
    if eyebrow_role:
        ctx.named_roles.add(eyebrow_role)
        rect = ctx.slots["kicker"]
        ctx.text(rect, eyebrow, role=eyebrow_role,
                 size=fit_size([eyebrow], rect[2], rect[3], 14.0, 9.0),
                 color=soft, suffix="Negative Space Eyebrow")
    ctx.metadata.update(motif="red_disc", disc_color=MOTIF_RED,
                        disc_upper_right=True, statement_serif=True,
                        statement_role=role)


def _comic_callout(ctx):
    """Full-field halftone, outlined burst, tail and rotated italic headline."""
    ink, bg, accent, alt = (_color(ctx, t)
                            for t in ("ink", "bg", "accent", "accent2"))
    _dot_field(ctx, .018 * ctx.W, .02 * ctx.H, 30, 19,
               .033 * ctx.W, .052 * ctx.H, accent,
               label="Comic Full Halftone", opacity=.24,
               radius=.0048 * ctx.W, jitter=.002 * ctx.W)
    cx = ctx.W * (.75 + _varied(ctx, "comic.burst_x", -.014, .014))
    cy = ctx.H * (.34 + _varied(ctx, "comic.burst_y", -.016, .016))
    outer = min(.145 * ctx.W, .19 * ctx.H) * (
        1 + _varied(ctx, "comic.burst_size", -.04, .05))
    points = _varied_int(ctx, "comic.burst_points", 18, 24)
    ctx.compound([rv._star(cx + .012 * ctx.W, cy + .016 * ctx.H,
                           outer * .46, outer * 1.02, points)], ink,
                 opacity=.74, label="Comic Burst Shadow")
    ctx.compound([rv._star(cx, cy, outer * .62, outer * 1.08, points)], ink,
                 opacity=.96, label="Comic Burst Outline")
    ctx.compound([rv._star(cx, cy, outer * .56, outer * 1.00, points)], bg,
                 opacity=.96, label="Comic Burst Border")
    ctx.compound([rv._star(cx, cy, outer * .42, outer * .86, points)], alt,
                 opacity=.96, label="Comic Starburst")

    rect = ctx.slots["callout"]
    apex = (cx - .09 * ctx.W, cy + .085 * ctx.H)
    base = (cx - .015 * ctx.W, cy + .105 * ctx.H)
    tip = (rect[0] + .015 * ctx.W, rect[1] + .012 * ctx.H)
    ctx.compound([[apex, base, tip]], ink, opacity=.92,
                 label="Comic Callout Tail")
    ctx.compound([[(apex[0] + .008 * ctx.W, apex[1] + .006 * ctx.H),
                   (base[0] - .008 * ctx.W, base[1] + .004 * ctx.H),
                   (tip[0] + .008 * ctx.W, tip[1] + .013 * ctx.H)]],
                 alt, opacity=.96, label="Comic Callout Tail Highlight")
    ctx.compound([rv._rect(.055 * ctx.W, .055 * ctx.H, .89 * ctx.W,
                           .007 * ctx.H),
                  rv._rect(.055 * ctx.W, .918 * ctx.H, .64 * ctx.W,
                           .007 * ctx.H)], ink, opacity=.86,
                 label="Comic Frame Rules")

    title_role, title = _role_text(ctx, "title", ("headline", "title"))
    if title_role:
        ctx.named_roles.add(title_role)
        rotation = -7.0 + _varied(ctx, "comic.title_tilt", -2.0, 2.0)
        box = ctx.slots["title"]
        ctx.text(box, title, role=title_role,
                 size=fit_size([title], box[2] - .12, box[3] - .08,
                               _number(getattr(ctx.style, "cover_max_pt", 64), 64) * .82,
                               20.0),
                 color="ink", italic=True, rotation=rotation,
                 suffix="Comic Rotated Title")

    role = next((r for r in ctx.roles if _slot_key(r) == "callout"), "")
    if role:
        text = _claim(ctx, role)
        ctx.solid(*rect, bg, opacity=.94, line=ink, line_width=2.4,
                  label="Comic Callout Panel")
        size = fit_size([text], rect[2], rect[3],
                        max_pt=_number(getattr(ctx.style, "kpi_max_pt", 34), 34.0),
                        min_pt=12)
        ctx.text(rect, text, role=role, size=size,
                 color="ink", align="center", suffix="Callout")
    ctx.metadata.update(callout_owned=bool(role), burst_points=points,
                        callout_panel=bool(role), full_halftone=True,
                        title_italic=bool(title_role),
                        title_rotation=round(
                            -7.0 + ctx.variants.get("comic.title_tilt", 0.0), 2)
                        if title_role else 0.0,
                        callout_tail=True)


def _giant_size(text, cap, box_w=None, box_h=None):
    """Fill the poster box for short indexes, fit longer editorial headlines."""
    span = max(1, len(_text_of(text).strip()))
    glyph_cap = min(7.0, max(2.0, span))
    size = float(cap) * glyph_cap / span
    if box_w and box_h:
        # A 1em glyph at `size` pt occupies ~0.66em wide and ~1.1em tall.
        size = min(size, box_w * 72.0 / (0.66 * glyph_cap),
                   box_h * 72.0 / 1.1)
    return round(max(20.0, min(float(cap), size)), 1)


def _extreme_index(ctx):
    """Giant left-bleed lime numeral with cropped edge and right-side copy."""
    alt, ink = (_color(ctx, t) for t in ("accent2", "ink"))
    numeral_roles = [role for role in ctx.roles
                     if _slot_key(role) == "stat_value"
                     or _key(role) in ("giant", "giantnumber", "numeral")]
    numeral_role = next(
        (role for role in [*numeral_roles, "headline", "title"]
         if role in ctx.roles and _text_of(ctx.roles[role]).strip()), "")

    # Opaque dark ground first: the numeral must read against a dark field and
    # the audit reader must be able to see that backdrop in the saved file.
    ctx.solid(0, 0, ctx.W, ctx.H, "11140E", label="Index Dark Ground")

    # The numeral owns nearly the whole slide width and starts off-canvas; its
    # box is intentionally clamped, leaving the visible glyph bleeding left.
    num_box = _box(ctx, -.055, .065, .86, .88)
    crop_edge = ctx.W * (.49 + _varied(ctx, "index.crop_edge", -.006, .006))
    ctx.compound([
        rv._segment(ctx.W * .54, ctx.H * .12,
                    ctx.W * .54, ctx.H * .90, .002 * ctx.W),
        rv._rect(crop_edge, ctx.H * .10, .002 * ctx.W, .80 * ctx.H),
    ], alt, opacity=.42, label="Index Crop Guide")

    numeral_shape = None
    if numeral_role:
        text = _text_of(ctx.roles[numeral_role])
        ctx.named_roles.add(numeral_role)
        numeral_shape = ctx.text(
            num_box, text, role=numeral_role,
            size=_giant_size(
                text, max(260.0, _number(
                    getattr(ctx.style, "cover_max_pt", 88), 88.0) * 3.0),
                num_box[2], num_box[3]),
            color=MOTIF_LIME, align="center", suffix="Index")
        for alias in numeral_roles:
            if alias != numeral_role and _text_of(ctx.roles[alias]).strip():
                ctx.record(alias, numeral_shape)

    # Light support column is drawn after the numeral, cropping it cleanly and
    # giving right-side copy an opaque, high-contrast native ground.
    ctx.solid(.56 * ctx.W, .05 * ctx.H, .40 * ctx.W, .90 * ctx.H,
              _color(ctx, "bg"), label="Index Support Card")

    # A narrow dark plate anchors the crop without covering the lime glyph.
    px = ctx.W * (.55 + _varied(ctx, "index.plate_x", -.006, .006))
    py = ctx.H * (.82 + _varied(ctx, "index.plate_y", -.006, .006))
    pw, ph = ctx.W * .38, ctx.H * .11
    ctx.compound([rv._rect(px, py, pw, ph),
                  rv._rect(px, py, pw, .012 * ctx.H)], "11140E",
                 opacity=.90, label="Index Plate")
    ctx.compound([rv._segment(px, py + ph + .012 * ctx.H,
                              px + pw, py + ph + .012 * ctx.H, .010 * ctx.H),
                  rv._rect(px + pw - .010 * ctx.W, py + .02 * ctx.H,
                           .008 * ctx.W, ph - .04 * ctx.H)], alt,
                 opacity=.68, label="Index Plate Edge")
    ctx.compound([[(px + pw - .045 * ctx.W, py + .02 * ctx.H),
                   (px + pw + .015 * ctx.W, py + .055 * ctx.H),
                   (px + pw - .045 * ctx.W, py + .085 * ctx.H)]], alt,
                 opacity=.54, label="Index Crop Shards")
    ctx.solid(crop_edge - .004 * ctx.W, ctx.H * .07,
              .010 * ctx.W, .86 * ctx.H, _color(ctx, "bg"),
              label="Index Crop Mask", opacity=.88)

    headline_role = next(
        (role for role in ("headline", "title")
         if role in ctx.roles and _text_of(ctx.roles[role]).strip()), "")
    if headline_role and headline_role not in ctx.named_roles:
        text = _claim(ctx, headline_role)
        ctx.text(ctx.slots["title"], text, role=headline_role,
                 size=_number(getattr(ctx.style, "title_max_pt", 30), 30.0),
                 color=ink, suffix="Index Headline")

    base = ctx.H * (.68 + _varied(ctx, "index.bars_y", -.01, .01))
    bars = [rv._rect(ctx.W * (.60 + i * .042), base, .025 * ctx.W,
                     ctx.H * (.08 + (i % 3) * .048 +
                              _varied(ctx, f"index.bar_{i}", -.012, .012)))
            for i in range(7)]
    ctx.compound(bars, alt, opacity=.82, label="Index Bars")
    ctx.compound([rv._rect(.55 * ctx.W, .955 * ctx.H,
                           .36 * ctx.W + ctx.W * _varied(
                               ctx, "index.rule_w", -.02, .02),
                           .010 * ctx.H)], ink, opacity=.74, label="Index Rule")
    ctx.metadata.update(index_owned=bool(numeral_role), numeral_role=numeral_role,
                        numeral_scale="bleed", cropped=True,
                        numeral_color=MOTIF_LIME, left_bleed=True,
                        support_right=True)

def _maximum_confetti(ctx):
    """Seeded confetti behind bold two-line display type with an offset echo."""
    ctx.call_scene = _call_scene(ctx, "maximum_confetti")
    colors = _palette(ctx.theme)
    accent = _color(ctx, "accent")
    cx, cy = _point(ctx, .5, .5)
    reach = math.hypot(ctx.W, ctx.H) * .62
    ctx.compound([rv._ray(cx, cy, .05 * ctx.W, reach,
                          2 * math.pi * i / 36, .004 * ctx.W)
                  for i in range(36)], accent, opacity=.20,
                 label="Maximum Rays")

    buckets = [[] for _ in range(5)]
    for i in range(90):
        x = ctx.W * (.015 + ctx.rng.random() * .97)
        y = ctx.H * (.02 + ctx.rng.random() * .96)
        angle = (i * 29) % 180
        piece = ctx.W * (.006 + (i % 4) * .0025)
        dx = math.cos(math.radians(angle)) * piece
        dy = math.sin(math.radians(angle)) * piece
        buckets[i % 5].append([(x, y), (x + dx, y + dy),
                               (x + dx - dy * .4, y + dy + dx * .4),
                               (x - dy * .4, y + dx * .4)])
    for i, polygons in enumerate(buckets):
        ctx.compound(polygons, colors[i], opacity=.62,
                     label=f"Maximum Confetti {i + 1}")

    role, text = _role_text(ctx, "title", ("headline", "title"))
    title_owned = bool(role)
    if role:
        ctx.named_roles.add(role)
        words = str(text).upper().split()
        cut = max(1, len(words) // 2) if words else 0
        lines = ([" ".join(words[:cut]), " ".join(words[cut:])]
                 if len(words) > 1 else [str(text).upper()])
        display = "\n".join(lines)
        box = ctx.slots["title"]
        cap = max(88.0, _number(
            getattr(ctx.style, "cover_max_pt", 64), 64.0))
        size = fit_size(lines, box[2] - .16, max(.30, box[3] - .06), cap, 24.0)
        dx = ctx.W * (.020 + _varied(ctx, "confetti.type_dx", -.004, .004))
        dy = ctx.H * (.014 + _varied(ctx, "confetti.type_dy", -.003, .003))

        # One translucent echo behind one crisp display headline.  Both carry
        # the same two lines, so there is no second competing headline copy.
        echo = ctx.text((box[0] + dx, box[1] + dy, box[2], box[3]), display,
                        role="", size=size, color="ink",
                        suffix="Maximum Type Offset")
        for paragraph in echo.text_frame.paragraphs:
            for run in paragraph.runs:
                solid_fill = run._r.get_or_add_rPr().find(
                    "{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
                if solid_fill is not None:
                    v._alpha(solid_fill[0], .34)
        ctx.text(box, display, role=role, size=size, color="ink",
                 suffix="Maximum Two Line Type")

    _draw_document_items(ctx, _box(ctx, .11, .845, .78, .085))
    ctx.metadata.update(confetti=90, compound_buckets=5, seed=str(ctx.seed),
                        two_line_title=title_owned, offset_echo=title_owned,
                        headline_copies=2 if title_owned else 0,
                        display_lines=2 if title_owned else 0)


def _warp_speed(ctx):
    """Fine seeded light streaks around a softly glowing vanishing point."""
    ctx.call_scene = _call_scene(ctx, "warp_speed")
    accent, alt, bg = (_color(ctx, t) for t in ("accent", "accent2", "bg"))
    cx = ctx.W * (.5 + _varied(ctx, "warp.center_x", -.01, .01))
    cy = ctx.H * (.5 + _varied(ctx, "warp.center_y", -.01, .01))
    glow_w, glow_h = ctx.W * .22, ctx.H * .46
    ctx.gradient(cx - glow_w / 2, cy - glow_h / 2, glow_w, glow_h,
                 (v._blend(accent, bg, .68), accent,
                  v._blend(accent, bg, .72), .03, .18, .03),
                 kind="radial", label="Warp Glow")
    dot = ctx.W * .028
    ctx.solid(cx - dot / 2, cy - dot / 2, dot, dot, bg,
              shape_type=MSO_SHAPE.OVAL, label="Warp Vanishing Point")
    reach = math.hypot(ctx.W, ctx.H) * .74
    streak = ctx.W * (.0015 + _varied(ctx, "warp.streak", -.0003, .0004))
    for bucket in range(2):
        lines = [rv._ray(cx, cy, ctx.W * (.016 + (i % 5) * .007), reach,
                         2 * math.pi * i / 72 + bucket * math.pi,
                         streak * (1 + (i % 3) * .35)) for i in range(72)]
        ctx.compound(lines, accent if bucket == 0 else alt,
                     opacity=.56 if bucket == 0 else .40,
                     label=f"Warp Speedlines {bucket + 1}")
    for i in range(2):
        size = ctx.W * (.16 + i * .20)
        ctx.ring(cx - size / 2, cy - size / 2, size, size, accent,
                 .30 - i * .09, width=1.0, label=f"Warp Ring {i + 1}")
    ctx.metadata.update(vanishing_point=(round(cx, 3), round(cy, 3)),
                        scene_rendered=ctx.call_scene, glow=True,
                        streak_width=round(streak, 4))




def _spreadsheet_noir(ctx):
    """Cinematic amber poster with every right-hand note fitted inside it."""
    ink, soft = (_color(ctx, t) for t in ("ink", "ink_soft"))
    dark = "11140E"
    phase = _varied(ctx, "noir.phase", -.03, .03)
    # A solid native ground is the readable backdrop for all amber type; the
    # radial amber wash above it supplies the cinematic light without a picture.
    ctx.solid(0, 0, ctx.W, ctx.H, dark, label="Noir Backdrop")
    ctx.gradient(0, 0, ctx.W, ctx.H,
                 (dark, MOTIF_AMBER, "1A1208", 1.0, .92, 1.0),
                 kind="radial", label="Noir Amber Ground")
    fx = ctx.W * (.72 + phase)
    fy = ctx.H * (.28 - phase)
    reach = math.hypot(ctx.W, ctx.H) * .86
    ctx.compound([rv._ray(fx, fy, .03 * ctx.W, reach,
                          -math.pi * (.86 - i * .052), .0035 * ctx.W)
                  for i in range(12)], MOTIF_AMBER, opacity=.16,
                 label="Noir Light Shafts")
    traces = []
    for i in range(22):
        y = ctx.H * (.30 + i * .028 + ctx.rng.uniform(-.004, .004))
        x0 = ctx.W * (.48 + (i % 3) * .035)
        traces.append(rv._rect(x0, y, ctx.W * (.10 + (i % 4) * .055),
                               .0035 * ctx.H))
    ctx.compound(traces, MOTIF_AMBER, opacity=.34,
                 label="Noir Data Traces")
    ctx.compound([rv._rect(.055 * ctx.W, .075 * ctx.H, .30 * ctx.W,
                           .006 * ctx.H),
                  rv._rect(.055 * ctx.W, .925 * ctx.H, .46 * ctx.W,
                           .006 * ctx.H)], MOTIF_AMBER, opacity=.68,
                 label="Noir Poster Rules")

    def _lines(value):
        items = _items_of(value)
        parts = [_item_text(item) for item in items]
        parts = [part for part in parts if part]
        return parts if parts else [_text_of(value)]

    title_role, title = _role_text(ctx, "title", ("headline", "title"))
    if title_role:
        ctx.named_roles.add(title_role)
        box = ctx.slots["title"]
        ctx.text(box, title, role=title_role,
                 size=fit_size([title], box[2] - .10, box[3] - .06,
                               _number(getattr(ctx.style, "cover_max_pt", 64), 64),
                               22.0),
                 color="FFFFFF", suffix="Noir Poster Title")

    handled = set()
    stat_role, stat_text = _role_text(
        ctx, "data", ("proof", "stat_value", "data", "value"))
    if stat_role:
        ctx.named_roles.add(stat_role)
        handled.add(stat_role)
        box = ctx.slots["stat_value"]
        ctx.text(box, stat_text, role=stat_role,
                 size=fit_size([stat_text], box[2] - .06, box[3] - .04,
                               _number(getattr(ctx.style, "kpi_max_pt", 34), 34) * 1.7,
                               18.0),
                 color=MOTIF_AMBER, font=ctx.theme.font_mono,
                 suffix="Noir Amber Stat")

    detail_role, detail_text = _role_text(
        ctx, "caption", ("detail", "caption", "subtitle", "subhead"))
    if detail_role and detail_role not in handled:
        ctx.named_roles.add(detail_role)
        handled.add(detail_role)
        box = ctx.slots["caption"]
        lines = _lines(detail_text)
        ctx.text(box, "\n".join(lines), role=detail_role,
                 size=fit_size(lines, box[2] - .06, box[3] - .02, 14.0, 9.0),
                 color="F6D8A8", suffix="Noir Detail Caption")

    notes = []
    for role in list(ctx.roles):
        if role in handled or role == title_role:
            continue
        if _slot_key(role) not in {"callout", "data", "stat_value", "caption"}:
            continue
        text = _text_of(ctx.roles[role])
        if not text.strip():
            continue
        notes.append((role, text))
    if notes:
        box = ctx.slots["callout"]
        lines = []
        for _, text in notes:
            lines.extend(_lines(text))
        note_shape = ctx.text(box, "\n".join(lines), role=notes[0][0],
                              size=fit_size(lines, box[2] - .06, box[3] - .02,
                                            15.0, 9.0),
                              color=MOTIF_AMBER, font=ctx.theme.font_mono,
                              suffix="Noir Amber Annotation")
        for role, _ in notes:
            ctx.named_roles.add(role)
            if role != notes[0][0]:
                ctx.record(role, note_shape)

    ctx.metadata.update(amber_poster=True, split_ledger=False,
                        data_owned=bool(stat_role), detail_owned=bool(detail_role),
                        annotation_owned=bool(notes), right_column=True,
                        clipped_notes=False, light_shafts=12,
                        data_traces=len(traces), ink=ink, soft=soft)


def _chrome_future(ctx):
    """Pastel gradient spheres with native sparkles over the delegated sunburst."""
    ctx.call_scene = _call_scene(ctx, "chrome_future")
    accent, alt = (_color(ctx, t) for t in ("accent", "accent2"))
    glow = max(0.0, min(1.0, _number(ctx.options.get("glow", .5), .5)))
    pastels = (
        v._blend(accent, "FFFFFF", .72),
        v._blend(alt, "FFFFFF", .68),
        "F7D9E8", "D9E7FF",
    )
    spin = _varied(ctx, "chrome.spin", -14.0, 14.0)
    centers = ((.78, .42, .30), (.64, .61, .21),
               (.87, .68, .17), (.73, .27, .13))
    for i, (fx, fy, fs) in enumerate(centers):
        cx = ctx.W * (fx + _varied(ctx, f"chrome.center_{i}", -.008, .008))
        cy = ctx.H * (fy + _varied(ctx, f"chrome.cy_{i}", -.008, .008))
        size = min(fs * ctx.W, fs * ctx.H * 1.34) * (
            1 + _varied(ctx, f"chrome.orbit_{i}", -.02, .02))
        ctx.gradient(cx - size / 2, cy - size / 2, size, size,
                     (pastels[i], pastels[(i + 1) % 4], pastels[(i + 2) % 4],
                      .96, .76 + glow * .08, .30 + glow * .12),
                     kind="radial", angle=25 + i * 35 + spin,
                     shape_type=MSO_SHAPE.OVAL, label=f"Chrome Orbit {i + 1}")
    cx = ctx.W * .78
    cy = ctx.H * .42
    core = ctx.W * .055
    ctx.solid(cx - core / 2, cy - core / 2, core, core,
              v._blend(pastels[0], "FFFFFF", .55),
              shape_type=MSO_SHAPE.OVAL, label="Chrome Core")
    ctx.compound([rv._rect(ctx.W * .60, ctx.H * (.80 + _varied(
        ctx, "chrome.reflection", -.006, .006)), ctx.W * .32, .009 * ctx.H),
                  rv._rect(ctx.W * .68, ctx.H * .85, ctx.W * .22,
                           .006 * ctx.H)], alt, opacity=.52,
                 label="Chrome Reflections")
    glints = []
    for i in range(3):
        angle = math.radians(35 + i * 58 + spin)
        glints.append(rv._segment(cx + .05 * ctx.W * math.cos(angle),
                                  cy + .07 * ctx.H * math.sin(angle),
                                  cx + .14 * ctx.W * math.cos(angle),
                                  cy + .19 * ctx.H * math.sin(angle),
                                  .005 * ctx.W))
    ctx.compound(glints, "FFFFFF", opacity=.58 + glow * .2,
                 label="Chrome Specular Glints")
    sparkles = []
    for i in range(26):
        sx = ctx.W * (.58 + ctx.rng.random() * .39)
        sy = ctx.H * (.10 + ctx.rng.random() * .76)
        radius = ctx.W * (.003 + (i % 4) * .002)
        sparkles.append([(sx, sy - radius), (sx + radius * .32, sy - radius * .32),
                         (sx + radius, sy), (sx + radius * .32, sy + radius * .32),
                         (sx, sy + radius), (sx - radius * .32, sy + radius * .32),
                         (sx - radius, sy), (sx - radius * .32, sy - radius * .32)])
    ctx.compound(sparkles, "FFFFFF", opacity=.70 + glow * .12,
                 label="Chrome Sparkles")
    ctx.metadata.update(orbits=4, scene_rendered=ctx.call_scene,
                        specular_glints=3, sparkles=len(sparkles),
                        pastel_spheres=True)


def _system_overload(ctx):
    """Dense RGB-split glitch layers; alert text appears only with a role."""
    ctx.call_scene = _call_scene(ctx, "system_overload")
    accent, alt, ink, bg = (_color(ctx, t)
                            for t in ("accent", "accent2", "ink", "bg"))
    paints = ("E43B3B", "35E06A", "4169E1")
    offset = ctx.W * (.014 + _varied(ctx, "overload.rgb_offset", -.004, .004))
    step_y = ctx.H * (.095 + _varied(ctx, "overload.step_y", -.008, .008))
    x0 = ctx.W * .53
    for channel, paint in enumerate(paints):
        shift = channel * offset
        bars = [rv._rect(x0 + shift + (j % 2) * .026 * ctx.W,
                         ctx.H * (.13 + j * .095) + shift * .18,
                         ctx.W * (.32 + (j % 3) * .045),
                         ctx.H * (.010 + (j % 2) * .006 +
                                  _varied(ctx, f"overload.bar_{channel}_{j}",
                                          -.002, .002)))
                for j in range(14)]
        ctx.compound(bars, paint, opacity=.52 - channel * .10,
                     label=f"Overload Glitch Bars {channel + 1}")
    scanlines = [rv._rect(ctx.W * (.54 + (j % 3) * .012),
                          ctx.H * (.16 + j * .043 +
                                   _varied(ctx, f"overload.scan_{j}",
                                           -.004, .004)),
                          ctx.W * (.40 - (j % 4) * .03), .0025 * ctx.H)
                 for j in range(18)]
    ctx.compound(scanlines, bg, opacity=.38, label="Overload Scanlines")
    block_y = ctx.H * (.70 + _varied(ctx, "overload.blocks", -.01, .01))
    ctx.compound([rv._rect(ctx.W * .56, block_y, ctx.W * .39, .045 * ctx.H),
                  rv._rect(ctx.W * .61, block_y + .07 * ctx.H,
                           ctx.W * .28, .012 * ctx.H)], accent,
                 opacity=.74, label="Overload Error Blocks")
    ctx.compound([rv._rect(ctx.W * (.58 + _varied(ctx, "overload.chip", -.01, .01)),
                           block_y + .016 * ctx.H, ctx.W * .14,
                           .016 * ctx.H)], alt, opacity=.82,
                 label="Overload Error Chip")

    role = next((r for r in ctx.roles if _slot_key(r) == "callout"), "")
    if role:
        text = _claim(ctx, role)
        x, y, w, h = ctx.slots["callout"]
        items = _items_of(ctx.roles[role])
        parts = [_item_text(item) for item in items]
        parts = [part for part in parts if part] or [text]
        ctx.solid(x - .008 * ctx.W, y - .010 * ctx.H,
                  w + .016 * ctx.W, h + .020 * ctx.H, bg,
                  label="System Alert Label Card")

        # Chromatic fringe is native geometry, not three duplicate labels: one
        # legible copy sits above three separated red/green/blue edge strips.
        split = ctx.W * (.014 + _varied(ctx, "overload.label_split", -.003, .003))
        strip_h = max(.002, .005 * ctx.H)
        fringe = [
            rv._rect(x - split, y + .012 * ctx.H, w * .58, strip_h),
            rv._rect(x + split, y + h - .016 * ctx.H, w * .46, strip_h),
            rv._rect(x + split, y + .02 * ctx.H, strip_h * 1.6, h * .62),
        ]
        for index, paint in enumerate(("E43B3B", "35E06A", "4169E1")):
            ctx.compound([fringe[index]], paint, opacity=.58,
                         label=f"System Alert RGB Fringe {index + 1}")

        ctx.text((x, y, w, h), "\n".join(parts), role=role,
                 size=fit_size(parts, w - .06, h - .02,
                               _number(getattr(ctx.style, "kicker_pt", 13), 13) * 1.15,
                               9.0),
                 color="ink", font=ctx.theme.font_mono, bold=True,
                 suffix="System Alert Label")

    ctx.metadata.update(glitch_layers=3, callout_owned=bool(role),
                        callout_panel=False, empty_callout=False,
                        rgb_channels=3, rgb_offset=round(offset, 3),
                        label_copies=1 if role else 0,
                        rgb_split=bool(role),
                        label_separation=round(split, 4) if role else 0.0)


def _neon_fireworks(ctx):
    """Radiating neon bursts with confetti fallout and no skyline silhouette."""
    ctx.call_scene = _call_scene(ctx, "neon_fireworks")
    colors = _palette(ctx.theme)
    glow = max(0.0, min(1.0, _number(ctx.options.get("glow", .8), .8)))
    centers = []
    for i in range(5):
        bx = ctx.W * (.10 + i * .20 + _varied(ctx, f"neon.x_{i}", -.012, .012))
        by = ctx.H * (.13 + (i % 3) * .13 +
                      _varied(ctx, f"neon.y_{i}", -.012, .012))
        radius = min(.075 * ctx.W, .15 * ctx.H) * (
            1 + (i % 3) * .18 + _varied(ctx, f"neon.r_{i}", -.02, .03))
        spokes = _varied_int(ctx, f"neon.spokes_{i}", 26, 34)
        rays = [rv._ray(bx, by, .012 * ctx.W, radius,
                        2 * math.pi * j / spokes, .0028 * ctx.W)
                for j in range(spokes)]
        rays.append(rv._circle(bx, by, .006 * ctx.W, 10))
        ctx.compound(rays, colors[i], opacity=.66 + glow * .14,
                     label=f"Neon Firework {i + 1}")
        centers.append((bx, by, radius))
    for index, i in enumerate((1, 3)):
        bx, by, radius = centers[i]
        ctx.ring(bx - radius * 1.18, by - radius * 1.18,
                 radius * 2.36, radius * 2.36, colors[i],
                 .30 + glow * .22, width=2.4,
                 label=f"Neon Halo {index + 1}")
    trails = []
    for i, (bx, by, radius) in enumerate(centers):
        trails.append(rv._segment(bx, by + radius * .55,
                                  bx + .025 * ctx.W + i * .006 * ctx.W,
                                  by + radius + .07 * ctx.H, .0022 * ctx.W))
    ctx.compound(trails, colors[1], opacity=.42 + glow * .18,
                 label="Neon Light Trails")
    _dot_field(ctx, .04 * ctx.W, .03 * ctx.H, 30, 8,
               .032 * ctx.W, .036 * ctx.H, colors[2],
               label="Neon Sparks", opacity=.34,
               radius=.0025 * ctx.W, jitter=.002 * ctx.W)
    confetti = []
    for i in range(60):
        x = ctx.W * (.02 + ctx.rng.random() * .96)
        y = ctx.H * (.46 + ctx.rng.random() * .50)
        piece = ctx.W * (.003 + (i % 4) * .0018)
        confetti.append(rv._rect(x, y, piece * 1.7, piece))
    ctx.compound(confetti, colors[1], opacity=.60,
                 label="Neon Confetti")
    rule = ctx.H * (.94 + _varied(ctx, "neon.rule", -.006, .006))
    ctx.compound([rv._rect(.04 * ctx.W, rule, .92 * ctx.W, .006 * ctx.H),
                  rv._rect(.04 * ctx.W, ctx.H * .885, .92 * ctx.W,
                           .0035 * ctx.H)], _color(ctx, "accent"), opacity=.62,
                 label="Neon Horizon Rules")
    ctx.metadata.update(bursts=5, scene_rendered=ctx.call_scene,
                        light_trails=len(trails), skyline=False,
                        confetti=len(confetti))


_CONCEPT_BUILDERS = {
    "layered_masthead": _layered_masthead,
    "asymmetric_bleed": _asymmetric_bleed,
    "hard_shadow_statement": _hard_shadow_statement,
    "synthwave_environment": _synthwave_environment,
    "negative_space": _negative_space,
    "geometric_playground": _geometric_playground,
    "typographic_echo": _typographic_echo,
    "art_deco_frame": _art_deco_frame,
    "risograph_overlap": _risograph_overlap,
    "comic_callout": _comic_callout,
    "extreme_index": _extreme_index,
    "maximum_confetti": _maximum_confetti,
    "warp_speed": _warp_speed,
    "spreadsheet_noir": _spreadsheet_noir,
    "chrome_future": _chrome_future,
    "system_overload": _system_overload,
    "neon_fireworks": _neon_fireworks,
}


def _rects_overlap(a, b):
    return (a[0] < b[0] + b[2] and b[0] < a[0] + a[2]
            and a[1] < b[1] + b[3] and b[1] < a[1] + a[3])


def _assign_regions(ctx: _Context):
    slots = ctx.slots
    used: set[str] = set()
    # Text the concept already owns must not receive a compiler region as well.
    owned_text = []
    for role, names in ctx.names.items():
        if role in {"decoration", "scene"} or role not in ctx.roles or not names:
            continue
        shape = next((item for item in ctx.slide.shapes
                      if item.name == names[0]), None)
        if shape is not None:
            owned_text.append((
                shape.left / 914400.0, shape.top / 914400.0,
                shape.width / 914400.0, shape.height / 914400.0,
            ))
    for role, text in ctx.roles.items():
        if role in ctx.named_roles:
            continue
        slot = _slot_key(role)
        candidates = ([slot] if slot else []) + [
            key for key in slots if key != "footer"]
        chosen = ""
        for candidate in candidates:
            if not candidate or candidate in used:
                continue
            box = tuple(_make_rect(*slots[candidate], ctx.W, ctx.H).as_tuple())
            if any(_rects_overlap(box, other) for other in owned_text):
                continue
            chosen = candidate
            break
        if not chosen:
            chosen = next((key for key in slots
                           if key not in used and key != "footer"), "body")
        used.add(chosen)
        ctx.regions[role] = _make_rect(*slots[chosen], ctx.W, ctx.H)


def build_graphic_layout(slide, theme, style, concept_name, roles, options, *, seed=""):
    """Build one graphic concept and return its editable text-region plan."""
    concept = str(concept_name or "").strip().lower()
    if concept not in _CONCEPT_BUILDERS:
        raise ValueError(f"unknown graphic concept: {concept_name!r}")
    safe_options = copy.deepcopy(options) if options is not None else {}
    if not isinstance(safe_options, dict):
        safe_options = {}
    normalized_roles = _normalize_roles(roles)
    ctx = _Context(slide, theme, style, safe_options, seed, normalized_roles)
    ctx.slots = _slots_for(concept, ctx.W, ctx.H)
    ctx.call_scene = False
    _CONCEPT_BUILDERS[concept](ctx)
    _assign_regions(ctx)
    frozen_names = {role: names[0] for role, names in ctx.names.items() if names}
    ctx.metadata.update({
        "concept": concept,
        "seed": str(seed),
        "region_roles": sorted(ctx.regions),
        "owned_roles": sorted(ctx.named_roles),
        "shape_names": tuple(
            name for names in ctx.names.values() for name in names),
        "scene_rendered": bool(ctx.call_scene),
        "variants": dict(sorted(ctx.variants.items())),
    })
    return LayoutPlan(regions=ctx.regions, names=frozen_names,
                      metadata=ctx.metadata)


__all__ = ["CONCEPTS", "SCENE_CONCEPTS", "build_graphic_layout"]
