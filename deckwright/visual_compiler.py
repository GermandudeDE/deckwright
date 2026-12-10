"""Visual Concept Compiler.

Turns a normalized visual concept/program spec into one native, editable
Deckwright slide.  The compiler owns only coordination: geometry comes from
the visual IR, the concept layout builders or the bounded program solver, and
text is always fitted with Deckwright's real ``fit_size`` helper.

The contract modules (``concepts``, ``visual_ir``, ``procedural_scenes``,
``graphic_concepts`` and ``editorial_concepts``) are imported lazily so this
module can be imported before they are installed.
"""

from __future__ import annotations

from collections.abc import Mapping
import copy
import dataclasses
import inspect
import math
from types import SimpleNamespace

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.oxml.ns import qn

from . import charts as charts_mod
from .fit import fit_size, needed_height_in
from .theme import rgb
from . import visuals as visuals_mod
from .audit import contrast_ratio, relative_luminance

__all__ = ["VisualCompilerError", "build_visual_slide"]


class VisualCompilerError(ValueError):
    """An actionable spec/build error raised by the visual compiler."""

SCENE_CONCEPTS = ("theater_marquee", "pixel_boss", "underwater_world",
                  "rocket_liftoff")
_SCENE_BY_CONCEPT = {
    "theater_marquee": "marquee",
    "pixel_boss": "pixel_world",
    "underwater_world": "underwater",
    "rocket_liftoff": "rocket",
}
MAX_NODES = 48
MAX_TEXTS = 16
MAX_ANNOTATIONS = 10
MAX_SHAPES = 240
MAX_LAYERS = 4
EMU = 914400.0
SAFE_X, SAFE_Y, SAFE_BOTTOM = 0.62, 0.55, 7.02

# Reference-appropriate token overrides for the four layered scene concepts.
# These are applied through a read-through theme proxy; the builder's theme is
# never changed.  Lists are shorthand for accent/accent2/chart_palette.
_LAYERED_PALETTES = {
    "theater_marquee": {
        "bg": "#1B1018", "bg_alt": "#331A24", "tint": "#4A2430",
        "tint2": "#251820", "ink": "#FFF3D6", "ink_soft": "#E4C59B",
        "accent": "#F5C451", "accent2": "#C8323F",
        "chart_palette": ["#E06D35", "#7A2B45", "#FFE7A3"],
    },
    "pixel_boss": {
        "bg": "#0B1026", "bg_alt": "#171C50", "tint": "#252A66",
        "tint2": "#1B1238", "ink": "#F2F8FF", "ink_soft": "#B7C2F0",
        "accent": "#7FE34F", "accent2": "#FF4FA3",
        "chart_palette": ["#44E0FF", "#7A5CFF", "#FF7A45"],
    },
    "underwater_world": {
        "bg": "#0E5A78", "bg_alt": "#147D9A", "tint": "#1F8FA8",
        "tint2": "#103A57", "ink": "#EAF9FF", "ink_soft": "#B6DEE8",
        "accent": "#7FDBFF", "accent2": "#FF6B9A",
        "chart_palette": ["#137E9C", "#7FE3D0", "#F29F78"],
    },
    "rocket_liftoff": {
        "bg": "#060B1F", "bg_alt": "#101A3D", "tint": "#1C2A55",
        "tint2": "#132044", "ink": "#F4F7FF", "ink_soft": "#B7C4E4",
        "accent": "#E63946", "accent2": "#5DA9FF",
        "chart_palette": ["#FF8C42", "#C8D6FF", "#8A93B5"],
    },
}

# Ordered bottom-to-top stacks.  ``foreground`` says whether the stack sits
# above or behind shapes that already exist; order inside the stack is fixed.
_DEFAULT_SCENE_STACKS = {
    "theater_marquee": (
        {"scene": "marquee", "density": "medium", "opacity": 1.0,
         "foreground": False},
        {"scene": "curtains", "density": "medium", "opacity": 0.92,
         "foreground": True},
        {"scene": "bulbs", "density": "high", "opacity": 0.95,
         "foreground": True},
    ),
    "pixel_boss": (
        {"scene": "bricks", "density": "medium", "opacity": 0.80,
         "foreground": False},
        {"scene": "pixel_world", "density": "high", "opacity": 0.96,
         "foreground": True},
        {"scene": "sprite", "density": "medium", "opacity": 0.98,
         "foreground": True},
    ),
    "underwater_world": (
        {"scene": "underwater", "density": "medium", "opacity": 0.96,
         "foreground": False},
        {"scene": "light_shafts", "density": "medium", "opacity": 0.50,
         "foreground": True},
        {"scene": "bubbles", "density": "medium", "opacity": 0.72,
         "foreground": True},
        {"scene": "coral", "density": "medium", "opacity": 0.92,
         "foreground": True},
    ),
    "rocket_liftoff": (
        {"scene": "starfield", "density": "high", "opacity": 0.96,
         "foreground": False},
        {"scene": "smoke", "density": "medium", "opacity": 0.62,
         "foreground": True},
        {"scene": "rocket", "density": "medium", "opacity": 0.98,
         "foreground": True},
    ),
}
_META_OPTION_KEYS = frozenset({"notes", "speaker_notes", "footer", "footer_text"})
_SCENE_OPTION_KEYS = frozenset({
    "variant", "intensity", "opacity", "glow", "depth", "launch", "sprite",
    "density", "show_annotations", "chart", "branch", "curtain",
    "concept", "scene", "foreground",
})
_MIN_TEXT_PT = 9.0
_TEXT_FIT_MIN_PT = 9.5
_PROGRAM_SCENE_ALIASES = {
    "8bit": "pixel_world", "16bit": "pixel_world", "arcade": "pixel_world",
    "reef": "underwater", "space": "starfield", "stage": "marquee",
    "flight": "rocket", "launch": "rocket", "sprite_art": "sprite",
}

# Anchors are symbolic: a spec may name one of these, never a coordinate.
_ANCHORS = {
    "full": (0.0, 0.0, 1.0, 1.0),
    "full_bleed": (0.0, 0.0, 1.0, 1.0),
    "background": (0.0, 0.0, 1.0, 1.0),
    "top": (0.06, 0.04, 0.88, 0.24),
    "top_left": (0.05, 0.05, 0.42, 0.30),
    "top_right": (0.53, 0.05, 0.42, 0.30),
    "upper_left": (0.05, 0.05, 0.42, 0.30),
    "upper_right": (0.53, 0.05, 0.42, 0.30),
    "left": (0.05, 0.26, 0.38, 0.60),
    "right": (0.57, 0.26, 0.38, 0.60),
    "center": (0.28, 0.27, 0.44, 0.46),
    "middle": (0.28, 0.27, 0.44, 0.46),
    "bottom": (0.06, 0.73, 0.88, 0.23),
    "bottom_left": (0.05, 0.66, 0.42, 0.29),
    "bottom_right": (0.53, 0.66, 0.42, 0.29),
    "lower_left": (0.05, 0.66, 0.42, 0.29),
    "lower_right": (0.53, 0.66, 0.42, 0.29),
}
_IR_ROLES = frozenset({"eyebrow", "headline", "subhead", "body", "proof",
                       "annotation", "label", "cta", "detail"})
_ROLE_ANCHOR = {
    "kicker": "top_left", "eyebrow": "top_left", "title": "top",
    "headline": "top", "subtitle": "top", "subhead": "top", "deck": "top",
    "body": "left", "text": "left", "detail": "left", "proof": "right",
    "quote": "center", "caption": "bottom", "footnote": "bottom",
    "cta": "bottom_right", "label": "bottom_right",
    "annotation": "bottom_right",
}
_ROLE_ORDER = {"kicker": 0, "eyebrow": 0, "title": 1, "headline": 1,
               "subtitle": 2, "body": 3, "text": 3, "detail": 4,
               "quote": 3, "caption": 5, "footnote": 6}
_ROLE_PT = {"kicker": 14.0, "eyebrow": 13.0, "title": 34.0, "headline": 30.0,
            "subtitle": 19.0, "subhead": 18.0, "body": 16.0, "proof": 12.0,
            "detail": 13.0, "cta": 12.0, "quote": 22.0,
            "caption": 11.0, "footnote": 10.0, "label": 11.0}
_TEXT_TYPES = {"text", "text_role", "role", "title", "subtitle", "caption",
               "body", "kicker", "headline", "quote", "footnote", "label"}
_ENV_TYPES = {"environment", "background", "ground", "scene", "backdrop"}
_ILLUSTRATION_TYPES = {"illustration", "art", "image_ref", "visual"}
_CONNECTOR_TYPES = {"connector", "line", "arrow"}
_PICTURE_TYPES = {"picture", "photo", "image"}

# Native DrawingML presets for the IR's symbolic illustration clips.  Keeping
# clips as shape geometry (never raster masks) leaves pictures and shapes
# editable and avoids adding objects to the shape budget.
_CLIP_PRESETS = {
    "none": None, "rect": "rect", "rounded": "roundRect",
    "pill": "roundRect", "circle": "ellipse", "oval": "ellipse",
    "triangle": "triangle", "hexagon": "hexagon", "diamond": "diamond",
    "arch": "arc",
}
_ROUTE_CONNECTORS = {
    "straight": MSO_CONNECTOR.STRAIGHT,
    "elbow": MSO_CONNECTOR.ELBOW,
    "orthogonal": MSO_CONNECTOR.ELBOW,
    "curve": MSO_CONNECTOR.CURVE,
    "curved": MSO_CONNECTOR.CURVE,
}


@dataclasses.dataclass(frozen=True)
class _Rect:
    x: float
    y: float
    w: float
    h: float

    def clipped(self, w: float, h: float) -> "_Rect":
        x = min(max(0.0, self.x), max(0.0, w - 0.01))
        y = min(max(0.0, self.y), max(0.0, h - 0.01))
        return _Rect(x, y, min(max(0.12, self.w), w - x),
                     min(max(0.12, self.h), h - y))


# --------------------------------------------------------------------------- #
# contract loading and tolerant calling
# --------------------------------------------------------------------------- #

def _load_deps() -> SimpleNamespace:
    """Import the shared contract modules only when a build is requested."""
    try:
        from . import (concepts, editorial_concepts, graphic_concepts,
                       procedural_scenes, visual_ir)
    except ImportError as exc:  # pragma: no cover - depends on concurrent work
        raise VisualCompilerError(
            "Visual compiler dependencies are unavailable: "
            f"{exc}. Need deckwright.concepts, visual_ir, procedural_scenes, "
            "graphic_concepts and editorial_concepts.") from exc
    return SimpleNamespace(concepts=concepts, visual_ir=visual_ir,
                           procedural_scenes=procedural_scenes,
                           graphic_concepts=graphic_concepts,
                           editorial_concepts=editorial_concepts)


def _invoke(fn, pool: dict, positional=()):
    """Call *fn* with the contract arguments its signature actually accepts.

    The shared modules are written concurrently; this keeps the compiler
    working whether a collaborator names its arguments ``spec``/``plan``,
    ``area``/``bounds``, or ``slide``/``canvas``.
    """
    try:
        sig = inspect.signature(fn)
    except (TypeError, ValueError):  # pragma: no cover - builtins
        return fn(*positional)
    params = sig.parameters
    if any(p.kind is inspect.Parameter.VAR_KEYWORD for p in params.values()):
        return fn(**pool)
    kwargs = {}
    for name, p in params.items():
        if name in pool and p.kind in (inspect.Parameter.POSITIONAL_OR_KEYWORD,
                                       inspect.Parameter.KEYWORD_ONLY):
            kwargs[name] = pool[name]
    missing = [name for name, p in params.items()
               if p.default is inspect.Parameter.empty
               and p.kind in (inspect.Parameter.POSITIONAL_ONLY,
                              inspect.Parameter.POSITIONAL_OR_KEYWORD,
                              inspect.Parameter.KEYWORD_ONLY)
               and name not in kwargs]
    if missing:
        for name, value in zip(missing, positional):
            kwargs[name] = value
    try:
        return fn(**kwargs)
    except TypeError as exc:
        msg = str(exc)
        if "missing" not in msg and "unexpected" not in msg and "required" not in msg:
            raise
        if not positional:
            raise
        # Last resort for positional-only collaborators.
        return fn(*positional)


def _as_mapping(value):
    if isinstance(value, Mapping):
        return dict(value)
    if dataclasses.is_dataclass(value):
        return dataclasses.asdict(value)
    if hasattr(value, "to_dict"):
        try:
            return dict(value.to_dict())
        except (TypeError, ValueError):
            pass
    if hasattr(value, "__dict__"):
        return dict(vars(value))
    return {}


def _get(data, *names, default=None):
    if isinstance(data, Mapping):
        folded = {str(k).lower(): v for k, v in data.items()}
        for name in names:
            if name.lower() in folded:
                return folded[name.lower()]
    return default


def _fold(value):
    return str(value or "").strip().lower().replace("-", "_").replace(" ", "_")


def _number(value, default: float) -> float:
    try:
        out = float(value)
        return out if math.isfinite(out) else default
    except (TypeError, ValueError):
        return default


def _color_token(value, default: str) -> str:
    token = _fold(value) or default
    aliases = {"primary": "accent", "secondary": "accent2", "soft": "ink_soft",
               "paper": "bg", "neutral": "tint", "muted": "bg_alt"}
    return aliases.get(token, token)


def _coerce_rect(value, w: float, h: float) -> _Rect:
    """Accept Rect, dict, tuple, fractions, inches or EMU; return inches."""
    if value is None:
        return _Rect(0.0, 0.0, w, h)
    if isinstance(value, Mapping):
        if all(k in value for k in ("x", "y", "w", "h")):
            seq = [value["x"], value["y"], value["w"], value["h"]]
        elif all(k in value for k in ("left", "top", "width", "height")):
            seq = [value["left"], value["top"], value["width"], value["height"]]
        else:
            return _Rect(0.0, 0.0, w, h)
    elif hasattr(value, "__iter__") and not isinstance(value, (str, bytes)):
        seq = list(value)
    else:
        seq = [getattr(value, k, 0) for k in ("x", "y", "w", "h")]
        if not any(seq):
            seq = [getattr(value, k, 0)
                   for k in ("left", "top", "width", "height")]
    if len(seq) < 4:
        return _Rect(0.0, 0.0, w, h)
    nums = [_number(v, 0.0) for v in seq[:4]]
    if max(abs(v) for v in nums) >= 1000.0:
        nums = [v / EMU for v in nums]
    elif all(0.0 <= v <= 1.0 for v in nums):
        nums = [nums[0] * w, nums[1] * h, nums[2] * w, nums[3] * h]
    return _Rect(nums[0], nums[1], max(0.12, nums[2]), max(0.12, nums[3])).clipped(w, h)


def _anchor_rect(anchor, scale, area: _Rect, w: float, h: float) -> _Rect:
    key = _fold(anchor)
    fx, fy, fw, fh = _ANCHORS.get(key, _ANCHORS["center"])
    scale = _number(scale, 1.0)
    if scale <= 0:
        scale = 1.0
    scale = min(max(scale, 0.25), 3.0)
    if key == "full_bleed":
        # Unlike ``full``, a bleed ignores the text-safe area entirely.
        return _Rect(0.0, 0.0, w, h)
    if key in ("full", "background"):
        return area.clipped(w, h)
    cx, cy = fx + fw / 2, fy + fh / 2
    sw, sh = fw * scale, fh * scale
    fx, fy = cx - sw / 2, cy - sh / 2
    return _Rect(area.x + fx * area.w, area.y + fy * area.h,
                 sw * area.w, sh * area.h).clipped(w, h)


# --------------------------------------------------------------------------- #
# text helpers
# --------------------------------------------------------------------------- #

def _role_name(role) -> str:
    clean = "".join(ch if ch.isalnum() or ch in "_-" else "_"
                    for ch in str(role or "body").strip().lower())
    return clean.strip("_-") or "body"


def _role_entries(value) -> list[dict]:
    """Normalize the several reasonable shapes of a spec's role text."""
    if value is None:
        return []
    if isinstance(value, str):
        return [{"role": "body", "text": value}]
    if isinstance(value, Mapping):
        if value and all(str(key).lower() in _IR_ROLES for key in value) \
                and all(not isinstance(item, Mapping) for item in value.values()):
            return [{"role": key, "text": item} for key, item in value.items()]
        if "role" in value or "name" in value:
            return [dict(value)]
        if "text" in value or "texts" in value or "lines" in value:
            out = dict(value)
            out.setdefault("role", "body")
            return [out]
        entries = []
        for key, payload in value.items():
            if isinstance(payload, Mapping):
                entry = dict(payload)
                entry.setdefault("role", key)
            else:
                entry = {"role": key, "text": payload}
            entries.append(entry)
        return entries
    if isinstance(value, (list, tuple)):
        entries = []
        for item in value:
            entries.extend(_role_entries(item))
        return entries
    return [{"role": "body", "text": str(value)}]

# Program text nodes own their compiled geometry.  Role-map aliases only help
# match fallback content/hints; they must not replace a node's anchor or scale.
_PROGRAM_ROLE_ALIASES = {
    "kicker": "eyebrow", "eyebrow": "eyebrow", "title": "headline",
    "headline": "headline", "hero": "headline", "claim": "headline",
    "subtitle": "subhead", "subhead": "subhead", "deck": "subhead",
    "text": "body", "body": "body", "transcript": "body", "quote": "body",
    "proof": "proof", "evidence": "proof", "after": "proof",
    "contrast": "proof", "annotation": "annotation", "callout": "annotation",
    "label": "label", "cta": "cta", "footnote": "detail",
    "caption": "detail", "detail": "detail", "before": "detail",
    "stops": "detail", "branch": "detail", "items": "detail",
    "data": "detail",
}


def _program_role_key(value) -> str:
    role = _role_name(value)
    return _PROGRAM_ROLE_ALIASES.get(role, role)


def _paragraph_parts(entry) -> list[list[dict]]:
    """Normalize IR ``runs`` into paragraphs of styled span dictionaries.

    A span with ``break: true`` ends its paragraph; blank paragraphs are
    dropped so run paragraphs always line up with the strings used for fit.
    """
    raw = _get(entry, "runs", default=None)
    if not isinstance(raw, (list, tuple)) or not raw:
        return []
    chunks: list[list[dict]] = [[]]
    for item in raw:
        span = dict(item) if isinstance(item, Mapping) else {"text": str(item)}
        chunks[-1].append(span)
        if span.get("break") is True:
            chunks.append([])
    out = []
    for parts in chunks:
        if parts and "".join(str(part.get("text", "")) for part in parts).strip():
            out.append(parts)
    return out


def _paragraphs(entry) -> list[str]:
    parts = _paragraph_parts(entry)
    if parts:
        return ["".join(str(span.get("text", "")) for span in parts)
                for parts in parts]
    raw = _get(entry, "text", "value", "content", default=None)
    if raw is None:
        raw = _get(entry, "lines", "paragraphs", "texts", default=[])
    if isinstance(raw, (list, tuple)):
        return [str(line) for line in raw if str(line).strip()]
    text = str(raw or _get(entry, "label", default=""))
    return [text] if text.strip() else []


def _span_font(builder, value, default: str) -> str:
    token = _fold(value)
    if not token:
        return default
    if token in ("mono", "code"):
        return builder.theme.font_mono
    if token in ("heading", "display", "title"):
        return builder._font("heading")
    if token in ("body", "text"):
        return builder.theme.font_body
    return str(value)


def _font_rgb(builder, value, default: str):
    token = _color_token(value, default)
    try:
        return rgb(token) if str(token).startswith("#") else builder.theme.c(token)
    except (AttributeError, KeyError, TypeError, ValueError):
        return builder.theme.c(default)


def _created_roles(slide) -> set[str]:
    """Roles whose text a concept layout already owns (by shape name)."""
    found = set()
    for shape in slide.shapes:
        name = str(getattr(shape, "name", "")).lower()
        if "deckwright" not in name:
            continue
        marker = next((m for m in ("visual", "graphic", "editorial")
                       if m in name), None)
        if marker is None:
            continue
        token = name.split(marker, 1)[1].strip(" _-").lower()
        if token:
            found.add(token.split()[0])
    return found


def _rgb_tuple(color) -> tuple[int, int, int]:
    text = str(color).lstrip("#")
    try:
        return tuple(int(text[i:i + 2], 16) for i in (0, 2, 4))
    except (TypeError, ValueError):
        return (255, 255, 255)


_PALETTE_KEYS = frozenset({
    "bg", "bg_alt", "ink", "ink_soft", "accent", "accent2",
    "tint", "tint2", "ok", "warn", "chart_palette",
})


def _hex_color(value) -> str | None:
    """Accept ``#RRGGBB`` (or a theme token name) and return canonical hex."""
    text = str(value or "").strip()
    if not text:
        return None
    if text.startswith("#"):
        text = text[1:]
    text = text.upper()
    if len(text) != 6 or any(char not in "0123456789ABCDEF" for char in text):
        return None
    return "#" + text


class _ThemeProxy:
    """Read-through theme facade used to recolor one scene layer.

    Color attributes come from the wrapper's overrides first and the real theme
    second.  Nothing is written back to the builder's theme, so text, charts
    and other slides keep their original catalog colours.
    """

    def __init__(self, theme, overrides=None):
        self._theme = theme
        self._overrides = dict(overrides or {})

    def __getattr__(self, name):
        if name in self._overrides:
            return self._overrides[name]
        return getattr(self._theme, name)

    def c(self, token):
        value = self._overrides.get(_fold(token))
        color = _hex_color(value) or _hex_color(getattr(self._theme, token, None))
        return rgb(color) if color else self._theme.c(token)

    def hexes(self) -> dict:
        out = dict(self._theme.hexes()) if hasattr(self._theme, "hexes") else {}
        out.update(self._overrides)
        return out

    def series_color(self, index: int) -> str:
        seq = [self._overrides.get("accent") or getattr(self._theme, "accent"),
               self._overrides.get("accent2") or getattr(self._theme, "accent2")]
        seq.extend(self.chart_palette or [])
        return str(seq[int(index) % len(seq)])


def _palette_overrides(theme, palette) -> dict:
    """Normalize an IR palette into token -> hex overrides."""
    if isinstance(palette, Mapping):
        out = {}
        for token, value in palette.items():
            key = _fold(token)
            if key not in _PALETTE_KEYS:
                continue
            if key == "chart_palette":
                if isinstance(value, (list, tuple)):
                    colors = [color for color in
                              (_hex_color(item) for item in value) if color]
                    if colors:
                        out[key] = colors
                continue
            color = _hex_color(value)
            if color is None:
                try:
                    color = _hex_color(getattr(theme, key, None)) or _hex_color(
                        theme.c(key))
                except (AttributeError, KeyError, TypeError, ValueError):
                    color = None
            if color:
                out[key] = color
        return out
    if isinstance(palette, (list, tuple)):
        colors = [color for color in (_hex_color(value) for value in palette) if color]
        if not colors:
            return {}
        out = {"accent": colors[0], "accent2": colors[1] if len(colors) > 1
               else colors[0]}
        if len(colors) > 2:
            out["chart_palette"] = colors[2:]
        return out
    return {}


def _palette_theme(theme, *palettes) -> _ThemeProxy:
    """Layer palette overrides (later ones win) into a non-mutating proxy."""
    overrides: dict = {}
    for palette in palettes:
        if palette:
            overrides.update(_palette_overrides(theme, palette))
    return _ThemeProxy(theme, overrides)


def _scene_layers(value) -> list[dict]:
    """Accept an IR scene_stack (or a single layer dict) as bounded dicts."""
    if isinstance(value, Mapping):
        value = [value]
    if not isinstance(value, (list, tuple)):
        return []
    layers = []
    for item in value[:MAX_LAYERS]:
        layer = _as_mapping(item)
        if layer and _get(layer, "scene", "scene_name", default=None):
            layers.append(dict(layer))
    return layers


def _ensure_layer_opacity(shapes, opacity: float) -> None:
    """Make every color in a layer respect its alpha when it has no alpha."""
    if opacity >= 1.0 or not shapes:
        return
    for shape in shapes:
        for srgb in shape._element.findall(".//" + qn("a:srgbClr")):
            if srgb.find(qn("a:alpha")) is None:
                visuals_mod._alpha(srgb, opacity)


def _reorder_scene_shapes(slide, shapes, front: bool) -> None:
    """Keep declared layer order while honouring the stack's foreground flag."""
    if not shapes:
        return
    tree = slide.shapes._spTree
    for shape in shapes:
        element = shape._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
    if front:
        for shape in shapes:
            tree.append(shape._element)
    else:
        for index, shape in enumerate(shapes):
            tree.insert(min(2 + index, len(tree)), shape._element)


def _default_scene_stack(concept: str, options=None) -> list[dict]:
    """Copy a reference stack and fold the concept's scene options into it."""
    source = _DEFAULT_SCENE_STACKS.get(concept, ())
    options = _as_mapping(options or {})
    variant = _fold(_get(options, "variant", default=""))
    curtain = _fold(_get(options, "curtain", default=""))
    sprite = _fold(_get(options, "sprite", default=""))
    glow = _get(options, "glow", default=None)
    stack = []
    for layer in source:
        item = dict(layer)
        scene = item["scene"]
        if scene == "marquee" and variant in ("bulbs", "curtain", "arrow"):
            item["variant"] = variant
        elif scene == "curtains" and curtain:
            item["variant"] = curtain
        elif scene == "pixel_world" and variant in ("8bit", "16bit", "arcade"):
            item["variant"] = variant
        elif scene == "sprite" and sprite:
            item["sprite"] = sprite
        elif scene == "underwater" and variant in ("reef", "deep", "wave"):
            item["variant"] = variant
        elif scene == "rocket" and variant in ("launch", "orbit", "retro",
                                               "liftoff", "t-minus",
                                               "ignition", "ascent"):
            item["variant"] = "launch" if variant in ("t-minus", "ignition",
                                                      "ascent", "liftoff") else variant
        if glow is not None:
            item.setdefault("glow", glow)
        stack.append(item)
    return stack


def _merge_palettes(*palettes):
    """Combine token/list palettes into one IR-shaped list of overrides."""
    merged: dict = {}
    for palette in palettes:
        if not palette:
            continue
        if isinstance(palette, Mapping):
            for key, value in palette.items():
                merged[_fold(key)] = value
        elif isinstance(palette, (list, tuple)):
            # A color list replaces the accent sequence but keeps token edits.
            colors = [color for color in (_hex_color(value) for value in palette)
                      if color]
            if colors:
                merged["accent"] = colors[0]
                merged["accent2"] = colors[1] if len(colors) > 1 else colors[0]
                if len(colors) > 2:
                    merged["chart_palette"] = colors[2:]
    return merged or None


@dataclasses.dataclass(frozen=True)
class _TextScrim:
    """One palette-owned translucent panel placed behind a text shape."""

    color: str                       # hex paint of the scrim
    ink: str                         # hex text color readable on that paint
    accent: str                      # palette accent (kickers) when readable
    opacity: float
    backdrop: tuple[int, int, int]   # worst-case painted backdrop for WCAG
    dark: bool


def _blend_rgb(foreground, background, opacity: float) -> tuple[int, int, int]:
    return tuple(round(f * opacity + b * (1.0 - opacity))
                 for f, b in zip(foreground, background))


def _contrast_ink(candidates, backdrop) -> str:
    for candidate in candidates:
        hex_value = _hex_color(candidate)
        if hex_value and contrast_ratio(_rgb_tuple(hex_value), backdrop) >= 4.5:
            return hex_value
    return "#FFFFFF" if relative_luminance(backdrop) < 0.18 else "#000000"


def _text_scrim(theme, palette=None) -> _TextScrim:
    """Choose a compact scrim and legible ink from the scene's own palette.

    Dark procedural scenes take a dark scrim and light ink; light scenes take
    a light scrim and dark ink.  ``backdrop`` composites the scrim over the
    least favourable underlying color, so contrast checks stay honest even
    when a bright scene shape sits behind the text.
    """
    proxy = _palette_theme(theme, palette)
    color = _hex_color(proxy.bg) or _hex_color(theme.bg) or "#FFFFFF"
    dark = relative_luminance(_rgb_tuple(color)) < 0.35
    opacity = 0.82 if dark else 0.88
    extreme = (255, 255, 255) if dark else (0, 0, 0)
    backdrop = _blend_rgb(_rgb_tuple(color), extreme, opacity)
    ink = _hex_color(proxy.ink) or ("#FFFFFF" if dark else "#000000")
    if contrast_ratio(_rgb_tuple(ink), backdrop) < 4.5:
        ink = _contrast_ink((theme.ink, theme.bg, "#FFFFFF", "#000000"), backdrop)
    accent = _hex_color(proxy.accent) or ink
    if contrast_ratio(_rgb_tuple(accent), backdrop) < 4.5:
        accent = ink
    return _TextScrim(color, ink, accent, opacity, backdrop, dark)


def _is_text_ground(shape) -> bool:
    """True for a role-owned scrim, never for the slide-wide footer ground."""
    name = str(getattr(shape, "name", "")).lower()
    return "text ground" in name or "text scrim" in name


def _text_ground_rect(builder, shape):
    """Tight padded rectangle for a scrim behind *shape*'s final fitted box."""
    left = max(0.0, shape.left / EMU - .04)
    top = max(0.0, shape.top / EMU - .03)
    width = min(builder.W - left, shape.width / EMU + .08)
    height = min(builder.H - top, shape.height / EMU + .06)
    return left, top, max(.12, width), max(.12, height)


def _place_text_ground(slide, ground, text_shape) -> None:
    """Insert a scrim directly behind its own text, never in front of it."""
    tree = slide.shapes._spTree
    tree.remove(ground._element)
    tree.insert(list(tree).index(text_shape._element), ground._element)


def _adjacent_text_ground(slide, shape):
    """Return the scrim that was inserted directly behind *shape*, if any."""
    shapes = list(slide.shapes)
    try:
        index = shapes.index(shape)
    except ValueError:
        return None
    if index > 0 and _is_text_ground(shapes[index - 1]):
        return shapes[index - 1]
    return None


def _sync_text_ground(builder, ground, shape) -> None:
    """Match a scrim to the text box after ``_ensure_text_fit`` resized it."""
    ground.left, ground.top, ground.width, ground.height = [
        Inches(value) for value in _text_ground_rect(builder, shape)]


def _normalize_text_layers(slide) -> None:
    """Keep all copy above every scrim and connector, in stable role order.

    Scrims are first inserted immediately behind their own text.  When roles
    are added one after another that can leave a later role's scrim in front
    of earlier copy.  Grouping the grounds below the whole text layer removes
    that overlap without changing the painted contrast of any single role.
    """
    tree = slide.shapes._spTree
    shapes = list(slide.shapes)
    grounds = [shape for shape in shapes if _is_text_ground(shape)]
    connectors = [shape for shape in shapes
                  if shape.name.startswith("Deckwright Visual Connector")]
    texts = [shape for shape in shapes
             if getattr(shape, "has_text_frame", False) and shape.text.strip()
             and not shape.name.startswith("Deckwright Footer")]
    if not grounds or not texts:
        return
    for shape in [*grounds, *connectors, *texts]:
        tree.remove(shape._element)
    for shape in [*grounds, *connectors, *texts]:
        tree.append(shape._element)


def _best_text_color(theme, preferred: str, ground: str = "bg") -> str:
    """Pick a catalog color with at least 4.5:1 on the known ground."""
    background = _rgb_tuple(theme.c(ground))
    for token in (preferred, "ink", "bg"):
        try:
            candidate = theme.c(token)
        except (AttributeError, KeyError, ValueError):
            continue
        if contrast_ratio(_rgb_tuple(candidate), background) >= 4.5:
            return token
    return "#000000" if contrast_ratio((0, 0, 0), background) >= 4.5 else "#FFFFFF"


def _clamp_text_runs(shape, minimum: float = _MIN_TEXT_PT) -> None:
    """Enforce the readable floor on every run before any fit is recomputed."""
    if not getattr(shape, "has_text_frame", False):
        return
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.size is not None and run.font.size.pt < minimum:
                run.font.size = Pt(minimum)



def _text_opacity(entry) -> float:
    """Bounded opacity for a visual text node (1.0 means fully opaque)."""
    return min(1.0, max(0.0, _number(_get(entry, "opacity", default=1.0), 1.0)))


def _run_srgb(run):
    """The explicit solid color node of a text run, if it has one."""
    rpr = run._r.get_or_add_rPr()
    fill = rpr.find(qn("a:solidFill"))
    return None if fill is None else fill.find(qn("a:srgbClr"))


def _set_run_opacity(run, opacity: float) -> None:
    """Apply native ``a:alpha`` without rebuilding the run or its language."""
    srgb = _run_srgb(run)
    if srgb is not None:
        visuals_mod._alpha(srgb, opacity)


def _run_alpha(run):
    """Return a run's alpha value, so recoloring can keep intentional fade."""
    srgb = _run_srgb(run)
    if srgb is None:
        return None
    alpha = srgb.find(qn("a:alpha"))
    return None if alpha is None else _number(alpha.get("val", "100000"), 100000.0)


def _set_text_opacity(shape, opacity: float) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            _set_run_opacity(run, opacity)

def _add_text(builder, slide, role, entry, rect: _Rect, *, kind="program",
              scrim=None):
    name_role = _role_name(role)
    shape_name = f"Deckwright Visual {name_role}"
    alias = {"headline": "title", "eyebrow": "kicker", "deck": "subtitle",
             "subhead": "subtitle", "proof": "body", "text": "body",
             "cta": "label"}.get(name_role, name_role)
    parts = _paragraph_parts(entry)
    upper = bool(getattr(builder.style, "title_upper", False) and alias == "title")
    if upper and parts:
        parts = [[{**span, "text": builder._display(str(span.get("text", "")))}
                  for span in group] for group in parts]
    lines = (["".join(str(span.get("text", "")) for span in group)
              for group in parts] if parts else
             [builder._display(line) if upper else line
              for line in _paragraphs(entry)])
    if not lines:
        return None
    size_max = _number(_get(entry, "size", "font_size", "pt", default=None), 0.0)
    if size_max <= 0:
        size_max = _ROLE_PT.get(alias, 14.0)
        if alias == "title" and getattr(builder.style, "title_max_pt", None):
            size_max = float(builder.style.title_max_pt)
    size_max = max(_MIN_TEXT_PT, size_max)
    requested = [_number(span.get("size"), 0.0)
                 for group in parts for span in group]
    fit_cap = size_max
    if requested and all(value > 0 for value in requested):
        fit_cap = min(size_max, max(_MIN_TEXT_PT, max(requested)))
    size = fit_size(lines, rect.w, rect.h, max_pt=fit_cap,
                    min_pt=_TEXT_FIT_MIN_PT)
    span_scale = size / fit_cap if fit_cap else 1.0
    if alias == "kicker":
        font = builder.theme.font_mono
        color = "accent"
        bold = True
    elif alias in ("title", "headline", "subtitle", "quote"):
        font = builder._font(getattr(builder.style, "title_font", "heading"))
        color = "ink"
        bold = alias in ("title", "headline")
    else:
        font = builder.theme.font_body
        color = _color_token(_get(entry, "color", default="ink"), "ink")
        bold = bool(_get(entry, "bold", default=False))
    if _get(entry, "font", default=None):
        font = _span_font(builder, _get(entry, "font"), font)
    if _get(entry, "bold", default=None) is not None:
        bold = bool(_get(entry, "bold"))
    if scrim is not None:
        color = scrim.accent if alias == "kicker" else scrim.ink
    align_name = _fold(_get(entry, "align", default="left"))
    if align_name in ("right", "end"):
        align = PP_ALIGN.RIGHT
    else:
        align = builder._align(align_name)
    tf = builder._tb(slide, rect.x, rect.y, rect.w, rect.h,
                     anchor=(MSO_ANCHOR.MIDDLE
                             if _fold(_get(entry, "variant", default="")) == "sequence"
                             else MSO_ANCHOR.TOP), name=shape_name)
    italic = bool(_get(entry, "italic", default=False))
    if parts:
        for index, group in enumerate(parts):
            para = builder._para(tf, "", font=font, size=size, color=color,
                                 bold=bold, italic=italic, align=align,
                                 first=(index == 0),
                                 space_after=4.0 if index < len(parts) - 1 else 0.0)
            for span_index, span in enumerate(group):
                run = para.runs[0] if span_index == 0 and len(para.runs) == 1 \
                    else para.add_run()
                if span_index:
                    builder._tag_lang(run)
                run.text = str(span.get("text", ""))
                requested_pt = _number(span.get("size"), 0.0)
                span_size = (min(size_max, max(_MIN_TEXT_PT,
                                               requested_pt * span_scale))
                             if requested_pt > 0 else size)
                run.font.name = _span_font(builder, span.get("font"), font)
                run.font.size = Pt(span_size)
                run.font.bold = bool(span.get("bold", bold))
                run.font.italic = bool(span.get("italic", italic))
                run.font.color.rgb = _font_rgb(builder, span.get("color"), color)
    else:
        for index, line in enumerate(lines):
            builder._para(tf, line, font=font, size=size, color=color, bold=bold,
                          italic=italic, align=align, first=(index == 0),
                          space_after=4.0 if index < len(lines) - 1 else 0.0)
    _set_text_opacity(getattr(tf, "_parent", tf), _text_opacity(entry))
    _clamp_text_runs(tf)
    if scrim is not None:
        text_shape = getattr(tf, "_parent", tf)
        _ensure_text_fit(text_shape, builder)
        paras = [paragraph.text.strip() for paragraph in tf.paragraphs
                 if paragraph.text.strip()]
        sizes = [run.font.size.pt for paragraph in tf.paragraphs
                 for run in paragraph.runs if run.font.size]
        point = max(sizes) if sizes else size
        required = needed_height_in(paras, point, text_shape.width / EMU,
                                    para_gap_pt=6.0)
        text_shape.height = Inches(max(.12, min(text_shape.height / EMU,
                                                required + .08)))
        left, top, width, height = _text_ground_rect(builder, text_shape)
        ground = visuals_mod.solid(slide, left, top, width, height,
                                   scrim.color.lstrip("#"), opacity=scrim.opacity,
                                   label=f"Scene Text Ground {name_role}")
        _place_text_ground(slide, ground, text_shape)
    return {"name": shape_name, "role": name_role, "rect": rect,
            "kind": kind, "text": " ".join(lines)}


def _solid_fill_rgb(shape):
    try:
        fill = shape.fill
        if fill.type == MSO_FILL.SOLID:
            return _rgb_tuple(fill.fore_color.rgb)
    except (AttributeError, TypeError, ValueError):
        pass
    return None



def _solid_backdrop_before(shape, slide):
    """Return the nearest fully opaque named panel behind *shape*."""
    shapes = list(slide.shapes)
    try:
        index = shapes.index(shape)
    except ValueError:
        return None
    tolerance = Inches(0.05)
    for prior in reversed(shapes[:index]):
        if "panel" not in prior.name.lower():
            continue
        fill = _solid_fill_rgb(prior)
        if fill is None:
            continue
        alpha = prior._element.find(".//" + qn("a:srgbClr") + "/" + qn("a:alpha"))
        if alpha is not None and int(alpha.get("val", "100000")) < 100000:
            continue
        if (prior.left <= shape.left + tolerance
                and prior.top <= shape.top + tolerance
                and prior.left + prior.width >= shape.left + shape.width - tolerance
                and prior.top + prior.height >= shape.top + shape.height - tolerance):
            return fill
    return None


def _scrim_backdrop_rgb(shape):
    """Worst-case painted color of an existing scrim or translucent panel."""
    fill = _solid_fill_rgb(shape)
    if fill is None:
        return None
    alpha = shape._element.find(".//" + qn("a:srgbClr") + "/" + qn("a:alpha"))
    opacity = 1.0 if alpha is None else min(
        1.0, max(0.0, int(alpha.get("val", "100000")) / 100000.0))
    if opacity >= 0.99999:
        return fill
    extreme = (255, 255, 255) if relative_luminance(fill) < 0.35 else (0, 0, 0)
    return _blend_rgb(fill, extreme, opacity)


def _text_backdrop_before(shape, slide):
    """Reuse an authored panel or one existing scrim, never stack a second."""
    panel = _solid_backdrop_before(shape, slide)
    if panel is not None:
        return panel
    shapes = list(slide.shapes)
    try:
        index = shapes.index(shape)
    except ValueError:
        return None
    tolerance = Inches(0.05)
    for prior in reversed(shapes[:index]):
        # A scrim belongs to the copy directly above it; never borrow one
        # from a different role whose box happens to overlap this text.
        if getattr(prior, "has_text_frame", False) and prior.text.strip():
            break
        if not _is_text_ground(prior):
            continue
        if not (prior.left <= shape.left + tolerance
                and prior.top <= shape.top + tolerance
                and prior.left + prior.width >= shape.left + shape.width - tolerance
                and prior.top + prior.height >= shape.top + shape.height - tolerance):
            continue
        background = _scrim_backdrop_rgb(prior)
        if background is not None:
            return background
    return None


def _best_rgb_on(theme, background, preferred=None):
    candidates = [rgb(preferred)] if preferred else []
    candidates.extend([theme.c("ink"), theme.c("bg"),
                       RGBColor(0, 0, 0), RGBColor(255, 255, 255)])
    return max(candidates, key=lambda color: contrast_ratio(_rgb_tuple(color), background))


def _ensure_text_fit(shape, builder) -> None:
    _clamp_text_runs(shape)
    if not getattr(shape, "has_text_frame", False):
        return
    paras = [paragraph.text.strip() for paragraph in shape.text_frame.paragraphs
             if paragraph.text.strip()]
    if not paras or shape.width <= 0:
        return
    def _max_size() -> float:
        values = [run.font.size.pt for paragraph in shape.text_frame.paragraphs
                  for run in paragraph.runs if run.font.size]
        return max(values) if values else _TEXT_FIT_MIN_PT

    size = _max_size()
    width = shape.width / EMU
    height = shape.height / EMU
    needed = needed_height_in(paras, size, width, para_gap_pt=6.0)
    if needed <= height * 1.05:
        return
    top = shape.top / EMU
    expanded = min(builder.H - top, needed + .08)
    shape.height = Inches(max(.12, expanded))
    if needed > expanded * 1.05:
        # Every run (including explicitly sized rich spans) shares the scale
        # so a slide-bottom clip cannot leave the largest span overflowing.
        ratio = min(1.0, max(_MIN_TEXT_PT / size, expanded * 0.98 / needed))
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.size:
                    run.font.size = Pt(max(_MIN_TEXT_PT,
                                           run.font.size.pt * ratio))
        if needed_height_in(paras, _max_size(), width, para_gap_pt=6.0) \
                > expanded * 1.05:
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if run.font.size:
                        run.font.size = Pt(_MIN_TEXT_PT)


def _secure_visual_text(builder, slide, concept: str, scrim=None) -> None:
    """Guarantee readable text over native concept artwork."""
    for shape in list(slide.shapes):
        if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
            continue
        if shape.name.startswith("Deckwright Footer"):
            continue
        _ensure_text_fit(shape, builder)
        owned = _adjacent_text_ground(slide, shape)
        fill = _solid_fill_rgb(shape)
        if shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX or fill is None:
            background = _text_backdrop_before(shape, slide)
            if background is None:
                base = scrim if scrim is not None else _text_scrim(builder.theme)
                background = base.backdrop
                left, top, width, height = _text_ground_rect(builder, shape)
                ground = visuals_mod.solid(slide, left, top, width, height,
                                           base.color.lstrip("#"),
                                           opacity=base.opacity,
                                           label="Visual Text Ground")
                _place_text_ground(slide, ground, shape)
                owned = ground
        else:
            background = fill
        if owned is not None:
            _sync_text_ground(builder, owned, shape)
        best = _best_rgb_on(builder.theme, background,
                            scrim.ink if scrim is not None else None)
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if not run.text.strip():
                    continue
                alpha = _run_alpha(run)
                try:
                    current = _rgb_tuple(run.font.color.rgb)
                except (AttributeError, TypeError, ValueError):
                    current = None
                if current is None or contrast_ratio(current, background) < 4.5:
                    run.font.color.rgb = best
                    if alpha is not None:
                        _set_run_opacity(run, alpha / 100000.0)
    for shape in slide.shapes:
        if getattr(shape, "has_chart", False):
            c_nv_pr = shape._element.find(
                ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
            if c_nv_pr is not None and not c_nv_pr.get("descr"):
                builder._set_alt(shape, f"{concept.replace('_', ' ')} chart")
    if builder.style.footer_mode != "none":
        top = max(0.0, min(6.75, builder.style.footer_y - .12))
        ground = visuals_mod.solid(slide, 0, top, builder.W, builder.H - top,
                                   str(builder.theme.c("bg")),
                                   label="Visual Footer Ground")
        # Furniture stays behind existing CTA/footnote text and ahead of the
        # footer shapes appended by ``builder._footer``.
        tree = slide.shapes._spTree
        first_text = next((shape._element for shape in slide.shapes
                           if shape is not ground
                           and getattr(shape, "has_text_frame", False)
                           and shape.text.strip()), None)
        if first_text is not None:
            tree.remove(ground._element)
            tree.insert(list(tree).index(first_text), ground._element)


def _raise_program_connectors(slide) -> None:
    """Keep connectors above opaque text grounds but below every text glyph."""
    tree = slide.shapes._spTree
    connectors = [shape for shape in slide.shapes
                  if shape.name.startswith("Deckwright Visual Connector")]
    texts = [shape for shape in slide.shapes
             if shape.name.startswith("Deckwright Visual ")
             and not shape.name.startswith("Deckwright Visual Connector")
             and getattr(shape, "has_text_frame", False) and shape.text.strip()]
    if not connectors or not texts:
        return
    for shape in [*connectors, *texts]:
        tree.remove(shape._element)
    for shape in [*connectors, *texts]:
        tree.append(shape._element)


# --------------------------------------------------------------------------- #
# concept dispatch
# --------------------------------------------------------------------------- #

def _concept_pool(builder, slide, concept, data, area, deps, seed, regions=None,
                  scene=None):
    scene = scene or _SCENE_BY_CONCEPT.get(concept, concept)
    roles = _get(data, "roles", default={}) or {}
    options = dict(_get(data, "options", default={}) or {})
    options.setdefault("concept", concept)
    options.setdefault("scene", scene)
    region = (area.x, area.y, area.w, area.h)
    return {
        "builder": builder, "b": builder, "deck": builder,
        "slide": slide, "canvas": slide, "concept": concept,
        "concept_name": concept, "name": scene, "scene": scene,
        "scene_name": scene, "spec": data, "visual_spec": data,
        "normalized": data, "plan": data, "layout_plan": data,
        "roles": roles, "texts": roles, "text_roles": roles,
        "options": options, "program": _get(data, "nodes", default=[]),
        "area": area, "bounds": area, "rect": area, "region": region,
        "frame": area, "theme": builder.theme, "style": builder.style,
        "language": builder.language, "seed": seed, "regions": regions or {},
        "text_regions": regions or {},
        "density": options.get("density", "medium"),
        "foreground": options.get("foreground", True),
        "nodes": _get(data, "nodes", default=[]),
    }


def _concept_entry(name, deps):
    catalog = getattr(deps.concepts, "CONCEPTS", {})
    if isinstance(catalog, Mapping):
        return catalog.get(name)
    if isinstance(catalog, (list, tuple)):
        for item in catalog:
            if _fold(_get(item, "name", "id", "key", default="")) == name:
                return item
    try:
        return _invoke(getattr(deps.concepts, "get_concept"),
                       {"name": name, "concept": name, "concept_name": name}, (name,))
    except (KeyError, ValueError, TypeError):
        return None


def _concept_family(name, entry, deps) -> str:
    if name in SCENE_CONCEPTS:
        return "scene"
    if isinstance(entry, str):
        family = _fold(entry)
    else:
        mapping = _as_mapping(entry)
        family = _fold(_get(mapping, "family", "category", "kind", "type",
                            "group", default=""))
        tags = _get(mapping, "tags", "families", default=[])
        if isinstance(tags, (list, tuple)):
            family = family or " ".join(_fold(tag) for tag in tags)
    if name in set(getattr(deps.editorial_concepts, "CONCEPTS", ()) or ()):
        return "editorial"
    if name in set(getattr(deps.graphic_concepts, "CONCEPTS", ()) or ()):
        return "graphic"
    if "editorial" in family:
        return "editorial"
    if "graphic" in family or "diagram" in family:
        return "graphic"
    return "graphic"


def _validate_concept(name, deps, roles=None, options=None):
    fn = getattr(deps.concepts, "validate_concept", None)
    if fn is None:
        return
    roles, options = roles or {}, options or {}
    try:
        ok = _invoke(fn, {"name": name, "concept": name, "concept_name": name,
                          "roles": roles, "options": options},
                     (name, roles, options))
        if ok is False:
            raise VisualCompilerError(f"Unknown or invalid concept: {name!r}.")
    except VisualCompilerError:
        raise
    except (ValueError, KeyError, TypeError) as exc:
        raise VisualCompilerError(f"Invalid concept {name!r}: {exc}") from exc
    return ok


def _text_regions(result, w: float, h: float) -> dict[str, _Rect]:
    """Pull role -> rectangle mappings out of a scene/layout result."""
    out: dict[str, _Rect] = {}
    if result is None or isinstance(result, bool):
        return out
    mapping = _as_mapping(result)
    candidates = [mapping]
    for key in ("text_regions", "regions", "safe_regions", "zones", "layout"):
        nested = _get(mapping, key, default=None)
        if nested is None:
            continue
        candidates.append(_as_mapping(nested) if isinstance(nested, Mapping)
                          else {"_list": nested})
    for attr in ("text_regions", "regions"):
        nested = getattr(result, attr, None)
        if nested is not None:
            candidates.append(_as_mapping(nested) if isinstance(nested, Mapping)
                              else {"_list": nested})
    raw_list = []
    for cand in candidates:
        nested = cand.get("_list")
        if isinstance(nested, (list, tuple)):
            raw_list.extend(nested)
    for cand in candidates:
        for key, value in cand.items():
            if key == "_list" or not isinstance(value, (Mapping, tuple, list)) \
                    and not hasattr(value, "x"):
                continue
            rect = _coerce_rect(value, w, h)
            if rect.w > 0 and rect.h > 0:
                out[_role_name(key)] = rect
    for item in raw_list:
        entry = _as_mapping(item)
        if not entry or not any(k in entry for k in
                                ("role", "name", "id", "rect", "region", "bounds")):
            continue
        role = _get(entry, "role", "name", "id", "text_role", default="body")
        raw = _get(entry, "rect", "region", "bounds", "area", default=item)
        out[_role_name(role)] = _coerce_rect(raw, w, h)
    return out


def _scene_text_regions(shapes, roles, builder, area: _Rect) -> dict[str, _Rect]:
    """Choose the least-occluded candidate band for each role, deterministically.

    ``render_scene`` returns native shapes, not a text plan. We measure how
    much of each safe band those shapes cover and hand the quietest band to
    the highest-priority role first.
    """
    boxes = []
    for shape in shapes or []:
        try:
            boxes.append((shape.left / EMU, shape.top / EMU,
                          shape.width / EMU, shape.height / EMU))
        except (AttributeError, TypeError, ZeroDivisionError):
            continue
    candidates = {}
    for name in ("top", "bottom", "left", "right", "center",
                 "top_left", "top_right", "bottom_left", "bottom_right"):
        candidates[name] = _anchor_rect(name, 1.0, area, builder.W, builder.H)

    def coverage(rect: _Rect) -> float:
        total = 0.0
        for bx, by, bw, bh in boxes:
            ix = max(0.0, min(rect.x + rect.w, bx + bw) - max(rect.x, bx))
            iy = max(0.0, min(rect.y + rect.h, by + bh) - max(rect.y, by))
            total += ix * iy
        return min(1.0, total / max(0.01, rect.w * rect.h))

    ordered_roles = sorted(roles, key=lambda role: (
        _ROLE_ORDER.get(role, 8), role))
    out: dict[str, _Rect] = {}
    used: set[str] = set()
    for role in ordered_roles:
        preferred = _ROLE_ANCHOR.get(role, "center")
        names = [preferred] + [name for name in candidates if name != preferred]
        chosen = min(names, key=lambda name: (
            coverage(candidates[name]), 1.0 if name in used else 0.0, name))
        used.add(chosen)
        out[role] = candidates[chosen]
    return out


def _scene_role_regions(concept, roles, builder) -> dict[str, _Rect]:
    """Content-aware bands for the four procedural scene concepts."""
    presets = {
        "theater_marquee": {
            "kicker": (2.0, .58, 3.40, .24),
            "eyebrow": (2.0, .92, 9.33, .55),
            "headline": (1.45, 1.62, 10.43, 2.15),
            "detail": (2.30, 4.28, 8.73, .72),
        },
        "pixel_boss": {
            "kicker": (.90, .54, 3.40, .24),
            "eyebrow": (.90, .82, 11.50, .55),
            "headline": (.90, 1.55, 7.20, 2.05),
            "detail": (.90, 5.55, 7.20, .82),
        },
        "underwater_world": {
            "kicker": (.90, .72, 3.45, .44),
            "eyebrow": (4.60, .72, 3.70, .44),
            "headline": (.90, 1.48, 7.40, 2.05),
            "detail": (.90, 4.05, 7.40, .82),
        },
        "rocket_liftoff": {
            "kicker": (.90, .68, 3.45, .44),
            "eyebrow": (4.60, .68, 3.70, .44),
            "headline": (.90, 1.42, 7.20, 2.10),
            "detail": (.90, 4.10, 7.20, .85),
        },
    }
    area = _Rect(SAFE_X, SAFE_Y + .45, builder.W - 2 * SAFE_X,
                 builder.H - SAFE_Y - .45 - (builder.H - SAFE_BOTTOM))
    out = {}
    for role in roles:
        raw = presets.get(concept, {}).get(role)
        if raw is None:
            out[role] = _anchor_rect(_ROLE_ANCHOR.get(role, "center"), 1.0,
                                     area, builder.W, builder.H)
        else:
            out[role] = _Rect(*raw).clipped(builder.W, builder.H)
    return out
def _render_scene_stack(builder, slide, label, layers, rect: _Rect, deps,
                        seed, *, palette=None, base_options=None,
                        default_foreground: bool = True) -> list:
    """Render ordered scene layers natively; return their shapes bottom-to-top."""
    render = getattr(getattr(deps, "procedural_scenes", None), "render_scene", None)
    if not callable(render):
        raise VisualCompilerError("Procedural scene renderer is unavailable.")
    scenes = getattr(deps.procedural_scenes, "SCENE_LIBRARY", None)
    if not isinstance(scenes, Mapping):
        raise VisualCompilerError("Procedural scene library is unavailable.")
    base_options = _as_mapping(base_options or {})
    stack_layers = _scene_layers(layers)
    placed: list[tuple[object, bool]] = []
    all_shapes: list = []
    for index, layer in enumerate(stack_layers):
        scene = _fold(_get(layer, "scene", "scene_name", default=""))
        if scene not in scenes:
            raise VisualCompilerError(
                f"Unknown procedural scene in {label!r}: {scene!r}.")
        raw_options = dict(base_options)
        raw_options.update(layer)
        for key in ("scene", "scene_name", "palette", "seed", "foreground",
                    "variant_name", "density_name"):
            raw_options.pop(key, None)
        if len(stack_layers) > 1:
            # Concept-level hints belong to one named layer, not every layer.
            for key in ("variant", "sprite"):
                if key in raw_options and key not in layer:
                    raw_options.pop(key)
        variant = _fold(_get(layer, "variant", "motif", "style", default=""))
        # Keep concept variants (``8bit``, ``open``, ...) intact: the scene
        # renderer validates them itself; the program helper is stricter.
        options = {}
        for key in ("intensity", "glow", "depth", "launch", "sprite"):
            value = _get(raw_options, key, default=None)
            if value is not None and value != "":
                options[key] = value
        if variant:
            if scene == "sprite" and variant in ("star", "boss", "player",
                                                 "crowd"):
                options["sprite"] = variant
            else:
                options["variant"] = variant
        opacity = min(1.0, max(0.0, _number(
            _get(layer, "opacity", "alpha", default=1.0), 1.0)))
        options["opacity"] = opacity
        density = _fold(_get(layer, "density", "detail", default="")) or \
            _fold(_get(base_options, "density", default="")) or \
            _fold(scenes[scene].get("default_density", "medium"))
        layer_seed = _fold(_get(layer, "seed", default="")) or scene
        scene_seed = f"{seed}.{label}.L{index + 1}.{layer_seed}"
        foreground = bool(_get(layer, "foreground", default=default_foreground))
        proxy = _palette_theme(builder.theme, palette, _get(layer, "palette",
                                                            default=None))
        pool = {
            "builder": builder, "b": builder, "slide": slide, "canvas": slide,
            "theme": proxy, "style": builder.style, "concept": label,
            "name": scene, "scene": scene, "scene_name": scene,
            "spec": layer, "options": options, "seed": scene_seed,
            "region": (rect.x, rect.y, rect.w, rect.h), "density": density,
            "foreground": foreground,
        }
        before = {shape._element for shape in slide.shapes}
        try:
            result = _invoke(render, pool,
                             (slide, proxy, builder.style, scene, options,
                              scene_seed))
        except VisualCompilerError:
            raise
        except (ValueError, TypeError, KeyError, RuntimeError,
                AttributeError) as exc:
            raise VisualCompilerError(
                f"Scene {label!r} layer {scene!r} failed: {exc}") from exc
        if isinstance(result, bool) and not result:
            raise VisualCompilerError(
                f"Scene {label!r} layer {scene!r} could not be rendered.")
        shapes = [shape for shape in slide.shapes
                  if shape._element not in before]
        _ensure_layer_opacity(shapes, opacity)
        for shape in shapes:
            placed.append((shape, foreground))
            all_shapes.append(shape)
    if not all_shapes:
        return []
    # Each layer keeps its own plane: background layers stay behind shapes
    # that already existed, foreground layers stay above them.  Both planes
    # preserve the declared bottom-to-top order inside the stack.
    behind = [shape for shape, foreground in placed if not foreground]
    above = [shape for shape, foreground in placed if foreground]
    _reorder_scene_shapes(slide, behind, False)
    _reorder_scene_shapes(slide, above, True)
    for index, (shape, _) in enumerate(placed, 1):
        c_nv_pr = shape._element.find(
            ".//{http://schemas.openxmlformats.org/"
            "presentationml/2006/main}cNvPr")
        if c_nv_pr is None or not c_nv_pr.get("descr"):
            builder._set_alt(shape, f"{label.replace('_', ' ')} scene layer {index}")
    if len(slide.shapes) > MAX_SHAPES:
        raise VisualCompilerError(
            f"Visual slide exceeds the {MAX_SHAPES}-shape budget "
            f"({len(slide.shapes)} shapes).")
    return all_shapes


def _render_concept_scene(builder, slide, concept, data, deps, seed,
                          environment=None):
    scene = _SCENE_BY_CONCEPT.get(concept, concept)
    scenes = getattr(deps.procedural_scenes, "SCENE_LIBRARY", None)
    if isinstance(scenes, Mapping) and scene not in scenes:
        raise VisualCompilerError(f"Unknown procedural scene: {concept!r} ({scene!r}).")
    env = _as_mapping(environment or _get(data, "environment", default={}))
    options = _get(data, "options", default={}) or {}
    layers = _scene_layers(_get(env, "scene_stack", default=None))
    if not layers:
        layers = (_default_scene_stack(concept, options) if concept in SCENE_CONCEPTS
                  else [{"scene": scene}])
    bleed = concept in SCENE_CONCEPTS or bool(
        _get(env, "full_bleed", "bleed", default=False))
    if bleed:
        area = _Rect(0.0, 0.0, builder.W, builder.H)
    else:
        area = _Rect(SAFE_X, SAFE_Y + 0.45, builder.W - 2 * SAFE_X,
                     builder.H - SAFE_Y - 0.45 - (builder.H - SAFE_BOTTOM))
    palette = _merge_palettes(_LAYERED_PALETTES.get(concept),
                              _get(env, "palette", default=None))
    stack_foreground = _get(env, "foreground", default=None)
    _render_scene_stack(
        builder, slide, concept, layers, area, deps, seed, palette=palette,
        base_options=options,
        default_foreground=(False if stack_foreground is None
                            else bool(stack_foreground)))
    roles = [_role_name(role) for role in
             (_get(data, "roles", default={}) or {})]
    return _scene_role_regions(concept, roles, builder)


def _dispatch_layout(builder, slide, concept, data, deps, seed, family):
    area = _Rect(SAFE_X, SAFE_Y + 0.45, builder.W - 2 * SAFE_X,
                 builder.H - SAFE_Y - 0.45 - (builder.H - SAFE_BOTTOM))
    candidates = []
    preferred = (("editorial", deps.editorial_concepts, "build_editorial_layout")
                 if family == "editorial" else
                 ("graphic", deps.graphic_concepts, "build_graphic_layout"))
    fallback = (("graphic", deps.graphic_concepts, "build_graphic_layout")
                if family == "editorial" else
                ("editorial", deps.editorial_concepts, "build_editorial_layout"))
    for family_name, module, function_name in (preferred, fallback):
        fn = getattr(module, function_name, None)
        if fn is None:
            continue
        candidates.append((family_name, fn))
    last_error = None
    for family_name, fn in candidates:
        before = len(slide.shapes)
        try:
            result = _invoke(fn, _concept_pool(builder, slide, concept, data, area,
                                               deps, seed),
                             (slide, builder.theme, builder.style, concept,
                              _get(data, "roles", default={}) or {},
                              dict(_get(data, "options", default={}) or {})))
        except (ValueError, TypeError, KeyError, RuntimeError) as exc:
            last_error = exc
            for shape in list(slide.shapes)[before:]:
                slide.shapes._spTree.remove(shape._element)
            continue
        if result is False:
            last_error = ValueError("layout builder declined the concept")
            for shape in list(slide.shapes)[before:]:
                slide.shapes._spTree.remove(shape._element)
            continue
        plan = _as_mapping(result)
        regions = _text_regions(_get(plan, "regions", default=None),
                                builder.W, builder.H)
        metadata = _get(plan, "metadata", default={}) or {}
        owned = {_role_name(role) for role in
                 (_get(metadata, "owned_roles", default=[]) or [])}
        plan_names = _get(plan, "names", default={}) or {}
        if isinstance(plan_names, Mapping):
            owned.update(_role_name(role) for role in plan_names)
        owned.update(_created_roles(slide))
        return regions, owned
    raise VisualCompilerError(
        f"Concept {concept!r} has no usable layout: {last_error}")


# --------------------------------------------------------------------------- #
# bounded program solver
# --------------------------------------------------------------------------- #

def _shape_type(name, default="rounded_rectangle"):
    token = _fold(name) or default
    aliases = {"rect": "rectangle", "box": "rectangle", "round_rect": "rounded_rectangle",
               "circle": "oval", "ellipse": "oval", "triangle": "isosceles_triangle"}
    token = aliases.get(token, token)
    return getattr(MSO_SHAPE, token.upper(), MSO_SHAPE.ROUNDED_RECTANGLE)


# --------------------------------------------------------------------------- #
# dynamic visual IR props: native fills, shadows, clips and routes
# --------------------------------------------------------------------------- #

def _hex_token(theme, value, default: str = "accent") -> str:
    """Resolve a theme token or ``#RRGGBB`` literal to uppercase hex."""
    token = str(value or "").strip() or default
    if token.startswith("#"):
        red, green, blue = _rgb_tuple(token)
        return f"{red:02X}{green:02X}{blue:02X}"
    try:
        return str(theme.c(_color_token(token, default))).lstrip("#").upper()
    except (AttributeError, KeyError, TypeError, ValueError):
        return str(theme.c(default)).lstrip("#").upper()


def _mix_hex(first: str, second: str, amount: float) -> str:
    left, right = _rgb_tuple(first), _rgb_tuple(second)
    return "".join(f"{round(a + (b - a) * amount):02X}"
                   for a, b in zip(left, right))


def _replace_fill(shape, node) -> None:
    """Put *node* in DrawingML's fill slot (after geometry, before line)."""
    sp_pr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
                "a:pattFill", "a:grpFill"):
        for old in list(sp_pr.findall(qn(tag))):
            sp_pr.remove(old)
    index = 0
    for position, child in enumerate(list(sp_pr)):
        index = position + 1
        if child.tag in {qn("a:ln"), qn("a:effectLst"), qn("a:scene3d"),
                         qn("a:sp3d"), qn("a:extLst")}:
            index = position
            break
    sp_pr.insert(index, node)


def _gradient_fill_xml(shape, colors, opacity: float, kind: str,
                       angle: float) -> None:
    """Write every authored stop as a native DrawingML gradient stop."""
    grad = etree.Element(qn("a:gradFill"))
    grad.set("rotWithShape", "1")
    stops = etree.SubElement(grad, qn("a:gsLst"))
    last = len(colors) - 1
    for index, color in enumerate(colors):
        position = (0 if index == 0 else 100000 if index == last
                    else round(index * 100000 / last))
        stop = etree.SubElement(stops, qn("a:gs"))
        stop.set("pos", str(position))
        srgb = etree.SubElement(stop, qn("a:srgbClr"))
        srgb.set("val", color)
        visuals_mod._alpha(srgb, opacity)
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
    _replace_fill(shape, grad)


def _apply_gradient(shape, spec, theme) -> None:
    if not isinstance(spec, Mapping):
        return
    colors = [str(color).strip() for color in (spec.get("colors") or [])
              if str(color).strip()][:4]
    if len(colors) < 2:
        return
    stops = [_hex_token(theme, color) for color in colors]
    opacity = min(1.0, max(0.0, _number(spec.get("opacity"), 1.0)))
    kind = "radial" if _fold(spec.get("kind")) == "radial" else "linear"
    _gradient_fill_xml(shape, stops, opacity, kind,
                       _number(spec.get("angle"), 0.0))


def _apply_pattern(shape, spec, theme) -> None:
    if not isinstance(spec, Mapping):
        return
    kind = _fold(spec.get("kind")) or "halftone"
    density = min(1.0, max(0.0, _number(spec.get("density"), .5)))
    presets = {
        "halftone": ("pct5", "pct10", "pct25", "pct40", "pct60"),
        "grid": ("smGrid", "smGrid", "lgGrid", "lgGrid", "lgGrid"),
        "stripes": ("horz", "horz", "vert", "wdDnDiag", "dkDnDiag"),
    }
    options = presets.get(kind, presets["halftone"])
    preset = options[min(len(options) - 1, int(density * len(options)))]
    fill = etree.Element(qn("a:pattFill"))
    fill.set("prst", preset)
    for tag, color in (("a:fgClr", _hex_token(theme, spec.get("color"), "accent")),
                       ("a:bgClr", _hex_token(theme, "bg", "bg"))):
        parent = etree.SubElement(fill, qn(tag))
        srgb = etree.SubElement(parent, qn("a:srgbClr"))
        srgb.set("val", color)
    _replace_fill(shape, fill)


def _apply_shadow(shape, spec, theme) -> None:
    if spec is None or spec is False:
        return
    if isinstance(spec, str):
        if _fold(spec) in ("none", "false", ""):
            return
        spec = {"blur": 0 if _fold(spec) == "hard" else 6,
                "distance": 4, "angle": 45, "color": "ink"}
    elif isinstance(spec, bool):
        spec = {}
    if not isinstance(spec, Mapping):
        return
    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    effects = sp_pr.find(qn("a:effectLst"))
    if effects is None:
        effects = etree.Element(qn("a:effectLst"))
        index = len(sp_pr)
        for position, child in enumerate(list(sp_pr)):
            if child.tag in {qn("a:scene3d"), qn("a:sp3d"), qn("a:extLst")}:
                index = position
                break
        sp_pr.insert(index, effects)
    for old in effects.findall(qn("a:outerShdw")):
        effects.remove(old)
    shadow = etree.SubElement(effects, qn("a:outerShdw"))
    blur = min(24.0, max(0.0, _number(spec.get("blur"), 6.0)))
    distance = min(20.0, max(0.0, _number(spec.get("distance"), 4.0)))
    angle = min(360.0, max(0.0, _number(spec.get("angle"), 45.0)))
    opacity = min(1.0, max(0.0, _number(spec.get("opacity"), .35)))
    shadow.set("blurRad", str(int(Pt(blur))))
    shadow.set("dist", str(int(Pt(distance))))
    shadow.set("dir", str(int(round(angle * 60000)) % 21600000))
    shadow.set("algn", "ctr")
    shadow.set("rotWithShape", "0")
    srgb = etree.SubElement(shadow, qn("a:srgbClr"))
    srgb.set("val", _hex_token(theme, spec.get("color"), "ink"))
    visuals_mod._alpha(srgb, opacity)


def _apply_shape_style(shape, entry, theme) -> None:
    """Render shape `gradient`, `pattern` and `shadow` props as native XML."""
    if shape._element.tag != qn("p:sp"):
        return  # never replace a picture's blipFill with a paint fill
    _apply_gradient(shape, _get(entry, "gradient", default=None), theme)
    _apply_pattern(shape, _get(entry, "pattern", default=None), theme)
    _apply_shadow(shape, _get(entry, "shadow", default=None), theme)


def _set_clip_geometry(shape, clip) -> None:
    preset = _CLIP_PRESETS.get(_fold(clip))
    if not preset:
        return
    geometry = shape._element.spPr.find(qn("a:prstGeom"))
    if geometry is None:
        return
    geometry.set("prst", preset)
    if _fold(clip) == "pill":
        adjustments = geometry.find(qn("a:avLst"))
        if adjustments is None:
            adjustments = etree.SubElement(geometry, qn("a:avLst"))
        for old in adjustments.findall(qn("a:gd")):
            adjustments.remove(old)
        guide = etree.SubElement(adjustments, qn("a:gd"))
        guide.set("name", "adj")
        guide.set("fmla", "val 50000")


def _rotated_bounds(rect: _Rect, rotation: float) -> _Rect:
    radians = math.radians(rotation)
    cosine, sine = abs(math.cos(radians)), abs(math.sin(radians))
    half_w, half_h = rect.w / 2, rect.h / 2
    span_w = half_w * cosine + half_h * sine
    span_h = half_w * sine + half_h * cosine
    center_x, center_y = rect.x + half_w, rect.y + half_h
    return _Rect(center_x - span_w, center_y - span_h,
                 span_w * 2, span_h * 2)


def _fit_rotated_rect(rect: _Rect, rotation: float, w: float, h: float) -> _Rect:
    """Keep a rotated shape's axis-aligned footprint on the slide."""
    if not rotation:
        return rect.clipped(w, h)
    bounds = _rotated_bounds(rect, rotation)
    center_x = min(max(rect.x + rect.w / 2, bounds.w / 2),
                   max(bounds.w / 2, w - bounds.w / 2))
    center_y = min(max(rect.y + rect.h / 2, bounds.h / 2),
                   max(bounds.h / 2, h - bounds.h / 2))
    factor = min(1.0, w / max(bounds.w, .01), h / max(bounds.h, .01))
    new_w, new_h = max(.12, rect.w * factor), max(.12, rect.h * factor)
    return _Rect(center_x - new_w / 2, center_y - new_h / 2,
                 new_w, new_h).clipped(w, h)


def _apply_transform(shape, entry, rect: _Rect, builder) -> _Rect:
    """Apply illustration `transform` and clip; return the actual geometry."""
    transform = _get(entry, "transform", default=None)
    clip = _get(transform, "clip", default=None)
    if clip is None:
        clip = _get(entry, "clip", default=None)
    _set_clip_geometry(shape, clip)
    if not isinstance(transform, Mapping):
        return rect.clipped(builder.W, builder.H)
    rotation = min(360.0, max(-360.0, _number(transform.get("rotation"), 0.0)))
    flip_h = bool(transform.get("flip_h", False))
    flip_v = bool(transform.get("flip_v", False))
    if not (rotation or flip_h or flip_v):
        return rect.clipped(builder.W, builder.H)
    fitted = _fit_rotated_rect(rect, rotation, builder.W, builder.H)
    shape.left, shape.top = Inches(fitted.x), Inches(fitted.y)
    shape.width, shape.height = Inches(fitted.w), Inches(fitted.h)
    shape.rotation = rotation
    xfrm = shape._element.spPr.find(qn("a:xfrm"))
    if xfrm is not None:
        if flip_h:
            xfrm.set("flipH", "1")
        if flip_v:
            xfrm.set("flipV", "1")
    return fitted


def _shape_rect(shape) -> _Rect:
    return _Rect(shape.left / EMU, shape.top / EMU,
                 shape.width / EMU, shape.height / EMU)


def _union_rect(rects: list[_Rect]) -> _Rect:
    x = min(rect.x for rect in rects)
    y = min(rect.y for rect in rects)
    right = max(rect.x + rect.w for rect in rects)
    bottom = max(rect.y + rect.h for rect in rects)
    return _Rect(x, y, max(0.12, right - x), max(0.12, bottom - y))


def _apply_illustration_effects(builder, slide, shapes, entry,
                                rect: _Rect) -> _Rect:
    """Transform a composite illustration as one unit, never per component."""
    if not shapes:
        return rect
    clip = _get(entry, "clip", default=None)
    transform = _get(entry, "transform", default=None)
    if clip is None and isinstance(transform, Mapping):
        clip = _get(transform, "clip", default=None)
    if len(shapes) == 1:
        return _apply_transform(shapes[0], entry, rect, builder)
    if not clip and not isinstance(transform, Mapping):
        return rect

    bounds = _union_rect([_shape_rect(shape) for shape in shapes])
    rotation = min(360.0, max(-360.0,
                              _number(_get(transform, "rotation", default=0.0),
                                      0.0))) if isinstance(transform, Mapping) else 0.0
    flip_h = bool(_get(transform, "flip_h", default=False)) \
        if isinstance(transform, Mapping) else False
    flip_v = bool(_get(transform, "flip_v", default=False)) \
        if isinstance(transform, Mapping) else False
    fitted = (_fit_rotated_rect(bounds, rotation, builder.W, builder.H)
              if (rotation or flip_h or flip_v)
              else bounds.clipped(builder.W, builder.H))

    group = None
    if rotation or flip_h or flip_v:
        group = slide.shapes.add_group_shape(shapes)
        group.name = "Deckwright Illustration Composite"
        builder._set_alt(group, str(_get(entry, "label", "alt",
                                         default="Composite illustration")))
        group.left, group.top = Inches(fitted.x), Inches(fitted.y)
        group.width, group.height = Inches(fitted.w), Inches(fitted.h)
        group.rotation = rotation
        xfrm = group._element.grpSpPr.find(qn("a:xfrm"))
        if xfrm is not None:
            if flip_h:
                xfrm.set("flipH", "1")
            if flip_v:
                xfrm.set("flipV", "1")

    if clip:
        frame = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(fitted.x), Inches(fitted.y),
            Inches(fitted.w), Inches(fitted.h))
        frame.name = "Deckwright Illustration Composite Clip"
        frame.fill.background()
        frame.line.fill.background()
        _set_clip_geometry(frame, clip)
        frame.rotation = rotation
        clip_xfrm = frame._element.spPr.find(qn("a:xfrm"))
        if clip_xfrm is not None:
            if flip_h:
                clip_xfrm.set("flipH", "1")
            if flip_v:
                clip_xfrm.set("flipV", "1")
        builder._set_alt(frame, "Composite illustration clip")
        tree = slide.shapes._spTree
        target = group._element if group is not None else shapes[0]._element
        tree.remove(frame._element)
        tree.insert(list(tree).index(target), frame._element)
    return fitted


def _scale_group(rects: dict, anchors: list, area: _Rect, w: float, h: float) -> dict:
    """Assign non-overlapping slots to nodes sharing an anchor."""
    groups: dict[str, list[int]] = {}
    for idx, anchor in anchors:
        groups.setdefault(anchor, []).append(idx)
    out = {}
    for anchor, members in groups.items():
        if len(members) == 1:
            out[members[0]] = rects[members[0]]
            continue
        first = rects[members[0]]
        horizontal = first.w >= first.h
        for slot, idx in enumerate(members):
            base = rects[idx]
            if horizontal:
                part_w = base.w / len(members)
                out[idx] = _Rect(base.x + slot * part_w + 0.02, base.y + 0.02,
                                 max(0.12, part_w - 0.04), max(0.12, base.h - 0.04))
            else:
                part_h = base.h / len(members)
                out[idx] = _Rect(base.x + 0.02, base.y + slot * part_h + 0.02,
                                 max(0.12, base.w - 0.04), max(0.12, part_h - 0.04))
    return out


def _scene_key(value, deps) -> str:
    """Normalize a program scene/variant hint to a library scene name."""
    key = _fold(value)
    if not key:
        return ""
    key = _SCENE_BY_CONCEPT.get(key, _PROGRAM_SCENE_ALIASES.get(key, key))
    library = getattr(getattr(deps, "procedural_scenes", None), "SCENE_LIBRARY", None)
    if isinstance(library, Mapping):
        return key if key in library else ""
    return key


def _program_scene(node, deps) -> tuple[str, str]:
    """Return ``(scene, variant)``; a bare known variant may name the scene."""
    scene = _scene_key(_get(node, "scene", "scene_name", default=None), deps)
    variant = _get(node, "variant", "motif", "style", default=None)
    text = "" if variant is None else str(variant)
    if not scene and text:
        candidate = _scene_key(text, deps)
        if candidate:
            return candidate, ""
    return scene, text


def _program_scene_options(node, scene: str, variant: str, deps) -> dict:
    options = {}
    for key in ("variant", "density", "intensity", "opacity", "glow", "depth",
                "launch", "sprite"):
        value = _get(node, key, default=None)
        if value is not None and value != "":
            options[key] = value
    if variant and "variant" not in options:
        options["variant"] = variant
    catalog_fn = getattr(getattr(deps, "procedural_scenes", None),
                         "scene_catalog", None)
    allowed: set[str] = set()
    if callable(catalog_fn):
        try:
            catalog = catalog_fn()
            row = _get(catalog, "by_name", default={}).get(scene, {})
            allowed = set(_get(row, "variants", default=[]) or [])
        except (TypeError, ValueError, AttributeError):
            allowed = set()
    requested = _fold(options.get("variant", "default")) or "default"
    if allowed and requested not in allowed:
        # Named sprites (``star``, ``boss``, ``player``, ...) are sprite data,
        # not scene variants; keep the hint without failing the whole build.
        if scene == "sprite":
            options["sprite"] = requested
        options.pop("variant", None)
    return options


def _render_program_scene(builder, slide, node, rect: _Rect, scene: str,
                          variant: str, deps, seed, label: str,
                          background: bool, environment=None) -> list:
    render = getattr(getattr(deps, "procedural_scenes", None),
                     "render_scene", None)
    if not callable(render):
        raise VisualCompilerError("Procedural scene renderer is unavailable.")
    env = _as_mapping(environment or {})
    palette = _merge_palettes(_get(env, "palette", default=None),
                              _get(node, "palette", default=None))
    layers = _scene_layers(_get(node, "scene_stack", "layers", default=None))
    if layers:
        if variant and not any(_get(layer, "variant", default=None)
                               for layer in layers):
            layers[0]["variant"] = variant
        return _render_scene_stack(builder, slide, label, layers, rect, deps,
                                   seed, palette=palette, base_options=node,
                                   default_foreground=not background)
    options = _program_scene_options(node, scene, variant, deps)
    node_id = str(_get(node, "id", "key", default="scene"))
    scene_seed = f"{seed}.{node_id}"
    proxy = _palette_theme(builder.theme, palette)
    pool = {
        "slide": slide, "canvas": slide, "theme": proxy,
        "style": builder.style, "name": scene, "scene": scene,
        "scene_name": scene, "options": options, "seed": scene_seed,
        "region": (rect.x, rect.y, rect.w, rect.h),
        "density": options.get("density"), "foreground": not background,
    }
    try:
        shapes = _invoke(render, pool, (slide, proxy, builder.style,
                                        scene, options, scene_seed))
    except VisualCompilerError:
        raise
    except (ValueError, TypeError, KeyError, RuntimeError, AttributeError) as exc:
        raise VisualCompilerError(
            f"Visual program scene {scene!r} failed: {exc}") from exc
    shapes = [shape for shape in (shapes or []) if shape is not None]
    for shape in shapes:
        c_nv_pr = shape._element.find(
            ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if c_nv_pr is None or not c_nv_pr.get("descr"):
            builder._set_alt(shape, label)
    return shapes


def _resolve_reference(value, known: dict[str, _Rect]):
    """Resolve explicit node IDs first, then semantic role names."""
    if value is None:
        return None
    key = str(value).strip()
    if not key:
        return None
    role = _role_name(key)
    for candidate in (key, _fold(key), role):
        if candidate in known:
            return known[candidate]
    for name, rect in known.items():
        other = _role_name(name)
        if role and (other == role or role in other or other in role):
            return rect
    return None


def _rect_edge_toward(rect: _Rect, target: _Rect) -> tuple[float, float]:
    """Point where a center-to-center line crosses *rect*'s boundary."""
    cx, cy = rect.x + rect.w / 2, rect.y + rect.h / 2
    dx, dy = target.x + target.w / 2 - cx, target.y + target.h / 2 - cy
    if abs(dx) / max(rect.w / 2, 0.01) >= abs(dy) / max(rect.h / 2, 0.01):
        return (rect.x + rect.w if dx > 0 else rect.x), cy
    return cx, (rect.y + rect.h if dy > 0 else rect.y)


def _text_layout(texts, area: _Rect, w: float, h: float):
    """Mirror final text geometry, giving reflow roles collision-free slots."""
    rects: dict[str, _Rect] = {}
    refs: dict[str, _Rect] = {}
    used: set[str] = set()
    occupied: list[_Rect] = []
    reflow_entries = []

    def store(entry, key: str, rect: _Rect) -> None:
        role = _role_name(_get(entry, "role", "name", default="body"))
        rects[role] = rect
        refs[role] = rect
        identifier = _get(entry, "id", "key", default=None)
        if identifier is not None:
            refs[str(identifier)] = rect

    for entry in texts:
        if _fold(_get(entry, "variant", default="")) == "reflow":
            reflow_entries.append(entry)
            continue
        role = _role_name(_get(entry, "role", "name", default="body"))
        anchor = _get(entry, "anchor", "placement", "position", default=None)
        if anchor is None:
            key = _fold(_ROLE_ANCHOR.get(role, "center"))
            if key in used:
                for option in ("left", "right", "bottom", "top", "center",
                               "bottom_left", "bottom_right", "top_left",
                               "top_right"):
                    if option not in used:
                        key = option
                        break
        else:
            key = _fold(anchor)
        used.add(key)
        rect = _anchor_rect(key, _get(entry, "scale", default=1.0), area, w, h)
        occupied.append(rect)
        store(entry, key, rect)

    def overlap_area(left: _Rect, right: _Rect) -> float:
        dx = min(left.x + left.w, right.x + right.w) - max(left.x, right.x)
        dy = min(left.y + left.h, right.y + right.h) - max(left.y, right.y)
        return max(0.0, dx) * max(0.0, dy)

    candidates = ("bottom_left", "bottom_right", "left", "right", "center",
                  "bottom", "top_left", "top_right", "top")
    for entry in reflow_entries:
        requested = _number(_get(entry, "scale", default=0.45), 0.45)
        requested = min(0.55, max(0.25, requested))
        best_rect = None
        best_score = None
        for scale in (requested, 0.4, 0.32, 0.25):
            for key in candidates:
                rect = _anchor_rect(key, scale, area, w, h)
                score = sum(overlap_area(rect, other) for other in occupied)
                if best_score is None or score < best_score:
                    best_rect, best_score = rect, score
                if score <= 1e-8:
                    best_rect = rect
                    break
            if best_score is not None and best_score <= 1e-8:
                break
        if best_rect is None:  # pragma: no cover - candidates are non-empty
            best_rect = _anchor_rect("bottom", requested, area, w, h)
        occupied.append(best_rect)
        store(entry, "reflow", best_rect)
    return rects, refs


def _annotation_entry(item):
    return _as_mapping(item) if not isinstance(item, str) else {"text": item}


def _annotation_rect(entry, target, area: _Rect, builder) -> _Rect:
    text = str(_get(entry, "text", "label", "caption", default="") or "")
    role = _role_name(_get(entry, "role", default="annotation"))
    side = _fold(_get(entry, "side", default=""))
    aw = min(max(1.1, len(text) * 0.085), max(1.1, area.w * 0.45))
    ah = 0.34
    if target is None:
        anchor = _anchor_rect(_ROLE_ANCHOR.get(role, "bottom_right"), 1.0,
                              area, builder.W, builder.H)
        ax, ay = anchor.x + anchor.w - aw, anchor.y + anchor.h - ah
    elif side == "left":
        ax, ay = target.x - aw - .05, target.y + target.h - ah
    elif side == "right":
        ax, ay = target.x + target.w + .05, target.y + target.h - ah
    elif side == "top":
        ax, ay = target.x + target.w - aw, target.y - ah - .05
    elif side == "bottom":
        ax, ay = target.x + target.w - aw, target.y + target.h + .05
    else:
        ax = target.x + target.w - aw
        ay = target.y + target.h + .05
        if ay + ah > builder.H - 0.20:
            ay = target.y - ah - .05
    ax = min(max(0.08, ax), builder.W - aw - 0.08)
    ay = min(max(0.08, ay), builder.H - ah - 0.08)
    return _Rect(ax, ay, aw, ah)


def _annotation_layout(annotations, known: dict[str, _Rect], area: _Rect,
                       builder):
    rects, refs = [], {}
    for item in annotations or []:
        entry = _annotation_entry(item)
        target = _resolve_reference(
            _get(entry, "target", "role", "node", "for", default=""), known)
        rect = _annotation_rect(entry, target, area, builder)
        rects.append(rect)
        role = _role_name(_get(entry, "role", default="annotation"))
        refs.setdefault(role, rect)
        identifier = _get(entry, "id", "key", default=None)
        if identifier is not None:
            refs.setdefault(str(identifier), rect)
    return rects, refs


def _apply_environment_defaults(nodes, environment):
    """Fold a spec-level environment into the first plain environment node."""
    env = _as_mapping(environment or {})
    if not env:
        return nodes
    out, applied = [], False
    for node in nodes or []:
        item = dict(_as_mapping(node))
        kind = _fold(_get(item, "op", "type", "kind", default=""))
        if not applied and kind in _ENV_TYPES:
            if not _get(item, "scene", "scene_name", "scene_stack",
                        default=None) and _get(env, "scene_stack", default=None):
                item["scene_stack"] = _get(env, "scene_stack")
                applied = True
            if _get(env, "palette", default=None) and not _get(item, "palette",
                                                               default=None):
                item["palette"] = _get(env, "palette")
        out.append(item)
    return out


def _set_connector_arrows(connector, *, start: bool, end: bool) -> None:
    """Emit DrawingML arrowheads in schema order, ahead of any extension."""
    if not (start or end):
        return
    line = connector._element.spPr.get_or_add_ln()
    for tag in ("a:headEnd", "a:tailEnd"):
        for old in line.findall(qn(tag)):
            line.remove(old)
    ext = line.find(qn("a:extLst"))
    anchor = list(line).index(ext) if ext is not None else len(line)
    for tag, enabled in (("a:headEnd", start), ("a:tailEnd", end)):
        if not enabled:
            continue
        element = line.makeelement(qn(tag), {})
        element.set("type", "triangle")
        element.set("w", "sm")
        element.set("len", "sm")
        line.insert(anchor, element)
        anchor += 1


def _solve_program(builder, slide, nodes, texts, annotations=None, deps=None,
                   seed="", environment=None):
    w, h = builder.W, builder.H
    if nodes is None:
        nodes = []
    if not isinstance(nodes, (list, tuple)):
        raise VisualCompilerError("Visual program 'nodes' must be a list.")
    if len(nodes) > MAX_NODES:
        raise VisualCompilerError(
            f"Visual program has {len(nodes)} nodes; bound is {MAX_NODES}.")
    nodes = _apply_environment_defaults(nodes, environment)
    deps = deps or _load_deps()
    has_title = any(_role_name(_get(t, "role", "name", default="")) in
                    ("title", "headline") for t in texts)
    area = _Rect(SAFE_X, SAFE_Y + (1.05 if has_title else 0.0),
                 w - 2 * SAFE_X,
                 SAFE_BOTTOM - SAFE_Y - (1.05 if has_title else 0.0)).clipped(w, h)
    ordered = sorted(enumerate(nodes),
                     key=lambda pair: (-int(_number(_get(pair[1], "priority", default=0), 0)),
                                       pair[0]))
    resolved: dict[str, _Rect] = {}
    placed: dict[int, _Rect] = {}
    anchors: list[tuple[int, str]] = []
    id_to_index: dict[str, int] = {}

    for index, node in ordered:
        if not isinstance(node, Mapping):
            raise VisualCompilerError(f"Visual node {index} must be an object.")
        node_id = str(_get(node, "id", "key", default=index))
        kind = _fold(_get(node, "op", "type", "kind", "role", default="shape"))
        anchor = _fold(_get(node, "anchor", "position", "placement",
                            default="center")) or "center"
        if anchor not in _ANCHORS:
            anchor = "center"
        rect = _anchor_rect(anchor, _get(node, "scale", "size", default=1.0),
                            area, w, h)
        placed[index] = rect
        id_to_index.setdefault(node_id, index)
        resolved.setdefault(node_id, rect)
        if kind in _ILLUSTRATION_TYPES or kind == "shape":
            anchors.append((index, anchor))

    slots = _scale_group(placed, anchors, area, w, h)
    for node_id, index in id_to_index.items():
        resolved[node_id] = slots.get(index, placed[index])
    text_rects, text_refs = _text_layout(texts, area, w, h)
    known = dict(resolved)
    for key, rect in text_refs.items():
        known.setdefault(key, rect)
    annotation_rects, annotation_refs = _annotation_layout(
        annotations or [], known, area, builder)
    for key, rect in annotation_refs.items():
        known.setdefault(key, rect)

    created = []
    for index, node in ordered:
        kind = _fold(_get(node, "op", "type", "kind", "role", default="shape"))
        rect = slots.get(index, placed[index])
        label = str(_get(node, "label", "alt", "title", "content", "name",
                         default=f"Visual element {index + 1}"))
        scene, variant = _program_scene(node, deps)
        stack = _scene_layers(_get(node, "scene_stack", "layers", default=None)) \
            if kind in _ENV_TYPES else []
        if kind in _ENV_TYPES and (scene or stack):
            created.extend(_render_program_scene(
                builder, slide, node, rect, scene or stack[0]["scene"],
                variant, deps, seed, label, True, environment))
        elif kind in _ENV_TYPES:
            token = _color_token(_get(node, "fill", "color", default="tint"), "tint")
            shape = builder._rule(slide, rect.x, rect.y, rect.w, rect.h, token)
            shape.name = f"Deckwright Visual Environment {index + 1}"
            builder._set_alt(shape, label)
            created.append(shape)
        elif (kind in _ILLUSTRATION_TYPES or kind in _PICTURE_TYPES) and scene \
                and not _get(node, "image", "picture", "query", "path", "src",
                             default=None):
            artwork = _render_program_scene(
                builder, slide, node, rect, scene, variant, deps,
                seed, label, False, environment)
            node_id = str(_get(node, "id", "key", default=index))
            fitted = _apply_illustration_effects(builder, slide, artwork,
                                                 node, rect)
            created.extend(artwork)
            if fitted != rect:
                slots[index] = fitted
                resolved[node_id] = fitted
                known[node_id] = fitted
        elif kind in _ILLUSTRATION_TYPES or kind in _PICTURE_TYPES:
            image = _get(node, "image", "picture", "query", "path", "src", default=None)
            node_id = str(_get(node, "id", "key", default=index))
            if image:
                image_spec = dict(image) if isinstance(image, Mapping) else {
                    "query": str(image), "fallback": "placeholder"}
                builder._image(slide, image_spec, rect.x, rect.y, rect.w, rect.h,
                               credit=False)
                pic = slide.shapes[-1]
                pic.name = f"Deckwright Visual Illustration {index + 1}"
                c_nv_pr = pic._element.find(
                    ".//{http://schemas.openxmlformats.org/"
                    "presentationml/2006/main}cNvPr")
                if c_nv_pr is None or not c_nv_pr.get("descr"):
                    builder._set_alt(pic, label)
                _apply_shape_style(pic, node, builder.theme)
                fitted = _apply_illustration_effects(builder, slide, [pic],
                                                     node, rect)
                created.append(pic)
            else:
                shape = slide.shapes.add_shape(
                    _shape_type(_get(node, "shape", default="rounded_rectangle")),
                    Inches(rect.x), Inches(rect.y), Inches(rect.w), Inches(rect.h))
                shape.fill.solid()
                shape.fill.fore_color.rgb = (rgb(label) if str(label).startswith("#")
                                             else builder.theme.c(
                                                 _color_token(_get(node, "fill", default="tint"),
                                                              "tint")))
                shape.line.fill.background()
                shape.shadow.inherit = False
                shape.name = f"Deckwright Visual Illustration {index + 1}"
                builder._set_alt(shape, label)
                _apply_shape_style(shape, node, builder.theme)
                fitted = _apply_illustration_effects(builder, slide, [shape],
                                                     node, rect)
                created.append(shape)
            if fitted != rect:
                slots[index] = fitted
                resolved[node_id] = fitted
                known[node_id] = fitted
        elif kind == "shape":
            shape = slide.shapes.add_shape(
                _shape_type(_get(node, "shape", "variant", default="rectangle")),
                Inches(rect.x), Inches(rect.y), Inches(rect.w), Inches(rect.h))
            shape.fill.solid()
            shape.fill.fore_color.rgb = builder.theme.c(
                _color_token(_get(node, "fill", default="tint"), "tint"))
            shape.line.fill.background()
            shape.shadow.inherit = False
            _apply_shape_style(shape, node, builder.theme)
            shape.name = f"Deckwright Visual Shape {index + 1}"
            builder._set_alt(shape, label)
            created.append(shape)
        elif kind in _CONNECTOR_TYPES:
            start = _get(node, "source", "from", "start", default=None)
            end = _get(node, "target", "to", "end", default=None)
            a = rect if start is None else _resolve_reference(start, known)
            b = None
            if end is None:
                position = next((pos for pos, (idx, _) in enumerate(ordered)
                                 if idx == index), len(ordered) - 1)
                b = rect
                for order_index, following in ordered[position + 1:]:
                    next_kind = _fold(_get(following, "op", "type", "kind",
                                           "role", default="shape"))
                    if next_kind in _CONNECTOR_TYPES or next_kind in _TEXT_TYPES:
                        continue
                    next_id = str(_get(following, "id", "key",
                                       default=order_index))
                    b = resolved.get(next_id, placed.get(order_index, rect))
                    break
            else:
                b = _resolve_reference(end, known)
            if a is None or b is None:
                continue
            ax, ay = _rect_edge_toward(a, b)
            bx, by = _rect_edge_toward(b, a)
            if math.hypot(bx - ax, by - ay) < 0.02:
                continue
            route = _fold(_get(node, "route", "connector_type", default="straight"))
            connector_kind = _ROUTE_CONNECTORS.get(route, MSO_CONNECTOR.STRAIGHT)
            connector = slide.shapes.add_connector(
                connector_kind, Inches(ax), Inches(ay), Inches(bx), Inches(by))
            connector.line.color.rgb = builder.theme.c(
                _color_token(_get(node, "color", default="accent"), "accent"))
            connector.line.width = Inches(0.018)
            connector.name = f"Deckwright Visual Connector {index + 1}"
            builder._set_alt(connector, label)
            arrow = _fold(_get(node, "arrow", "arrowhead", default=False))
            arrow_end = arrow in ("true", "1", "yes", "on", "end", "target",
                                  "triangle", "both")
            arrow_start = arrow in ("start", "source", "both")
            _set_connector_arrows(connector, start=arrow_start, end=arrow_end)
            created.append(connector)
        elif kind == "chart":
            chart_type = str(_get(node, "chart_type", "chart", default="column"))
            try:
                shape = charts_mod.add_chart(
                    slide, builder.theme, chart_type, rect.x, rect.y, rect.w, rect.h,
                    categories=_get(node, "categories", default=None),
                    series=_get(node, "series", default=None),
                    legend=_get(node, "legend", default=None),
                    title=str(_get(node, "title", "chart_title", default="") or ""))
            except (ValueError, TypeError, KeyError) as exc:
                raise VisualCompilerError(f"Visual chart {index + 1} failed: {exc}") from exc
            shape.name = f"Deckwright Visual Chart {index + 1}"
            builder._set_alt(shape, builder._chart_alt(
                chart_type, _get(node, "series", default=[])))
            created.append(shape)
        elif kind in _TEXT_TYPES or kind in ("annotation", "callout", "note"):
            continue  # handled after all geometry exists
        else:
            raise VisualCompilerError(
                f"Unknown visual node type {_get(node, 'type', 'kind', default=kind)!r}.")
    return resolved, created, area, text_rects, annotation_rects


def _add_annotations(builder, slide, annotations, known: dict[str, _Rect],
                     area: _Rect, layouts=None):
    annotations = annotations or []
    if not isinstance(annotations, (list, tuple)):
        raise VisualCompilerError("Visual program 'annotations' must be a list.")
    if len(annotations) > MAX_ANNOTATIONS:
        raise VisualCompilerError(
            f"Visual program has {len(annotations)} annotations; bound is "
            f"{MAX_ANNOTATIONS}.")
    for index, item in enumerate(annotations, 1):
        entry = _annotation_entry(item)
        if layouts is not None and index <= len(layouts):
            rect = layouts[index - 1]
        else:
            target = _resolve_reference(
                _get(entry, "target", "role", "node", "for", default=""), known)
            rect = _annotation_rect(entry, target, area, builder)
        text = str(_get(entry, "text", "label", "caption", default="") or "")
        if not text.strip():
            continue
        role = _role_name(_get(entry, "role", default="annotation"))
        size = fit_size([text], rect.w, rect.h,
                        max_pt=max(_MIN_TEXT_PT, 10.5), min_pt=_MIN_TEXT_PT)
        tf = builder._tb(slide, rect.x, rect.y, rect.w, rect.h,
                         name=f"Deckwright Visual Annotation {index}")
        builder._para(tf, text, font=builder.theme.font_mono, size=size,
                      color="accent", bold=True, first=True)
        _clamp_text_runs(tf)
        builder._set_alt(getattr(tf, "_parent", tf), f"{role} annotation")


def _expand_nodes(raw_nodes, roles_map):
    """Flatten canonical nodes, merging role fallbacks without losing intent."""
    nodes, annotations, texts = [], [], []
    claimed_roles: set[str] = set()
    role_entries = _role_entries(roles_map)
    fallback_by_role: dict[str, dict] = {}
    for role_entry in role_entries:
        key = _program_role_key(_get(role_entry, "role", "name", default="body"))
        fallback_by_role.setdefault(key, role_entry)

    for index, raw in enumerate(raw_nodes or []):
        item = dict(raw) if isinstance(raw, Mapping) else _as_mapping(raw)
        props = dict(_get(item, "props", default={}) or {})
        entry = dict(props)
        entry.update({key: value for key, value in item.items() if key != "props"})
        op = _fold(_get(entry, "op", "type", "kind", default="shape"))
        entry["type"] = op
        entry.setdefault("id", f"n{index + 1}")
        if op in ("text", "annotation", "callout", "note"):
            role = _role_name(_get(entry, "role", default=entry["id"]))
            if op == "text":
                fallback = fallback_by_role.get(_program_role_key(role), {})
                content = _get(entry, "content", "text", "value", default=None)
                if content is None:
                    content = _get(fallback, "text", "content", "value", default="")

                def hinted(key, default=None):
                    return entry[key] if key in entry else fallback.get(key, default)

                claimed_roles.add(_program_role_key(role))
                texts.append({
                    "id": entry["id"], "role": role, "text": content,
                    "runs": hinted("runs"), "anchor": hinted("anchor"),
                    "scale": hinted("scale", 1.0), "size": hinted("size"),
                    "align": hinted("align"), "color": hinted("color"),
                    "font": hinted("font"), "bold": hinted("bold"),
                    "italic": hinted("italic"), "opacity": hinted("opacity", 1.0),
                    "priority": hinted("priority", 0),
                    "variant": hinted("variant"),
                })
            else:
                annotations.append({
                    "id": entry["id"], "role": role,
                    "target": _get(entry, "target", default=""),
                    "text": _get(entry, "content", "text", "value", default="")
                    or _get(entry, "label", default=""),
                    "side": _get(entry, "side", default=""),
                })
            continue
        nodes.append(entry)
    return nodes, annotations, texts, claimed_roles


# --------------------------------------------------------------------------- #
# entry point
# --------------------------------------------------------------------------- #

def build_visual_slide(builder, spec: dict):
    """Build one visual slide from *spec* and return the native slide object.

    ``normalize_visual_spec`` and ``validate_visual_spec`` own spec semantics;
    the compiler owns bounds, text fitting and the final slide furniture.  The
    caller's spec is never mutated.
    """
    if not isinstance(spec, dict):
        raise VisualCompilerError("Visual spec must be a dictionary.")
    payload = copy.deepcopy(spec)
    deps = _load_deps()
    raw_concept = _get(payload, "concept", "name", "id", default=None)
    if raw_concept is not None:
        raw_concept = str(raw_concept)
    raw_roles = _get(payload, "roles", "texts", "text", default=None)
    raw_options = _get(payload, "options", default={}) or {}
    raw_program = _get(payload, "program", "nodes", "elements", default=None)
    raw_environment = _as_mapping(_get(payload, "environment", default={}) or {})
    raw_seed = _get(payload, "seed", default=0)
    normalize_pool = {"spec": payload, "raw": payload, "visual_spec": payload,
                      "data": payload, "concept": raw_concept,
                      "roles": raw_roles, "options": raw_options,
                      "program": raw_program, "seed": raw_seed}
    concept_override = None
    try:
        normalized = _invoke(deps.visual_ir.normalize_visual_spec,
                             normalize_pool, (payload,))
    except VisualCompilerError:
        raise
    except (ValueError, TypeError, KeyError, AttributeError) as exc:
        # Concept catalogues use role names that are richer than the flat IR
        # text roles. The compiler still validates the bounded IR skeleton and
        # validates the concept's own roles through ``concepts`` below.
        message = str(exc).lower()
        if raw_concept and ("role" in message or "requires" in message):
            fallback = dict(normalize_pool)
            fallback.update({
                "concept": None, "roles": {}, "options": {},
                "program": [{"id": "ir_seed", "op": "environment", "props": {}}],
            })
            try:
                normalized = _invoke(deps.visual_ir.normalize_visual_spec,
                                     fallback, ([{"id": "ir_seed",
                                                  "op": "environment",
                                                  "props": {}}],))
            except (ValueError, TypeError, KeyError, AttributeError) as inner:
                raise VisualCompilerError(f"Invalid visual spec: {inner}") from inner
            concept_override = raw_concept
        else:
            raise VisualCompilerError(f"Invalid visual spec: {exc}") from exc
    try:
        checked = _invoke(deps.visual_ir.validate_visual_spec,
                          {"spec": normalized, "normalized": normalized,
                           "visual_spec": normalized, "plan": normalized,
                           "raw": payload}, (normalized,))
        if checked is False:
            raise VisualCompilerError("Visual spec failed validation.")
        if isinstance(checked, Mapping) and checked.get("ok") is False:
            raise VisualCompilerError(
                f"Visual spec failed validation: {checked.get('error', 'invalid')}")
    except VisualCompilerError:
        raise
    except (ValueError, TypeError, KeyError, AttributeError) as exc:
        raise VisualCompilerError(f"Invalid visual spec: {exc}") from exc

    data = _as_mapping(checked if isinstance(checked, Mapping) else normalized)
    for key in ("spec", "visual_spec", "normalized", "payload"):
        nested = _get(data, key, default=None)
        if isinstance(nested, Mapping) or dataclasses.is_dataclass(nested):
            child = _as_mapping(nested)
            if child:
                merged = dict(child)
                merged.update({k: v for k, v in data.items() if k != key})
                data = merged
                break

    concept = concept_override or str(_get(data, "concept", default="") or "")
    kind = "concept" if concept else "program"
    roles_map = dict(raw_roles or {}) if concept_override else (
        _get(data, "roles", default={}) or {})
    if not isinstance(roles_map, Mapping):
        roles_map = {}
    options = dict(raw_options or {}) if concept_override else (
        _get(data, "options", default={}) or {})
    if not isinstance(options, Mapping):
        options = {}
    seed = _get(data, "seed", default=0)
    if kind == "concept":
        concept_options = {key: value for key, value in options.items()
                           if key not in _META_OPTION_KEYS}
        validated = _validate_concept(concept, deps, roles_map, concept_options)
        if isinstance(validated, Mapping):
            roles_map = dict(_get(validated, "roles", default={}) or roles_map)
            for key, value in (_get(validated, "options", default={}) or {}).items():
                options.setdefault(key, value)
    texts = _role_entries(roles_map)
    solver_nodes, annotations, text_nodes, claimed_roles = ([], [], [], set())
    if kind == "program":
        solver_nodes, annotations, text_nodes, claimed_roles = _expand_nodes(
            _get(data, "nodes", default=[]) or [], roles_map)
        # Roles without a program text node remain convenient standalone copy.
        # A role with a node is represented only by that node, so compiled
        # anchor/scale/priority and explicit content cannot be shadowed.
        texts = [entry for entry in texts
                 if _program_role_key(_get(entry, "role", "name", default="body"))
                 not in claimed_roles]
        extra = _get(data, "annotations", "callouts", default=[]) or []
        if isinstance(extra, (list, tuple)):
            annotations.extend(extra)
        texts.extend(text_nodes)
    seen_roles: set[str] = set()
    unique_texts = []
    for entry in texts:
        raw_role = _get(entry, "role", "name", default="body")
        key = (_program_role_key(raw_role) if kind == "program"
               else _role_name(raw_role))
        if key not in seen_roles:
            seen_roles.add(key)
            unique_texts.append(entry)
    texts = unique_texts
    if len(texts) > MAX_TEXTS:
        raise VisualCompilerError(
            f"Visual spec has {len(texts)} text roles; bound is {MAX_TEXTS}.")

    footer_text = _get(data, "footer", "footer_text", default=None)
    if footer_text is None:
        footer_text = _get(options, "footer", "footer_text", default=None)
    note = _get(data, "notes", "speaker_notes", default=None)
    if note is None:
        note = _get(options, "notes", "speaker_notes", default=None)
    previous_footer = builder.footer_text
    if isinstance(footer_text, str) and footer_text:
        builder.footer_text = footer_text
    try:
        slide = builder._blank(frame="content")
        created_roles: dict[str, dict] = {}
        regions: dict[str, _Rect] = {}
        known: dict[str, _Rect] = {}
        owned: set[str] = set()
        text_rects: dict[str, _Rect] = {}
        annotation_rects: list[_Rect] = []
        area = _Rect(SAFE_X, SAFE_Y, builder.W - 2 * SAFE_X,
                     SAFE_BOTTOM - SAFE_Y)
        scene_ground = False
        if kind == "concept":
            entry = _concept_entry(concept, deps)
            family = _concept_family(concept, entry, deps)
            if family == "scene":
                scene_ground = True
                regions = _render_concept_scene(builder, slide, concept, data,
                                                deps, seed, raw_environment)
            else:
                regions, owned = _dispatch_layout(builder, slide, concept, data,
                                                  deps, seed, family)
        else:
            resolved, _, area, text_rects, annotation_rects = _solve_program(
                builder, slide, solver_nodes, texts, annotations, deps, seed,
                raw_environment)
            known.update(resolved)
            known.update(text_rects)
        palette = (_merge_palettes(_LAYERED_PALETTES.get(concept),
                                   _get(raw_environment, "palette", default=None))
                   if scene_ground else _get(raw_environment, "palette", default=None))
        text_scrim = _text_scrim(builder.theme, palette)
        if kind == "concept" and not scene_ground:
            text_scrim = dataclasses.replace(
                text_scrim, opacity=1.0,
                backdrop=_rgb_tuple(text_scrim.color))
        existing = _created_roles(slide) | owned
        known.update(regions)
        used_anchors: set[str] = set()
        for entry in texts:
            role = _role_name(_get(entry, "role", "name", default="body"))
            if role in existing:
                continue
            anchor = _get(entry, "anchor", "placement", "position", default=None)
            if role in text_rects:
                rect = text_rects[role]
            elif role in regions and anchor is None:
                rect = regions[role]
            else:
                key = _fold(anchor or _ROLE_ANCHOR.get(role, "center"))
                if anchor is None and key in used_anchors:
                    for option in ("left", "right", "bottom", "top", "center",
                                   "bottom_left", "bottom_right", "top_left",
                                   "top_right"):
                        if option not in used_anchors:
                            key = option
                            break
                used_anchors.add(key)
                rect = _anchor_rect(key, _get(entry, "scale", default=1.0), area,
                                    builder.W, builder.H)
            made = _add_text(builder, slide, role, entry, rect,
                             kind="scene" if regions else kind,
                             scrim=text_scrim if scene_ground else None)
            if made:
                created_roles[role] = made
                known.setdefault(role, rect)
        if kind == "program":
            _add_annotations(builder, slide, annotations, known, area,
                             annotation_rects)

        _secure_visual_text(builder, slide, concept or "visual program",
                            text_scrim)
        if kind == "program":
            _raise_program_connectors(slide)
        _normalize_text_layers(slide)
        builder._footer(slide)
        if len(slide.shapes) > MAX_SHAPES:
            raise VisualCompilerError(
                f"Visual slide exceeds the {MAX_SHAPES}-shape budget "
                f"({len(slide.shapes)} shapes).")
        builder._notes(slide, str(note or ""))
        return slide
    finally:
        builder.footer_text = previous_footer
