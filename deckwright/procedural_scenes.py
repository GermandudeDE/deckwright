"""Native, editable procedural scenes for Deckwright.

Every scene is built from PowerPoint autoshapes and DrawingML custom geometry.
Dense repeated motifs share one autoshape via
:func:`deckwright.reference_visuals.compound_polygons`, so a field of hundreds
of stars, pixels or confetti pieces still costs only a handful of shapes.
No raster image is created and every emitted shape is named for the scene that
produced it, which keeps decks auditable and the objects individually editable.
"""

from __future__ import annotations

import math
import random
from copy import deepcopy
from dataclasses import dataclass

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

from . import visuals as v
from .reference_visuals import (_circle, _clip_polygon, _ray, _rect, _segment,
                                compound_polygons)
from .styles import get_style
from .theme import get_theme


class SceneError(ValueError):
    """Raised for unknown scenes, densities, regions or scene options."""


DENSITIES = ("low", "medium", "high")
_DENSITY_ALIASES = {"sparse": "low", "dense": "high", "max": "high"}

SCENE_LIBRARY: dict[str, dict] = {
    "starfield": {
        "description": "Seeded star field with layered star colors and optional glow.",
        "default_density": "high", "shape_budget": 4,
        "tags": ["space", "night", "stars", "background"],
    },
    "rocket": {
        "description": "Launch-ready rockets with fins, flame, exhaust and pad.",
        "default_density": "medium", "shape_budget": 5,
        "tags": ["space", "launch", "vehicle", "foreground"],
    },
    "marquee": {
        "description": "Theatre marquee with a framed sign and perimeter bulbs.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["theatre", "sign", "bulbs", "frame"],
    },
    "pixel_world": {
        "description": "Chunky pixel landscape with terrain, buildings and sky pixels.",
        "default_density": "high", "shape_budget": 5,
        "tags": ["pixel", "game", "world", "retro"],
    },
    "underwater": {
        "description": "Layered water, surface waves, fish, bubbles and seaweed.",
        "default_density": "medium", "shape_budget": 5,
        "tags": ["ocean", "water", "fish", "background"],
    },
    "confetti": {
        "description": "Celebration confetti in five color-compounded layers.",
        "default_density": "high", "shape_budget": 5,
        "tags": ["party", "celebration", "confetti", "overlay"],
    },
    "speedlines": {
        "description": "Radial speed lines converging on a seeded focal point.",
        "default_density": "high", "shape_budget": 3,
        "tags": ["motion", "warp", "rays", "overlay"],
    },
    "fireworks": {
        "description": "Night sky with multi-colour seeded firework bursts.",
        "default_density": "medium", "shape_budget": 5,
        "tags": ["celebration", "night", "bursts", "background"],
    },
    "sunburst": {
        "description": "Concentric sun rays, core disc and registration ring.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["sun", "rays", "graphic", "overlay"],
    },
    "grid": {
        "description": "Drafting grid with minor, major and highlighted intersections.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["grid", "technical", "blueprint", "background"],
    },
    "risograph": {
        "description": "Misregistered risograph ink layers with halftone dots.",
        "default_density": "medium", "shape_budget": 5,
        "tags": ["print", "zine", "halftone", "editorial"],
    },
    "glitch": {
        "description": "RGB-split glitch bars, blocks and scanlines.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["digital", "error", "scanline", "overlay"],
    },
    "smoke": {
        "description": "Rising compounded smoke plumes with ember flecks.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["smoke", "mist", "steam", "overlay"],
    },
    "bubbles": {
        "description": "Floating bubble outlines, cores and glints.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["bubbles", "soap", "soda", "overlay"],
    },
    "coral": {
        "description": "Branching coral colony, polyps and seabed specks.",
        "default_density": "medium", "shape_budget": 5,
        "tags": ["ocean", "coral", "reef", "foreground"],
    },
    "curtains": {
        "description": "Stage curtains with valance, folds and tiebacks.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["stage", "theatre", "fabric", "foreground"],
    },
    "bulbs": {
        "description": "Hanging festoon wire with glowing bulb caps and sockets.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["lights", "string", "festoon", "foreground"],
    },
    "sprite": {
        "description": "Editable pixel sprite assembled from named color layers.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["pixel", "game", "character", "foreground"],
    },
    "bricks": {
        "description": "Staggered masonry wall with mortar and highlight courses.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["wall", "masonry", "texture", "background"],
    },
    "light_shafts": {
        "description": "Volumetric light beams from a source with dust motes.",
        "default_density": "medium", "shape_budget": 4,
        "tags": ["light", "beams", "atmosphere", "overlay"],
    },
}

_OPTION_KEYS = ("variant", "intensity", "opacity", "glow", "depth",
                "launch", "sprite")
_COMPAT_OPTION_KEYS = {"concept", "scene", "density", "show_annotations",
                       "chart", "branch", "curtain"}
_CONCEPT_VARIANTS = frozenset({
    "stack", "offset", "cutout", "left", "right", "diagonal", "solid",
    "double", "long", "strike", "margin", "split", "sunset", "grid",
    "horizon", "broadsheet", "tabloid", "bauhaus", "memphis", "nested",
    "ladder", "frame", "scale", "rotate", "outline", "sunburst", "fan",
    "chevron", "two-color", "three-color", "misregistered", "burst",
    "tail", "box", "shell", "chat", "log", "center", "corner", "edge",
    "line", "loop", "spoke", "number", "letter", "word", "rain", "cannon",
    "tunnel", "streak", "jump", "ledger", "warning", "redacted", "polished",
    "liquid", "orbital", "glitch", "scanline", "rgb", "willow", "strobe",
    "bulbs", "curtain", "arrow", "8bit", "16bit", "arcade", "reef",
    "depth", "surface", "pad", "ascent", "orbit", "t-minus", "ignition",
    "liftoff",
})

_GENERIC_VARIANTS = {
    "default", "alt", "dense", "sparse", "warm", "cool", "night", "day",
    "bright", "soft", "single", "double", "vertical", "horizontal",
}
_VARIANTS = {
    "starfield": {"deep", "bleed"},
    "rocket": {"launch", "orbit", "retro"},
    "marquee": {"classic", "theatre", "neon"},
    "pixel_world": {"day", "night", "island"},
    "underwater": {"wave", "reef", "deep"},
    "confetti": {"blast", "rain", "burst"},
    "speedlines": {"warp", "side", "tunnel"},
    "fireworks": {"ring", "trail", "single"},
    "sunburst": {"half", "offset", "full"},
    "grid": {"perspective", "isometric", "draft"},
    "risograph": {"misprint", "clean", "overprint"},
    "glitch": {"scanline", "block", "tear"},
    "smoke": {"mist", "steam", "plume"},
    "bubbles": {"soda", "soap", "rising"},
    "coral": {"fan", "branch", "reef"},
    "curtains": {"open", "closed", "stage"},
    "bulbs": {"string", "garland", "festoon"},
    "sprite": {"idle", "walk", "jump"},
    "bricks": {"herringbone", "wall", "worn"},
    "light_shafts": {"window", "sun", "spotlight"},
}

_OPTION_SCHEMA = {
    "variant": {"type": "string", "default": "default",
                "description": "Scene-specific visual treatment."},
    "intensity": {"type": "number", "default": 1.0, "min": 0.2, "max": 2.0},
    "opacity": {"type": "number", "default": 1.0, "min": 0.0, "max": 1.0},
    "glow": {"type": "number|boolean", "default": False, "min": 0.0, "max": 1.0},
    "depth": {"type": "number", "default": 0.5, "min": 0.0, "max": 1.0},
    "launch": {"type": "number|boolean", "default": 0.35, "min": 0.0, "max": 1.0},
    "sprite": {"type": "string", "default": "star", "max_length": 24},
}


def scene_catalog(compact: bool = False) -> dict:
    """Machine-readable scene contract; compact mode omits full metadata.

    The returned mapping is JSON-safe and exposes the scene list, a name index
    and the shared option schema.  Scene names are also available as top-level
    keys for callers that want the same shape as ``SCENE_LIBRARY``.
    """
    rows = []
    for name, meta in SCENE_LIBRARY.items():
        row = {
            "name": name,
            "description": meta["description"],
            "default_density": meta["default_density"],
            "shape_budget": meta["shape_budget"],
            "tags": list(meta["tags"]),
        }
        if not compact:
            row["variants"] = sorted(_GENERIC_VARIANTS | _VARIANTS.get(name, set()))
        rows.append(row)
    catalog = {
        "scenes": rows,
        "by_name": {row["name"]: deepcopy(row) for row in rows},
        "densities": list(DENSITIES),
        "options": {} if compact else {k: dict(v) for k, v in _OPTION_SCHEMA.items()},
    }
    if not compact:
        catalog["limits"] = {
            "max_shape_budget": max(m["shape_budget"] for m in SCENE_LIBRARY.values()),
            "region": "inches (x, y, w, h), clipped to slide bounds",
        }
    for name, meta in SCENE_LIBRARY.items():
        catalog[name] = {
            "description": meta["description"],
            "default_density": meta["default_density"],
            "shape_budget": meta["shape_budget"],
            "tags": list(meta["tags"]),
        }
    return catalog


@dataclass(frozen=True)
class _Options:
    variant: str
    intensity: float
    opacity: float
    glow: float
    depth: float
    launch: float
    sprite: str


def _number(value, label: str, lo: float, hi: float, default: float) -> float:
    if value is None:
        return default
    error = f"options.{label} must be a finite number in [{lo}, {hi}]."
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise SceneError(error)
    try:
        number = float(value)
    except OverflowError:
        raise SceneError(error) from None
    if not math.isfinite(number):
        raise SceneError(error)
    return max(lo, min(hi, number))


def _switch(value, label: str, default: float) -> float:
    if value is None:
        return default
    error = f"options.{label} must be a boolean, number or named level."
    if isinstance(value, bool):
        return 1.0 if value else 0.0
    if isinstance(value, (int, float)):
        try:
            number = float(value)
        except OverflowError:
            raise SceneError(error) from None
        if math.isfinite(number):
            return max(0.0, min(1.0, number))
    if isinstance(value, str):
        named = {"off": 0.0, "none": 0.0, "low": 0.35, "on": 1.0, "high": 1.0,
                 "pad": 0.0, "flight": 0.75, "orbit": 1.0,
                 "t-minus": 0.0, "ignition": 0.5, "liftoff": 1.0,
                 "ascent": 0.75, "shallow": 0.2, "mid": 0.5, "abyss": 1.0}
        if value.strip().lower() in named:
            return named[value.strip().lower()]
    raise SceneError(error)


def _parse_options(name: str, options) -> _Options:
    if options is not None and not isinstance(options, dict):
        raise SceneError("options must be a mapping of scene option names to values.")
    raw = {} if options is None else dict(options)
    # Visual-compiler metadata is not a scene option and must not be forwarded.
    for meta_key in _COMPAT_OPTION_KEYS:
        raw.pop(meta_key, None)
    unknown = sorted(set(raw) - set(_OPTION_KEYS))
    if unknown:
        raise SceneError(f"Unknown scene option(s) {unknown} for {name!r}. "
                         f"Valid options: {list(_OPTION_KEYS)}.")
    variant = str(raw.get("variant") or "default").strip().lower()
    allowed = _GENERIC_VARIANTS | _VARIANTS.get(name, set()) | _CONCEPT_VARIANTS
    if variant not in allowed:
        raise SceneError(f"Unknown variant {variant!r} for {name!r}. "
                         f"Valid variants: {sorted(allowed)}.")
    sprite = str(raw.get("sprite") or "star").strip().lower()
    if not sprite or len(sprite) > 24:
        raise SceneError("options.sprite must be a non-empty string of at most 24 characters.")
    return _Options(
        variant=variant,
        intensity=_number(raw.get("intensity"), "intensity", 0.2, 2.0, 1.0),
        opacity=_number(raw.get("opacity"), "opacity", 0.0, 1.0, 1.0),
        glow=_switch(raw.get("glow"), "glow", 0.0),
        depth=_switch(raw.get("depth"), "depth", 0.5),
        launch=_switch(raw.get("launch"), "launch", 0.35),
        sprite=sprite,
    )


def _density(value, default: str) -> str:
    key = str(value or default).strip().lower()
    key = _DENSITY_ALIASES.get(key, key)
    if key not in DENSITIES:
        raise SceneError(f"Unknown density {value!r}. Valid densities: {list(DENSITIES)}.")
    return key


def _count(density: str, opts: _Options, low: int, medium: int, high: int) -> int:
    base = {"low": low, "medium": medium, "high": high}[density]
    return max(1, int(round(base * (0.72 + 0.56 * opts.intensity))))


def _slide_size(slide) -> tuple[float, float]:
    try:
        pres = slide.part.package.presentation_part.presentation
        return pres.slide_width / 914400.0, pres.slide_height / 914400.0
    except AttributeError:  # pragma: no cover - defensive for slide-like doubles
        return v.W, v.H


def _resolve_region(slide, region) -> tuple[float, float, float, float]:
    slide_w, slide_h = _slide_size(slide)
    if region is None:
        x, y, w, h = 0.0, 0.0, slide_w, slide_h
    else:
        if all(hasattr(region, key) for key in ("x", "y", "w", "h")):
            values = tuple(getattr(region, key) for key in ("x", "y", "w", "h"))
        elif isinstance(region, dict):
            values = tuple(region.get(key) for key in ("x", "y", "w", "h"))
        elif not isinstance(region, (str, bytes)):
            try:
                values = tuple(region)
            except TypeError:
                values = ()
        else:
            values = ()
        if len(values) != 4:
            raise SceneError("region must be an (x, y, w, h) tuple in inches.")
        try:
            x, y, w, h = (float(part) for part in values)
        except (TypeError, ValueError, OverflowError):
            raise SceneError("region must contain four finite numbers in inches.") from None
        if not all(math.isfinite(part) for part in (x, y, w, h)) or w <= 0 or h <= 0:
            raise SceneError("region needs finite x/y and positive w/h in inches.")
    left, top = max(0.0, x), max(0.0, y)
    right, bottom = min(slide_w, x + w), min(slide_h, y + h)
    if right - left <= 1e-4 or bottom - top <= 1e-4:
        raise SceneError("region does not overlap the slide bounds.")
    return left, top, right - left, bottom - top


def _resolve_theme(theme):
    if theme is None or isinstance(theme, str):
        return get_theme(theme)
    return theme


def _value(theme, token: str, default=None):
    if isinstance(theme, dict):
        return theme.get(token, default)
    return getattr(theme, token, default)


def _color(theme, token: str, fallback: str = "FFFFFF") -> str:
    raw = _value(theme, token, fallback)
    text = str(raw).lstrip("#").upper()
    if len(text) != 6 or any(ch not in "0123456789ABCDEF" for ch in text):
        return fallback
    return text


def _palette(theme) -> list[str]:
    extra = _value(theme, "chart_palette", []) or []
    if isinstance(extra, (str, bytes)) or not isinstance(extra, (list, tuple)):
        extra = []
    out = [_color(theme, "accent"), _color(theme, "accent2")]
    out.extend(str(item).lstrip("#").upper() for item in extra)
    return [item for item in out if len(item) == 6] or ["FFFFFF"]

# Fixed, reference-appropriate hues for the four illustrated concepts.  These
# stay constant across deck themes: the theatre sign keeps red curtains and
# gold bulbs, the boss world stays navy/green/pink/orange, and so on.
_SCENE_HUES = {
    "curtain": "C8323F", "curtain_shadow": "7A2B45",
    "bulb_gold": "F5C451", "bulb_cream": "FFE7A3",
    "navy": "0B1026", "navy_lift": "171C50",
    "alien_green": "7FE34F", "alien_pink": "FF4FA3",
    "brick": "FF7A45",
    "water_bright": "7FDBFF", "water_mid": "147D9A", "water_deep": "0E5A78",
    "shaft": "EAF9FF",
    "seaweed_pink": "FF6B9A", "seaweed_teal": "7FE3D0",
    "nose": "E63946", "window": "5DA9FF",
    "flame": "FF8C42", "flame_core": "FFD6A5",
    "cloud": "8A93B5", "cloud_light": "C8D6FF",
}


def _tones(shape, colors, opacity, angle=0):
    """Tint a compound shape with a three-stop gradient, keeping its paths."""
    v._gradient_xml(shape, [*colors, opacity, opacity, opacity], "linear", angle)
    return shape


def _bands(shape, colors, opacity, angle=0):
    """Tint a compound shape with alternating colour bands."""
    _tones(shape, [colors[0], colors[-1], colors[0]], opacity, angle)
    stops = shape._element.spPr.find(qn("a:gradFill")).find(qn("a:gsLst"))
    for stop in list(stops):
        stops.remove(stop)
    for index, color in enumerate(colors):
        stop = etree.SubElement(stops, qn("a:gs"),
                                pos=str(round(index * 100000 / (len(colors) - 1))))
        srgb = etree.SubElement(stop, qn("a:srgbClr"), val=color)
        v._alpha(srgb, opacity)
    return shape


def _luminance(color: str) -> float:
    rgb = [int(color[i:i + 2], 16) for i in (0, 2, 4)]
    return (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255.0


def _dark(theme) -> str:
    tokens = ("bg", "bg_alt", "ink", "ink_soft", "tint", "tint2")
    return min((_color(theme, token) for token in tokens), key=_luminance)


def _light(theme) -> str:
    tokens = ("bg", "bg_alt", "ink", "ink_soft", "tint", "tint2")
    return max((_color(theme, token) for token in tokens), key=_luminance)


def _seed(name: str, seed: str, variant: str = "default") -> random.Random:
    return random.Random(f"deckwright.scene.{name}.{seed}.{variant}")


def _canonical_seed(seed) -> str:
    """Normalize direct seeds to the string form used by IR-provided seeds.

    A zero integer seed must not collapse to the empty seed, and missing or
    whitespace-only seeds always resolve to the same empty string.
    """
    if seed is None:
        return ""
    return " ".join(str(seed).split())


def _ring_poly(cx, cy, radius, thickness, steps=16):
    inner, outer = max(0.0, radius - thickness / 2), radius + thickness / 2
    polys = []
    for i in range(steps):
        a, b = 2 * math.pi * i / steps, 2 * math.pi * (i + 1) / steps
        polys.append([
            (cx + inner * math.cos(a), cy + inner * math.sin(a)),
            (cx + outer * math.cos(a), cy + outer * math.sin(a)),
            (cx + outer * math.cos(b), cy + outer * math.sin(b)),
            (cx + inner * math.cos(b), cy + inner * math.sin(b)),
        ])
    return polys


def _cross(cx, cy, radius, thickness):
    r, t = radius, max(thickness, 0.001)
    return [
        (cx - t, cy - r), (cx + t, cy - r), (cx + t, cy - t), (cx + r, cy - t),
        (cx + r, cy + t), (cx + t, cy + t), (cx + t, cy + r), (cx - t, cy + r),
        (cx - t, cy + t), (cx - r, cy + t), (cx - r, cy - t), (cx - t, cy - t),
    ]


def _rot_rect(cx, cy, width, height, angle):
    ca, sa = math.cos(angle), math.sin(angle)
    corners = [(-width / 2, -height / 2), (width / 2, -height / 2),
               (width / 2, height / 2), (-width / 2, height / 2)]
    return [(cx + dx * ca - dy * sa, cy + dx * sa + dy * ca)
            for dx, dy in corners]

def _trapezoid(x0, y0, x1, y1, shear=0.0):
    """Four-point silhouette with sloped shoulders (marquee crowns, trenches)."""
    return [(x0 + shear, y0), (x1 - shear, y0), (x1, y1), (x0, y1)]


def _ellipse_ring(cx, cy, rx, ry, thickness, steps=12):
    inner_x, inner_y = max(0.0, rx - thickness / 2), max(0.0, ry - thickness / 2)
    outer_x, outer_y = rx + thickness / 2, ry + thickness / 2
    polys = []
    for i in range(steps):
        a, b = 2 * math.pi * i / steps, 2 * math.pi * (i + 1) / steps
        polys.append([
            (cx + inner_x * math.cos(a), cy + inner_y * math.sin(a)),
            (cx + outer_x * math.cos(a), cy + outer_y * math.sin(a)),
            (cx + outer_x * math.cos(b), cy + outer_y * math.sin(b)),
            (cx + inner_x * math.cos(b), cy + inner_y * math.sin(b)),
        ])
    return polys


def _chevron(cx, cy, width, height, thickness):
    left, right = cx - width / 2, cx + width / 2
    top, bottom = cy - height / 2, cy + height / 2
    return [(left, top), (cx, bottom), (right, top),
            (right - thickness, top), (cx, bottom - thickness * 1.5),
            (left + thickness, top)]


# 16-column arcade boss masks: 1=body, 2=armour, 3=eyes/core.
_BOSS_PIXELS = {
    "8bit": (
        "....11111111....", "..111111111111..", ".11221111221111.",
        "1122331112332211", "1122331112332211", "1111111111111111",
        ".11111111111111.", "..1111....1111..", ".1111......1111.",
        "1111........1111",
    ),
    "16bit": (
        "...1111111111...", "..111111111111..", ".11122222211111.",
        "1111223333221111", "1111223333221111", "1112222222111111",
        ".11111111111111.", "..1111....1111..", ".1111......1111.",
        "11.1........1.11",
    ),
    "arcade": (
        "11..11111111..11", "1111111111111111", "1122111111112211",
        "1122331112332211", "1122331112332211", "1111111111111111",
        ".11111111111111.", "..1111....1111..", ".1111......1111.",
        "1111........1111",
    ),
}

# 10-column alien masks used beside the boss: 1/2 are the two sprite tones,
# 3 is the eye glint.  They share the boss's bucket pipeline, so they cost no
# extra shapes.
_ALIEN_PIXELS = {
    "green": (
        "...1111...", "..111111..", ".11221111.", "1122331111",
        "1122331111", "1111111111", ".11.11.11.", "11...11...",
    ),
    "pink": (
        "..11..11..", "...1111...", "..111111..", ".11221111.",
        "1122331111", "1111111111", ".11111111.", ".11....11.",
    ),
}


def _boss_pixels(cx, cy, unit, pattern, rng):
    rows, cols = len(pattern), max(len(row) for row in pattern)
    origin_x, origin_y = cx - cols * unit / 2, cy - rows * unit / 2
    buckets = {"1": [], "2": [], "3": []}
    for row_index, row in enumerate(pattern):
        for col_index, char in enumerate(row):
            if char not in buckets:
                continue
            jitter = rng.uniform(-0.018, 0.018) * unit
            buckets[char].append(_rect(
                origin_x + col_index * unit + jitter,
                origin_y + row_index * unit, unit * 0.94, unit * 0.94))
    return buckets


def _sea_creature(cx, cy, size, kind, flip=1):
    if kind == "whale":
        points = [
            (-1.6, 0.0), (-0.9, -0.42), (0.7, -0.38), (1.3, -0.12),
            (1.7, -0.5), (1.5, 0.0), (1.7, 0.5), (1.3, 0.12),
            (0.7, 0.38), (-0.9, 0.42),
        ]
    elif kind == "shark":
        points = [
            (-1.6, 0.0), (-0.5, -0.45), (0.0, -1.0), (0.3, -0.35),
            (1.4, -0.12), (1.7, 0.0), (1.4, 0.12), (0.3, 0.35),
            (-0.5, 0.45),
        ]
    else:  # manta
        points = [
            (-1.6, -0.05), (-0.4, -0.38), (0.0, -0.16), (0.4, -0.38),
            (1.6, -0.05), (0.5, 0.1), (0.0, 0.46), (-0.5, 0.1),
        ]
    return [(cx + flip * dx * size, cy + dy * size) for dx, dy in points]


def _wide_canvas(w: float, h: float) -> bool:
    """True for slide-like regions whose left/centre is claimed by text cards."""
    return w / max(h, 1e-6) >= 1.6


def _perimeter(box, count: int, inset: float, *,
               edges=("top", "right", "bottom", "left")):
    x, y, w, h = box
    x0, y0 = x + inset, y + inset
    x1, y1 = x + w - inset, y + h - inset
    if x1 <= x0 or y1 <= y0:
        return []
    top, side = x1 - x0, y1 - y0
    lengths = {"top": top, "right": side, "bottom": top, "left": side}
    chosen = [(edge, lengths[edge]) for edge in edges if lengths[edge] > 0]
    total = sum(length for _, length in chosen)
    if not total:
        return []
    points = []
    for i in range(count):
        dist = (i + 0.5) * total / count
        for edge, length in chosen:
            if dist < length:
                break
            dist -= length
        else:  # pragma: no cover - guard against float drift
            continue
        if edge == "top":
            points.append((x0 + dist, y0))
        elif edge == "right":
            points.append((x1, y0 + dist))
        elif edge == "bottom":
            points.append((x1 - dist, y1))
        else:
            points.append((x0, y1 - dist))
    return points


def _add_glow(shape, color: str, amount: float) -> None:
    sp_pr = shape._element.spPr
    old = sp_pr.find(qn("a:effectLst"))
    if old is not None:
        sp_pr.remove(old)
    effect = etree.SubElement(sp_pr, qn("a:effectLst"))
    glow = etree.SubElement(effect, qn("a:glow"),
                            rad=str(int(40000 + 90000 * max(0.0, min(1.0, amount)))))
    srgb = etree.SubElement(glow, qn("a:srgbClr"), val=color)
    v._alpha(srgb, 0.35 + 0.5 * max(0.0, min(1.0, amount)))


def _name(shape, scene: str, label: str):
    shape.name = f"Deckwright Scene {scene} {label}"
    shape.shadow.inherit = False
    return shape


def _compound(slide, scene, label, polygons, color, opacity, box,
              *, glow=0.0, glow_color=None):
    x, y, w, h = box
    clipped = []
    for poly in polygons:
        poly = _clip_polygon(poly, x, y, x + w, y + h)
        if len(poly) >= 3:
            clipped.append(poly)
    if not clipped:
        return None
    shape = compound_polygons(slide, clipped, color,
                              opacity=max(0.0, min(1.0, opacity)),
                              label=f"Scene {label}")
    if shape is None:
        return None
    _name(shape, scene, label)
    if glow and glow_color:
        _add_glow(shape, glow_color, glow)
    return shape


def _solid(slide, scene, label, x, y, w, h, color, box, *, opacity=1.0,
           shape_type=MSO_SHAPE.RECTANGLE, rotation=0, glow=0.0,
           glow_color=None):
    bx, by, bw, bh = box
    left, top = max(bx, x), max(by, y)
    right, bottom = min(bx + bw, x + w), min(by + bh, y + h)
    if right - left <= 1e-4 or bottom - top <= 1e-4:
        return None
    shape = v.solid(slide, left, top, right - left, bottom - top, color,
                    opacity=max(0.0, min(1.0, opacity)), shape_type=shape_type,
                    rotation=rotation, label=f"Scene {label}")
    _name(shape, scene, label)
    if glow:
        _add_glow(shape, glow_color or color, glow)
    return shape


def _gradient(slide, scene, label, x, y, w, h, colors, box, *, kind="linear", angle=0):
    bx, by, bw, bh = box
    left, top = max(bx, x), max(by, y)
    right, bottom = min(bx + bw, x + w), min(by + bh, y + h)
    if right - left <= 1e-4 or bottom - top <= 1e-4:
        return None
    shape = v.gradient(slide, left, top, right - left, bottom - top, colors,
                       kind=kind, angle=angle, label=f"Scene {label}")
    return _name(shape, scene, label)


def _set_layer(slide, shapes, foreground: bool) -> None:
    if foreground:
        return
    tree = slide.shapes._spTree
    anchor = 2  # p:nvGrpSpPr and p:grpSpPr are the first two children.
    for shape in shapes:
        element = shape._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
        tree.insert(anchor, element)
        anchor += 1


# ---------------------------------------------------------------------------
# Scene renderers.  Each returns at most SCENE_LIBRARY[name]["shape_budget"]
# shapes; repeated elements are accumulated into polygon buckets first.
# ---------------------------------------------------------------------------

def _scene_starfield(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("starfield", seed, opts.variant)
    dark, light = _dark(theme), _light(theme)
    out = [_solid(slide, "starfield", "Night Field", x, y, w, h, dark, box,
                  opacity=0.88 * opts.opacity)]
    buckets = [[], [], []]
    colors = [light, _color(theme, "accent", light), _color(theme, "accent2", light)]
    for _ in range(_count(density, opts, 70, 150, 260)):
        cx = x + rng.uniform(0.02, 0.98) * w
        cy = y + rng.uniform(0.02, 0.98) * h
        radius = (0.007 + 0.022 * rng.random()) * (1 + 0.7 * opts.depth)
        bucket = buckets[rng.randrange(3)]
        if rng.random() < 0.12:
            bucket.append(_cross(cx, cy, radius * 2.4, radius * 0.38))
        else:
            bucket.append(_circle(cx, cy, radius, 8))
    for index, (polys, color) in enumerate(zip(buckets, colors)):
        out.append(_compound(slide, "starfield", f"Stars {index + 1}", polys, color,
                             0.85 * opts.opacity, box,
                             glow=opts.glow if index == 0 else 0.0, glow_color=color))
    return out


def _scene_rocket(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("rocket", seed, opts.variant)
    wide = _wide_canvas(w, h)
    if wide:
        # Wide slide-like canvases carry default text cards over the left and
        # centre; keep one complete, vertically centred composition in the
        # right column, with its gantry still clear of the title band.
        centers = [x + w * rng.uniform(0.77, 0.81)]
        scale_step = {"low": 0.96, "medium": 1.0, "high": 1.04}[density]
        puffs = {"low": 4, "medium": 6, "high": 9}[density]
        height_divisor = 6.8
        towers = True
    else:
        count = {"low": 1, "medium": 2, "high": 3}[density]
        centers = [x + w * (index + 0.5) / count for index in range(count)]
        scale_step = 1.0
        puffs = 5
        height_divisor = 5.4
        towers = density == "high" or count == 1
    rockets = len(centers)
    scale = (min(w / (2.7 * rockets + 0.6), h / height_divisor)
             * (0.88 + 0.24 * opts.depth) * scale_step
             * (0.94 + 0.10 * opts.intensity))
    bodies, details, flames, trails, pads = [], [], [], [], []
    light = _light(theme)
    base = y + h * 0.94
    for index, cx in enumerate(centers):
        cy = y + h * (0.44 + 0.10 * (1.0 - opts.launch))
        cy += rng.uniform(-0.015, 0.015) * h
        s = scale * rng.uniform(0.86, 1.10)
        # One closed silhouette per rocket keeps the body layer cheap while
        # the stronger nose, shoulders and fins read at full-slide scale.
        bodies.append([
            (cx, cy - 1.95 * s), (cx + 0.42 * s, cy - 1.05 * s),
            (cx + 0.46 * s, cy + 0.68 * s), (cx + 0.68 * s, cy + 1.02 * s),
            (cx + 0.45 * s, cy + 1.12 * s), (cx - 0.45 * s, cy + 1.12 * s),
            (cx - 0.68 * s, cy + 1.02 * s), (cx - 0.46 * s, cy + 0.68 * s),
            (cx - 0.42 * s, cy - 1.05 * s),
        ])
        # Strap-on boosters, window ring, stripes and fin details reuse the
        # existing accent compound instead of adding shapes.
        for side in (-1, 1):
            bx = cx + side * 0.58 * s
            details.append([
                (bx, cy - 0.92 * s), (bx + side * 0.20 * s, cy - 0.58 * s),
                (bx + side * 0.20 * s, cy + 0.88 * s),
                (bx - side * 0.20 * s, cy + 0.88 * s),
                (bx - side * 0.20 * s, cy - 0.58 * s),
            ])
        details.extend(_ellipse_ring(cx, cy - 0.42 * s,
                                     0.20 * s, 0.20 * s, 0.07 * s, 12))
        details.append(_circle(cx, cy - 0.42 * s, 0.08 * s, 10))
        details.extend([
            [(cx - 0.46 * s, cy + 0.30 * s), (cx - 0.98 * s, cy + 1.06 * s),
             (cx - 0.46 * s, cy + 0.92 * s)],
            [(cx + 0.46 * s, cy + 0.30 * s), (cx + 0.98 * s, cy + 1.06 * s),
             (cx + 0.46 * s, cy + 0.92 * s)],
            _rect(cx - 0.45 * s, cy + 0.18 * s, 0.90 * s, 0.09 * s),
            _rect(cx - 0.45 * s, cy + 0.55 * s, 0.90 * s, 0.10 * s),
        ])
        flame = (1.9 + 1.4 * opts.intensity + rng.random() * 0.5) * s
        tongues = 2 + (density == "high") + (opts.intensity > 1.2)
        for layer in range(tongues):
            spread = (0.26 - 0.055 * layer) * s
            tip = flame * (1.0 - 0.18 * layer)
            flames.append([(cx - spread, cy + 1.08 * s),
                           (cx, cy + tip), (cx + spread, cy + 1.08 * s)])
        # Fit the whole plume between the engine and the pad so higher
        # densities add visible motifs instead of clipped off-slide circles.
        exhaust_span = max(0.5 * s, base + 0.15 * s - (cy + 1.5 * s))
        for puff in range(puffs):
            t = (puff + 0.5) / puffs
            px = cx + rng.uniform(-0.24, 0.24) * s
            py = cy + 1.2 * s + t * exhaust_span
            radius = (0.16 + 0.18 * t) * s
            trails.append(_circle(px, py, radius, 10))
            if puff % 2 == 0:
                trails.extend(_ellipse_ring(px, py, radius * 1.35,
                                            radius * 1.35, radius * 0.22, 10))
        # Pad, flame trench and lattice gantry form a recognisable launch
        # silhouette without crossing into the wide-canvas text column.
        pads.append(_rect(cx - 1.35 * s, base, 2.70 * s, 0.08 * s))
        pads.append(_trapezoid(cx - 0.85 * s, base + 0.08 * s,
                               cx + 0.85 * s, base + 0.08 * s, 0.20 * s))
        pads.append(_segment(cx - 1.35 * s, base + 0.10 * s,
                             cx + 1.35 * s, base + 0.10 * s, 0.05 * s))
        if towers and (wide or index == 0 or density == "high"):
            tx = cx - 1.25 * s
            top = base - 2.1 * s
            pads.append(_segment(tx, base, tx, top, 0.06 * s))
            pads.append(_segment(tx + 0.35 * s, base,
                                 tx + 0.35 * s, top, 0.06 * s))
            step = (base - top) / 5
            for rung in range(5):
                ry = base - rung * step
                pads.append(_segment(tx, ry, tx + 0.35 * s, ry, 0.04 * s))
                pads.append(_segment(tx, ry, tx + 0.35 * s, ry - step, 0.03 * s))
            pads.append(_segment(tx + 0.35 * s, base - 1.55 * s,
                                 cx - 0.45 * s, base - 1.55 * s, 0.05 * s))
    hues = _SCENE_HUES
    body = _compound(slide, "rocket", "Bodies", bodies, hues["nose"],
                     0.96 * opts.opacity, box)
    if body is not None:
        # Red nose and tail skirt around a pale fuselage, in one compound.
        _tones(body, (hues["nose"], light, hues["nose"]),
               0.96 * opts.opacity, angle=90)
    detail = _compound(slide, "rocket", "Details", details, hues["window"],
                       0.95 * opts.opacity, box,
                       glow=opts.glow * 0.5, glow_color=hues["window"])
    flame = _compound(slide, "rocket", "Flames", flames, hues["flame"],
                      0.92 * opts.opacity, box,
                      glow=opts.glow, glow_color=hues["flame"])
    if flame is not None:
        _tones(flame, (hues["flame"], hues["flame_core"], hues["flame"]),
               0.92 * opts.opacity, angle=90)
    exhaust = _compound(slide, "rocket", "Exhaust", trails, hues["cloud"],
                        0.40 * opts.opacity, box)
    if exhaust is not None:
        _tones(exhaust, (hues["cloud"], hues["cloud_light"], hues["cloud"]),
               0.40 * opts.opacity, angle=90)
    return [
        body,
        detail,
        flame,
        exhaust,
        _compound(slide, "rocket", "Launch Pad", pads,
                  _color(theme, "accent", light), 0.78 * opts.opacity, box),
    ]


def _scene_marquee(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("marquee", seed, opts.variant)
    hues = _SCENE_HUES
    # Three seeded crown/apron profiles keep the same marquee vocabulary from
    # producing identical signs for different seeds.
    profile = rng.randrange(3)
    inset = min(w, h) * (0.055 + 0.012 * opts.depth)
    band = max(0.02, inset * 0.42)
    # The sign ground is a red theatre curtain: a solid backing plus seeded
    # folds, banded in two reds so the vertical stripes stay legible.
    stripes = [_rect(x + inset, y + inset, w - 2 * inset, h - 2 * inset)]
    folds = max(8, _count(density, opts, 8, 12, 18))
    for index in range(folds):
        fx = x + inset + (w - 2 * inset) * (index + 0.5) / folds
        fw = (w - 2 * inset) / folds * 0.92
        stripes.append(_curtain_fold(
            fx - fw / 2, fx + fw / 2, y + inset, y + h - inset,
            profile + index * 0.9, steps=8))
    curtain = _compound(slide, "marquee", "Sign Panel Curtain Stripes",
                        stripes, hues["curtain"], 0.88 * opts.opacity, box)
    if curtain is not None:
        _bands(curtain, [hues["curtain"], hues["curtain_shadow"]] * 7
               + [hues["curtain"]], 0.88 * opts.opacity)
    frame = [
        _rect(x + inset, y + inset, band, h - 2 * inset),
        _rect(x + w - inset - band, y + inset, band, h - 2 * inset),
        _rect(x + inset, y + h - inset - band, w - 2 * inset, band),
        _trapezoid(x + w * 0.14, y + inset * 0.12, x + w * 0.86,
                   y + inset * 0.12, inset * (0.25 + 0.12 * profile)),
    ]
    tiers = 2 + (profile == 0) + (density == "high")
    for tier in range(tiers):
        ty = y + inset * (0.16 + tier * 0.30)
        shrink = inset * (0.25 + tier * 0.22)
        frame.append(_rect(x + shrink, ty, w - 2 * shrink, band * 0.42))
    # Inner pinstripes and chevrons read as deco detail without crossing the
    # central eyebrow/headline band.
    frame.append(_rect(x + inset * 1.7, y + inset * 1.5,
                       band * 0.22, h - inset * 3.3))
    frame.append(_rect(x + w - inset * 1.7 - band * 0.22, y + inset * 1.5,
                       band * 0.22, h - inset * 3.3))
    apron_steps = max(5, _count(density, opts, 5, 8, 12))
    for index in range(apron_steps):
        cx = x + w * (index + 0.5) / apron_steps
        frame.append(_chevron(cx, y + h - inset * 0.52,
                              w / apron_steps * 0.72, inset * 0.5, band * 0.7))
    if opts.variant in {"curtain", "theatre"}:
        for side in (0, 1):
            span = w * 0.085
            fx1 = x + w - inset if side else x + inset + span
            fx0 = fx1 - span
            frame.append(_curtain_fold(
                fx0, fx1, y + inset * 1.4, y + h - inset * 1.2,
                profile + side * math.pi, steps=10))
    frame_shape = _compound(slide, "marquee", "Bulb Frame", frame,
                            hues["bulb_gold"], 0.94 * opts.opacity, box)

    # The top run would bisect the centered eyebrow/title cards; distribute
    # the bulbs over the two side runs, the bottom run and a shallower apron.
    # Each bulb gets a contrasting socket ring so its frame reads clearly.
    points = _perimeter(box, _count(density, opts, 30, 48, 72), inset * 1.75,
                        edges=("right", "bottom", "left"))
    radius = min(0.062, min(w, h) * 0.021) * (0.82 + 0.34 * opts.intensity)
    bulbs = [[], []]
    for index, (cx, cy) in enumerate(points):
        bucket = bulbs[index % 2] if profile == 1 else bulbs[rng.randrange(2)]
        bucket.extend(_ellipse_ring(cx, cy, radius * 1.65, radius * 1.65,
                                    radius * 0.42, 8))
        bucket.append(_circle(cx, cy, radius, 8))
        if index % 4 == 0:
            bucket.append(_circle(cx - radius * 0.28, cy - radius * 0.28,
                                  radius * 0.24, 8))
    lower = _count(density, opts, 5, 9, 14)
    lower_y = y + h - inset * (2.0 + 0.25 * profile)
    for index in range(lower):
        cx = x + w * (index + 0.5) / lower + rng.uniform(-0.006, 0.006) * w
        bucket = bulbs[rng.randrange(2)]
        bucket.extend(_ellipse_ring(cx, lower_y, radius * 1.45,
                                    radius * 1.45, radius * 0.38, 8))
        bucket.append(_circle(cx, lower_y, radius * 0.82, 8))
    bulb_a = _compound(slide, "marquee", "Warm Bulbs", bulbs[0],
                       hues["bulb_cream"], 0.96 * opts.opacity, box,
                       glow=opts.glow, glow_color=hues["bulb_cream"])
    bulb_b = _compound(slide, "marquee", "Cool Bulbs", bulbs[1],
                       hues["bulb_gold"], 0.96 * opts.opacity, box,
                       glow=opts.glow * 0.8, glow_color=hues["bulb_gold"])
    return [curtain, frame_shape, bulb_a, bulb_b]


def _scene_pixel_world(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("pixel_world", seed, opts.variant)
    variant = opts.variant
    hues = _SCENE_HUES
    wide = _wide_canvas(w, h)
    # A navy starfield is the constant ground for every pixel-world variant;
    # only the lift between its bands follows the requested depth.
    top = v._blend(hues["navy_lift"], hues["navy"], 0.20 + 0.25 * opts.depth)
    middle = hues["navy"]
    bottom = v._blend(hues["navy"], "000000", 0.25 + 0.10 * opts.depth)
    out = [_gradient(slide, "pixel_world", "Pixel Ground", x, y, w, h,
                     (top, middle, bottom, 0.92 * opts.opacity,
                      0.90 * opts.opacity, 0.92 * opts.opacity), box, angle=90)]

    unit = max(0.055, min(w, h) / (16 if opts.intensity > 1.2 else 12))
    cols = max(4, int(w / unit))
    rows = max(4, int(h / unit))
    terrain, blocks_a, blocks_b, sky = [], [], [], []
    ground_top = rows - max(2, int(rows * (0.30 + 0.08 * opts.depth)))
    for col in range(cols):
        height = max(1, int(2 + 2.2 * math.sin(col * 0.47 + rng.random() * 0.8) ** 2))
        for row in range(ground_top, rows):
            if row < rows - height:
                continue
            shift = unit * 0.5 if row % 2 else 0.0
            terrain.append(_rect(x + col * unit + shift, y + row * unit,
                                 unit * 0.96, unit * 0.96))
    # Distant parallax blocks read as a skyline behind the foreground tiles.
    for index in range(max(4, cols // 5)):
        bx = x + rng.randint(0, max(1, cols - 2)) * unit
        bh = rng.randint(2, max(3, ground_top - 1))
        terrain.append(_rect(bx, y + (ground_top - bh) * unit,
                             unit * 1.4, bh * unit))
    for index in range(max(3, cols // 6)):
        bx = x + rng.randint(1, max(1, cols - 3)) * unit
        bh = rng.randint(2, max(3, ground_top - 1))
        terrain.append(_rect(bx, y + (ground_top - bh) * unit,
                             unit * 1.5, bh * unit))
        terrain.append(_rect(bx + unit * 0.35, y + (ground_top - bh - 1) * unit,
                             unit * 0.36, unit * 0.36))

    # Chunky arcade boss: body, armour and glowing eyes share the existing
    # compound layers, so the silhouette costs no extra shapes.
    mask_key = opts.variant if opts.variant in _BOSS_PIXELS else (
        "8bit" if density == "low" else "arcade")
    boss_unit = min(w * 0.033, h * 0.055) * (0.82 + 0.24 * opts.intensity)
    boss_cx = x + w * (rng.uniform(0.74, 0.79) if wide else rng.uniform(0.46, 0.58))
    boss_cy = y + h * (0.46 if wide else 0.50) + rng.uniform(-0.02, 0.02) * h
    pixels = _boss_pixels(boss_cx, boss_cy, boss_unit, _BOSS_PIXELS[mask_key], rng)
    blocks_b.extend(pixels["1"])
    blocks_a.extend(pixels["2"])
    sky.extend(pixels["3"])
    half_w, half_h = 8 * boss_unit, 5 * boss_unit
    for sx in (-1, 1):
        for sy in (-1, 1):
            hx, hy = boss_cx + sx * half_w, boss_cy + sy * half_h
            blocks_b.append(_segment(hx - sx * boss_unit, hy, hx, hy,
                                     boss_unit * 0.16))
            blocks_b.append(_segment(hx, hy - sy * boss_unit, hx, hy,
                                     boss_unit * 0.16))
    bar_steps = _count(density, opts, 4, 7, 10)
    for index in range(bar_steps):
        blocks_a.append(_rect(
            boss_cx - half_w + index * 2 * half_w / bar_steps,
            boss_cy - half_h - boss_unit * 0.65,
            1.55 * half_w / bar_steps, boss_unit * 0.22))

    # Two smaller alien sprites flank the boss.  They reuse the pixel buckets:
    # green body/armour in the bright layer, pink in the dark layer, eye glints
    # in the starfield layer.
    alien_unit = boss_unit * 0.72
    for key, fx, fy, bucket in (
        ("green", 0.22, 0.38, blocks_a),
        ("pink", 0.42 if wide else 0.66, 0.58, blocks_b),
    ):
        ax = x + w * (fx + rng.uniform(-0.015, 0.015))
        ay = y + h * (fy + rng.uniform(-0.012, 0.012))
        alien = _boss_pixels(ax, ay, alien_unit, _ALIEN_PIXELS[key], rng)
        bucket.extend(alien["1"])
        bucket.extend(alien["2"])
        sky.extend(alien["3"])

    sun_x = x + w * (0.90 if wide else 0.78)
    sun_y = y + h * (0.18 if wide else 0.22)
    sun_radius = 2 if wide else 3
    for dy in range(-sun_radius, sun_radius + 1):
        for dx in range(-sun_radius, sun_radius + 1):
            if dx * dx + dy * dy <= sun_radius * sun_radius + 1:
                sky.append(_rect(sun_x + dx * unit, sun_y + dy * unit,
                                 unit * 0.9, unit * 0.9))
    star_count = _count(density, opts, 8, 15, 26)
    for _ in range(star_count if variant != "day" else star_count // 2):
        sx = x + rng.random() * w
        sy = y + rng.uniform(0.05, 0.55) * h
        size = unit * rng.uniform(0.14, 0.30)
        sky.append(_rect(sx, sy, size, size))
    if variant == "island":
        for index in range(3):
            ix = x + w * (index + 0.5) / 3 + rng.uniform(-0.02, 0.02) * w
            iy = y + h * rng.uniform(0.26, 0.52)
            blocks_a.append(_rect(ix - unit * 1.6, iy, unit * 3.2, unit * 0.5))
            terrain.append(_rect(ix - unit * 1.1, iy + unit * 0.5,
                                 unit * 2.2, unit * 0.35))

    out.extend([
        _compound(slide, "pixel_world", "Terrain", terrain,
                  hues["brick"], 0.88 * opts.opacity, box),
        _compound(slide, "pixel_world", "Blocks Bright", blocks_a,
                  hues["alien_green"], 0.90 * opts.opacity, box),
        _compound(slide, "pixel_world", "Blocks Dark", blocks_b,
                  hues["alien_pink"], 0.90 * opts.opacity, box),
        _compound(slide, "pixel_world", "Sky Pixels", sky,
                  _light(theme), 0.82 * opts.opacity, box,
                  glow=opts.glow, glow_color=_light(theme)),
    ])
    return out


def _scene_underwater(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("underwater", seed, opts.variant)
    light = _light(theme)
    hues = _SCENE_HUES
    wide = _wide_canvas(w, h)
    depth = opts.depth
    top = v._blend(hues["water_bright"], light,
                   0.22 if opts.variant == "surface" else 0.0)
    middle = v._blend(hues["water_bright"], hues["water_mid"],
                      0.40 + 0.22 * depth)
    bottom = v._blend(hues["water_deep"], "041B2B", 0.18 + 0.22 * depth)
    surface = _gradient(slide, "underwater", "Water Column", x, y, w, h,
                        (top, middle, bottom,
                         0.86 * opts.opacity, 0.78 * opts.opacity,
                         0.74 * opts.opacity), box, angle=90)

    waves, fish, bubbles, weeds = [], [], [], []
    amplitude = h * (0.035 if opts.variant != "wave" else 0.075)
    bands = 3 + (density == "high")
    for band in range(bands):
        upper, lower = [], []
        base = y + h * (0.05 + band * 0.030 + 0.008 * depth)
        for step in range(29):
            px = x + w * step / 28
            offset = amplitude * math.sin(step * 0.62 + band * 1.3)
            upper.append((px, base + offset))
            lower.append((px, base + 0.042 * h + offset))
        waves.append(upper + list(reversed(lower)))
    # Strong diagonal shafts sweep from the surface toward the seabed; these
    # share the wave compound rather than adding another shape.
    for index in range(_count(density, opts, 6, 10, 16)):
        sx = x + rng.uniform(-0.04, 0.68) * w
        spread = w * rng.uniform(0.018, 0.045) * (0.7 + 0.5 * opts.intensity)
        length = h * rng.uniform(0.52, 0.92)
        drift = h * rng.uniform(0.55, 0.85)
        top_y = y + h * 0.01
        waves.append([(sx - spread, top_y), (sx + spread, top_y),
                      (sx + spread + drift, top_y + length),
                      (sx - spread + drift, top_y + length)])
    for _ in range(_count(density, opts, 6, 10, 16)):
        gx = x + rng.uniform(0.03, 0.97) * w
        gy = y + h * rng.uniform(0.035, 0.095)
        waves.append(_rect(gx, gy, w * rng.uniform(0.012, 0.038), h * 0.005))

    # A seeded hero silhouette anchors the composition; small fish form the
    # surrounding school so the layer reads at both slide and card scale.
    kind = rng.choice(("manta", "shark", "whale"))
    creature_cx = x + w * (rng.uniform(0.76, 0.80) if wide
                           else rng.uniform(0.40, 0.60))
    creature_cy = y + h * (0.26 + 0.26 * depth) + rng.uniform(-0.03, 0.03) * h
    creature_size = (min(w, h) * rng.uniform(0.13, 0.19)
                     * (0.80 + 0.35 * opts.intensity))
    fish.append(_sea_creature(creature_cx, creature_cy, creature_size, kind,
                              1 if wide else (1 if rng.random() < 0.5 else -1)))
    for _ in range(_count(density, opts, 6, 11, 18)):
        cx = x + rng.uniform(0.08, 0.92) * w
        cy = y + rng.uniform(0.26, 0.84) * h
        size = min(w, h) * rng.uniform(0.022, 0.052)
        flip = -1 if rng.random() < 0.5 else 1
        fish.append([(cx + flip * size * 1.3, cy),
                     (cx - flip * size * 0.9, cy + size * 0.55),
                     (cx - flip * size * 0.9, cy - size * 0.55)])
        fish.append([(cx - flip * size * 0.9, cy),
                     (cx - flip * size * 1.6, cy + size * 0.7),
                     (cx - flip * size * 1.6, cy - size * 0.7)])

    for _ in range(_count(density, opts, 8, 16, 26)):
        bx = x + rng.uniform(0.04, 0.96) * w
        by = y + rng.uniform(0.12, 0.92) * h
        radius = min(w, h) * rng.uniform(0.008, 0.032) * (1 + 0.6 * depth)
        bubbles.extend(_ring_poly(bx, by, radius, radius * 0.28, 8))
        bubbles.append(_circle(bx + radius * 0.3, by - radius * 0.3,
                               radius * 0.16, 8))
    columns = _count(density, opts, 2, 3, 4)
    for column in range(columns):
        bx = x + w * (column + 0.5) / columns + rng.uniform(-0.02, 0.02) * w
        for step in range(_count(density, opts, 3, 4, 5)):
            by = y + h * (0.88 - step * 0.12) + rng.uniform(-0.01, 0.01) * h
            radius = min(w, h) * rng.uniform(0.012, 0.026)
            bubbles.extend(_ring_poly(bx, by, radius, radius * 0.26, 8))

    seabed_top, seabed_bottom = [], []
    for step in range(25):
        px = x + w * step / 24
        py = y + h * (0.90 + 0.022 * math.sin(step * 0.72 + 1.1))
        seabed_top.append((px, py))
    seabed_bottom = [(x + w, y + h), (x, y + h)]
    weeds.append(seabed_top + seabed_bottom)
    root_count = 5 + (2 if opts.variant == "reef" else 0) + (density == "high")
    for index in range(root_count):
        base_x = x + w * (index + 0.5) / root_count
        height = (h * rng.uniform(0.18, 0.38) * (1 + 0.4 * depth)
                  * (0.85 if opts.variant == "surface" else 1.1 if
                     opts.variant == "depth" else 1.0))
        for step in range(8):
            t0, t1 = step / 8, (step + 1) / 8
            sway = w * 0.03 * math.sin(t0 * 5 + index)
            weeds.append(_segment(base_x + sway, y + h - height * t0,
                                  base_x - sway * 0.4, y + h - height * t1,
                                  min(w, h) * 0.012))
            if step % 2 == 0:
                leaf_x = base_x + sway
                leaf_y = y + h - height * t0
                side = 1 if (step + index) % 2 else -1
                weeds.append(_segment(
                    leaf_x, leaf_y, leaf_x + side * w * 0.035,
                    leaf_y - height * 0.11, min(w, h) * 0.009))
    shafts = _compound(slide, "underwater", "Surface Waves", waves,
                       hues["shaft"], 0.42 * opts.opacity, box)
    fish_shape = _compound(slide, "underwater", "Fish", fish,
                           hues["seaweed_pink"], 0.86 * opts.opacity, box)
    bubbles_shape = _compound(slide, "underwater", "Bubbles", bubbles, light,
                              0.66 * opts.opacity, box,
                              glow=opts.glow, glow_color=light)
    seaweed = _compound(slide, "underwater", "Seaweed", weeds,
                        hues["seaweed_teal"], 0.78 * opts.opacity, box)
    if seaweed is not None:
        _tones(seaweed, (hues["seaweed_teal"],
                         v._blend(hues["seaweed_teal"], hues["seaweed_pink"], 0.55),
                         hues["seaweed_pink"]), 0.78 * opts.opacity)
    return [surface, shafts, fish_shape, bubbles_shape, seaweed]


def _scene_confetti(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("confetti", seed, opts.variant)
    palette = _palette(theme)
    while len(palette) < 5:
        palette.append(palette[-1])
    buckets = [[] for _ in range(5)]
    for _ in range(_count(density, opts, 40, 95, 170)):
        if opts.variant == "blast":
            cx = x + w * (0.5 + 0.48 * (rng.random() ** 2) * rng.choice((-1, 1)))
            cy = y + h * (0.5 + 0.46 * (rng.random() ** 2) * rng.choice((-1, 1)))
        else:
            cx, cy = x + rng.random() * w, y + rng.random() * h
        width = min(w, h) * rng.uniform(0.008, 0.022)
        height = width * rng.uniform(1.6, 3.2)
        buckets[rng.randrange(5)].append(
            _rot_rect(cx, cy, width, height, rng.uniform(0, math.pi)))
    return [
        _compound(slide, "confetti", f"Confetti {index + 1}", polys, color,
                  0.90 * opts.opacity, box,
                  glow=opts.glow if index == 0 else 0.0, glow_color=color)
        for index, (polys, color) in enumerate(zip(buckets, palette[:5]))
    ]


def _scene_speedlines(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("speedlines", seed, opts.variant)
    if opts.variant == "side":
        cx, cy = x + w * 0.05, y + h * 0.5
    elif opts.variant == "tunnel":
        cx, cy = x + w * 0.5, y + h * 0.62
    else:
        cx, cy = x + w * 0.52, y + h * (0.45 if opts.variant != "warp" else 0.5)
    cx += math.sin(math.radians(getattr(style, "gradient_angle", 0))) * w * 0.03
    outer = math.hypot(w, h) * (0.75 + 0.35 * opts.intensity)
    palette = _palette(theme)
    colors = [palette[0], palette[1] if len(palette) > 1 else _light(theme),
              _light(theme)]
    shapes = []
    for group in range(3):
        polys = []
        for index in range(_count(density, opts, 18, 38, 66)):
            angle = 2 * math.pi * (index + rng.random() * 0.6) / 38 + group * 0.11
            inner = outer * (0.04 + 0.16 * rng.random())
            length = outer * (0.45 + 0.55 * rng.random()) * (0.7 + 0.6 * opts.depth)
            polys.append(_ray(cx, cy, inner, min(outer, inner + length), angle,
                              min(w, h) * (0.004 + 0.008 * rng.random())))
        shapes.append(_compound(slide, "speedlines", f"Speed Lines {group + 1}",
                                polys, colors[group],
                                (0.78 - group * 0.16) * opts.opacity, box,
                                glow=opts.glow if group == 0 else 0.0,
                                glow_color=colors[group]))
    return shapes


def _scene_fireworks(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("fireworks", seed, opts.variant)
    sky = _solid(slide, "fireworks", "Night Sky", x, y, w, h, _dark(theme), box,
                 opacity=0.86 * opts.opacity)
    palette = _palette(theme)
    groups = [[], [], [], []]
    bursts_per_group = 2 if density == "high" else 1
    for group in range(4):
        color = palette[group % len(palette)]
        for burst in range(bursts_per_group):
            bx = x + w * (0.12 + 0.76 * rng.random())
            by = y + h * (0.18 + 0.55 * (1 - opts.launch) * rng.random())
            radius = min(w, h) * (0.11 + 0.10 * rng.random()) * (0.75 + 0.5 * opts.intensity)
            rays = _count(density, opts, 10, 18, 27)
            for ray in range(rays):
                angle = 2 * math.pi * ray / rays + rng.uniform(-0.06, 0.06)
                groups[group].append(_ray(bx, by, radius * 0.12, radius,
                                          angle, radius * 0.035))
                if opts.variant == "trail":
                    groups[group].append(_circle(
                        bx + radius * 0.72 * math.cos(angle),
                        by + radius * 0.72 * math.sin(angle), radius * 0.045, 8))
            if opts.variant == "ring":
                groups[group].extend(_ring_poly(bx, by, radius * 0.62,
                                                radius * 0.045, 18))
            groups[group].append(_circle(bx, by, radius * 0.11, 12))
    return [sky] + [
        _compound(slide, "fireworks", f"Burst {index + 1}", polys,
                  palette[index % len(palette)], 0.92 * opts.opacity, box,
                  glow=opts.glow if index == 0 else 0.0,
                  glow_color=palette[index % len(palette)])
        for index, polys in enumerate(groups)
    ]


def _scene_sunburst(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("sunburst", seed, opts.variant)
    if _wide_canvas(w, h):
        # Slide-like canvases put a title card over the upper centre; keep the
        # burst low and to the right so its ray tips stay part of the motif.
        cx, cy = x + w * 0.77, y + h * 0.56
        radius = min(w, h) * 0.28
    else:
        cx, cy = x + w * 0.5, y + h * 0.5
        radius = min(w, h) * 0.5
    accent, alt = _color(theme, "accent"), _color(theme, "accent2")
    disc = _solid(slide, "sunburst", "Sun Disc", cx - radius * 0.19,
                  cy - radius * 0.19, radius * 0.38, radius * 0.38, accent, box,
                  shape_type=MSO_SHAPE.OVAL, opacity=0.94 * opts.opacity,
                  glow=opts.glow, glow_color=accent)
    start = math.radians(getattr(style, "gradient_angle", 0))
    rays_a, rays_b = [], []
    for index in range(_count(density, opts, 16, 30, 48)):
        angle = start + 2 * math.pi * index / 34 + rng.uniform(-0.03, 0.03)
        if opts.variant == "half" and math.sin(angle) < 0:
            continue
        inner = radius * (0.22 + 0.05 * rng.random())
        outer = radius * (0.55 + 0.40 * rng.random()) * (0.75 + 0.5 * opts.depth)
        ray = _ray(cx, cy, inner, outer, angle, radius * (0.012 + 0.012 * rng.random()))
        (rays_a if index % 2 else rays_b).append(ray)
    ring = _ring_poly(cx, cy, radius * 0.25, radius * 0.014, 24)
    return [
        disc,
        _compound(slide, "sunburst", "Long Rays", rays_a, accent,
                  0.80 * opts.opacity, box),
        _compound(slide, "sunburst", "Short Rays", rays_b, alt,
                  0.62 * opts.opacity, box),
        _compound(slide, "sunburst", "Core Ring", ring, _light(theme),
                  0.78 * opts.opacity, box),
    ]


def _scene_grid(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("grid", seed, opts.variant)
    accent, alt = _color(theme, "accent"), _color(theme, "accent2")
    dark, light = _dark(theme), _light(theme)
    profile = rng.randrange(3)
    base = _color(theme, "bg_alt")
    wash = _gradient(slide, "grid", "Grid Ground", x, y, w, h,
                     (v._blend(base, light, 0.08), base,
                      v._blend(base, dark, 0.18 + 0.14 * opts.depth),
                      0.84 * opts.opacity, 0.78 * opts.opacity,
                      0.74 * opts.opacity), box,
                     angle=90 if profile != 1 else 0)
    steps = _count(density, opts, 8, 14, 22)
    minor, major, nodes = [], [], []
    thickness = min(w, h) * 0.0035 * (0.85 + 0.30 * opts.intensity)
    if opts.variant == "perspective":
        vx, vy = x + w * 0.5, y + h * 0.08
        for index in range(steps + 1):
            px = x + w * index / steps
            minor.append(_segment(vx, vy, px, y + h, thickness))
            py = y + h * (index / steps) ** 1.7
            minor.append(_segment(x, py, x + w, py, thickness))
        for index in range(0, steps + 1, 4):
            px = x + w * index / steps
            major.append(_segment(vx, vy, px, y + h, thickness * 2.2))
            py = y + h * (index / steps) ** 1.7
            major.append(_segment(x, py, x + w, py, thickness * 2.2))
        nodes.extend(_circle(vx, vy, thickness * 3, 10))
    elif opts.variant == "isometric":
        for index in range(steps + 1):
            px = x + w * index / steps
            minor.append(_segment(px, y, px + w * 0.22, y + h, thickness))
            minor.append(_segment(px, y + h, px + w * 0.22, y, thickness))
        for index in range(0, steps + 1, 4):
            px = x + w * index / steps
            major.append(_segment(px, y, px + w * 0.22, y + h, thickness * 2.2))
    else:
        for index in range(steps + 1):
            px = x + w * index / steps
            py = y + h * index / steps
            minor.append(_segment(px, y, px, y + h, thickness))
            minor.append(_segment(x, py, x + w, py, thickness))
            if index % 4 == 0:
                major.append(_segment(px, y, px, y + h, thickness * 2.2))
                major.append(_segment(x, py, x + w, py, thickness * 2.2))
        for row in range(0, steps + 1, 3):
            for col in range(0, steps + 1, 3):
                if rng.random() < 0.7:
                    nodes.append(_circle(x + w * col / steps, y + h * row / steps,
                                         thickness * 3.4, 10))
    # A seeded depth band, edge ticks and ringed intersections make the grid
    # read as a drafted environment rather than a flat line pattern.
    minor.append(_rect(x, y + h * (0.58 + 0.08 * profile), w,
                       thickness * (2.5 + 3.0 * opts.depth)))
    tick_count = max(3, steps // 2)
    for index in range(tick_count):
        tx = x + w * (index + 0.5) / tick_count
        major.append(_segment(tx, y, tx, y + h * 0.018, thickness * 2.0))
        major.append(_segment(tx, y + h * 0.982, tx, y + h, thickness * 2.0))
    node_target = _count(density, opts, 6, 12, 20)
    for index in range(node_target):
        t = (index + 0.5) / node_target
        if opts.variant == "perspective":
            nx, ny = x + w * t, y + h * t ** 1.7
        elif opts.variant == "isometric":
            nx, ny = x + w * t + w * 0.11, y + h * (0.25 + 0.5 * t)
        else:
            nx, ny = x + rng.random() * w, y + rng.random() * h
        radius = thickness * (2.0 + 1.5 * rng.random())
        nodes.extend(_ellipse_ring(nx, ny, radius, radius, radius * 0.35, 8))
    return [
        wash,
        _compound(slide, "grid", "Minor Lines", minor,
                  v._blend(dark, accent, 0.45), 0.34 * opts.opacity, box),
        _compound(slide, "grid", "Major Lines", major, accent,
                  0.66 * opts.opacity, box),
        _compound(slide, "grid", "Nodes", nodes, alt,
                  0.88 * opts.opacity, box, glow=opts.glow, glow_color=alt),
    ]


def _scene_risograph(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("risograph", seed, opts.variant)
    paper = _solid(slide, "risograph", "Paper", x, y, w, h, _light(theme), box,
                   opacity=0.92 * opts.opacity)
    palette = _palette(theme)
    offset = min(w, h) * (0.075 if opts.variant == "misprint" else
                          0.018 if opts.variant == "clean" else 0.04) * (0.6 + opts.depth)
    layers = [[], [], []]
    dot_count = _count(density, opts, 8, 14, 22)
    for layer in range(3):
        dx, dy = offset * (layer - 1), offset * (1 - layer)
        cx, cy = x + w * 0.5 + dx, y + h * 0.48 + dy
        radius = min(w, h) * (0.28 + 0.05 * layer)
        layers[layer].append(_circle(cx, cy, radius, 28))
        layers[layer].append(_rect(x + w * 0.16 + dx, y + h * 0.62 + dy,
                                   w * 0.60, h * 0.10))
        for _ in range(dot_count):
            gx = x + rng.uniform(0.10, 0.90) * w + dx
            gy = y + rng.uniform(0.12, 0.88) * h + dy
            layers[layer].append(_circle(gx, gy, min(w, h) * 0.008, 8))
    marks = []
    corner = min(w, h) * 0.035
    for mx, my in ((x + corner, y + corner), (x + w - corner, y + corner),
                   (x + corner, y + h - corner), (x + w - corner, y + h - corner)):
        marks.append(_segment(mx - corner * 0.5, my, mx + corner * 0.5, my,
                              corner * 0.12))
        marks.append(_segment(mx, my - corner * 0.5, mx, my + corner * 0.5,
                              corner * 0.12))
    return [
        paper,
        *[_compound(slide, "risograph", f"Ink {index + 1}", polys,
                    palette[index % len(palette)], 0.52 * opts.opacity, box)
          for index, polys in enumerate(layers)],
        _compound(slide, "risograph", "Registration", marks,
                  _dark(theme), 0.72 * opts.opacity, box,
                  glow=opts.glow, glow_color=_dark(theme)),
    ]


def _scene_glitch(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("glitch", seed, opts.variant)
    colors = [_color(theme, "accent2"), _color(theme, "accent"),
              _dark(theme), _light(theme)]
    groups = [[], [], [], []]
    for _ in range(_count(density, opts, 6, 12, 22)):
        row = rng.randrange(4)
        by = y + rng.random() * h
        if opts.variant == "scanline":
            width, height = w * rng.uniform(0.25, 1.0), h * 0.004
        elif opts.variant == "block":
            width, height = w * rng.uniform(0.10, 0.45), h * rng.uniform(0.03, 0.10)
        else:
            width, height = w * rng.uniform(0.18, 0.72), h * rng.uniform(0.006, 0.035)
        shift = (rng.random() - 0.5) * w * 0.12 * opts.intensity
        bx = x + rng.random() * w * 0.55 + shift
        groups[row].append(_rect(bx, by, width, height))
        if opts.variant == "tear" and row < 2:
            groups[(row + 1) % 4].append(_rect(bx + w * 0.02, by + height,
                                               width * 0.6, height * 0.6))
    return [
        _compound(slide, "glitch", f"Channel {index + 1}", polys, color,
                  (0.78 - index * 0.12) * opts.opacity, box,
                  glow=opts.glow if index == 1 else 0.0, glow_color=color)
        for index, (polys, color) in enumerate(zip(groups, colors))
    ]


def _scene_smoke(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("smoke", seed, opts.variant)
    spread = 1.25 if opts.variant == "mist" else 0.72 if opts.variant == "steam" else 1.0
    colors = [_color(theme, "ink_soft"), _color(theme, "accent2"),
              _color(theme, "accent")]
    plumes = [[], [], []]
    embers = []
    for layer in range(3):
        for index in range(_count(density, opts, 8, 15, 24)):
            t = rng.random()
            cx = x + w * (0.5 + (rng.random() - 0.5) * spread * (0.3 + t))
            cy = y + h * (0.92 - t * (0.55 + 0.30 * opts.depth))
            radius = min(w, h) * (0.025 + 0.075 * t) * (0.75 + 0.5 * opts.intensity)
            plumes[layer].append(_circle(cx + layer * radius * 0.18,
                                         cy + layer * radius * 0.12,
                                         radius, 14))
    for _ in range(_count(density, opts, 4, 8, 14)):
        embers.append(_circle(x + rng.uniform(0.30, 0.70) * w,
                              y + rng.uniform(0.80, 0.97) * h,
                              min(w, h) * 0.006, 8))
    shapes = [
        _compound(slide, "smoke", f"Plume {index + 1}", polys, color,
                  (0.42 - index * 0.07) * opts.opacity, box)
        for index, (polys, color) in enumerate(zip(plumes, colors))
    ]
    shapes.append(_compound(slide, "smoke", "Embers", embers, colors[2],
                            0.86 * opts.opacity, box,
                            glow=opts.glow, glow_color=colors[2]))
    return shapes


def _scene_bubbles(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("bubbles", seed, opts.variant)
    light, accent = _light(theme), _color(theme, "accent")
    wash = _solid(slide, "bubbles", "Water Tint", x, y, w, h, accent,
                  box, opacity=0.18 * opts.opacity)
    outlines, cores, glints = [], [], []
    count = _count(density, opts, 14, 26, 44)
    if opts.variant == "soda":
        count *= 2
    for _ in range(count):
        cx = x + rng.uniform(0.03, 0.97) * w
        cy = y + rng.uniform(0.03, 0.97) * h
        radius = min(w, h) * rng.uniform(0.012, 0.052)
        if opts.variant == "soap":
            radius *= 1.5
        outlines.extend(_ring_poly(cx, cy, radius, radius * 0.22, 14))
        if rng.random() < 0.6:
            cores.append(_circle(cx, cy, radius * 0.72, 12))
        glints.append(_circle(cx - radius * 0.35, cy - radius * 0.38,
                              radius * 0.16, 8))
    return [
        wash,
        _compound(slide, "bubbles", "Outlines", outlines, light,
                  0.82 * opts.opacity, box,
                  glow=opts.glow, glow_color=light),
        _compound(slide, "bubbles", "Cores", cores, _color(theme, "accent2"),
                  0.30 * opts.opacity, box),
        _compound(slide, "bubbles", "Glints", glints, light,
                  0.96 * opts.opacity, box),
    ]



def _scene_coral(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("coral", seed, opts.variant)
    seabed = _solid(slide, "coral", "Seabed", x, y, w, h,
                    v._blend(_dark(theme), _color(theme, "accent2"), 0.25), box,
                    opacity=0.82 * opts.opacity)
    branches_a, branches_b, polyps, sand = [], [], [], []
    roots = {"low": 3, "medium": 5, "high": 7}[density]

    def grow(cx, cy, angle, length, width, level, bucket):
        if level <= 0 or length < min(w, h) * 0.02:
            polyps.append(_circle(cx, cy, width * 1.4, 10))
            return
        ex, ey = cx + length * math.cos(angle), cy + length * math.sin(angle)
        bucket.append(_segment(cx, cy, ex, ey, width))
        if opts.variant == "fan":
            spread = 0.34
        else:
            spread = 0.46 + 0.1 * rng.random()
        grow(ex, ey, angle - spread, length * 0.72, width * 0.68, level - 1, bucket)
        grow(ex, ey, angle + spread, length * 0.72, width * 0.68, level - 1,
             branches_b if bucket is branches_a else branches_a)

    for index in range(roots):
        base_x = x + w * (index + 0.5) / roots
        height = h * rng.uniform(0.25, 0.48) * (0.8 + 0.4 * opts.depth)
        grow(base_x, y + h * 0.96, -math.pi / 2 + rng.uniform(-0.35, 0.35),
             height / 3, min(w, h) * 0.022, 3, branches_a if index % 2 else branches_b)
    for _ in range(_count(density, opts, 8, 16, 28)):
        sand.append(_circle(x + rng.random() * w, y + h * rng.uniform(0.86, 0.99),
                            min(w, h) * 0.005, 8))
    palette = _palette(theme)
    return [
        seabed,
        _compound(slide, "coral", "Coral Primary", branches_a, palette[0],
                  0.92 * opts.opacity, box,
                  glow=opts.glow, glow_color=palette[0]),
        _compound(slide, "coral", "Coral Secondary", branches_b,
                  palette[1] if len(palette) > 1 else palette[0],
                  0.88 * opts.opacity, box),
        _compound(slide, "coral", "Polyps", polyps, _light(theme),
                  0.82 * opts.opacity, box),
        _compound(slide, "coral", "Sand", sand, _color(theme, "accent2"),
                  0.54 * opts.opacity, box),
    ]


def _curtain_fold(x0, x1, y0, y1, phase, steps=14):
    top, bottom = [], []
    span = x1 - x0
    for i in range(steps + 1):
        t = i / steps
        wobble = math.sin(t * math.pi * 3 + phase) * span * 0.12
        top.append((x0 + t * span + wobble * 0.4, y0))
        bottom.append((x0 + t * span + wobble, y1))
    return top + list(reversed(bottom))


def _scene_curtains(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("curtains", seed, opts.variant)
    accent, alt = _color(theme, "accent"), _color(theme, "accent2")
    opening = (0.36 if opts.variant == "open" else 0.49 if opts.variant == "closed" else 0.41) + rng.uniform(-0.018, 0.018)
    valance = [_rect(x, y, w, h * 0.12)]
    scallops = max(5, _count(density, opts, 5, 8, 12))
    for index in range(scallops):
        cx = x + w * (index + 0.5) / scallops
        valance.append(_circle(cx, y + h * 0.12, w / scallops * 0.55, 12))
    valance_shape = _compound(slide, "curtains", "Valance", valance, accent,
                              0.92 * opts.opacity, box)
    left, right = [], []
    folds = max(4, _count(density, opts, 4, 7, 11))
    for index in range(folds):
        share = w * opening / folds
        left.append(_curtain_fold(x + index * share, x + (index + 1) * share + w * 0.01,
                                  y + h * 0.10, y + h, index * 0.8))
        right.append(_curtain_fold(x + w - (index + 1) * share - w * 0.01,
                                   x + w - index * share,
                                   y + h * 0.10, y + h, index * 0.8 + math.pi))
    left_shape = _compound(slide, "curtains", "Left Folds", left,
                           v._blend(accent, _dark(theme), 0.22),
                           0.90 * opts.opacity, box)
    right_shape = _compound(slide, "curtains", "Right Folds", right,
                            v._blend(accent, _dark(theme), 0.12),
                            0.90 * opts.opacity, box)
    ties = []
    for side in (0, 1):
        tx = x + w * opening * 0.72 if side == 0 else x + w * (1 - opening * 0.72)
        ty = y + h * 0.62
        ties.append(_segment(tx - w * 0.045, ty, tx + w * 0.045, ty, h * 0.018))
        ties.append(_circle(tx, ty + h * 0.03, h * 0.026, 10))
    tie_shape = _compound(slide, "curtains", "Tiebacks", ties, alt,
                          0.92 * opts.opacity, box,
                          glow=opts.glow, glow_color=alt)
    return [valance_shape, left_shape, right_shape, tie_shape]


def _scene_bulbs(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("bulbs", seed, opts.variant)
    accent, alt = _color(theme, "accent"), _color(theme, "accent2")
    sag = h * (0.22 if opts.variant == "garland" else 0.10) * rng.uniform(0.88, 1.12)
    wire_y = y + h * 0.20
    wire = []
    segments = 40
    for index in range(segments):
        t0, t1 = index / segments, (index + 1) / segments
        y0 = wire_y + sag * math.sin(t0 * math.pi) ** 2
        y1 = wire_y + sag * math.sin(t1 * math.pi) ** 2
        wire.append(_segment(x + w * t0, y0, x + w * t1, y1, h * 0.008))
    count = _count(density, opts, 10, 18, 28)
    glows, cores, sockets = [], [], []
    radius = min(w, h) * 0.045
    for index in range(count):
        t = (index + 0.5) / count
        bx = x + w * t + rng.uniform(-0.006, 0.006) * w
        by = wire_y + sag * math.sin(t * math.pi) ** 2 + radius * 1.4 + rng.uniform(-0.01, 0.01) * h
        sockets.append(_rect(bx - radius * 0.34, by - radius * 1.3,
                             radius * 0.68, radius * 0.7))
        cores.append(_circle(bx, by, radius, 12))
        glows.append(_circle(bx, by, radius * (1.7 + opts.glow * 0.7), 14))
    return [
        _compound(slide, "bulbs", "Wire", wire, _dark(theme),
                  0.78 * opts.opacity, box),
        _compound(slide, "bulbs", "Bulb Glow", glows, accent,
                  0.26 * opts.opacity, box,
                  glow=opts.glow, glow_color=accent),
        _compound(slide, "bulbs", "Bulb Cores", cores, _light(theme),
                  0.96 * opts.opacity, box),
        _compound(slide, "bulbs", "Sockets", sockets, alt,
                  0.86 * opts.opacity, box),
    ]


_SPRITES = {
    "star": [
        "....22....", "....22....", "1113311111", ".11333311.",
        "..113311..", "...3333...", "..33..33..", ".33....33.",
    ],
    "heart": [
        "..33..33..", ".33333333.", "3311111133", "3312221233",
        ".31111113.", "..111111..", "...1111...", "....11....",
    ],
    "ghost": [
        "...1111...", "..111111..", ".11122111.", "1111221111",
        "1111111111", "1111111111", "1111111111", "11..11..11",
    ],
    "coin": [
        "...1111...", ".11333311.", "1133333311", "1333233331",
        "1333233331", "1133333311", ".11333311.", "...1111...",
    ],
    "ship": [
        "....11....", "...1111...", "...1221...", "1111221111",
        "1111111111", ".11111111.", "..11..11..", "..........",
    ],
    "flower": [
        "..1.11.1..", ".11111111.", "11.1221.11", ".1122211..",
        "11.1221.11", ".11111111.", "..1.11.1..", "....11....",
    ],
}


def _scene_sprite(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("sprite", seed, opts.variant)
    pattern = _SPRITES.get(opts.sprite)
    if pattern is None:
        pattern = []
        for row in range(8):
            pattern.append("".join("123"[rng.randrange(3)] if rng.random() < 0.40
                                   else "." for _ in range(10)))
    size = min(w / 12, h / 10) * (0.86 + 0.24 * opts.intensity)
    rows, cols = len(pattern), max(len(row) for row in pattern)
    total_w, total_h = cols * size, rows * size
    origin_x = x + (w - total_w) / 2 + rng.uniform(-0.025, 0.025) * w
    origin_y = y + (h - total_h) / 2 + rng.uniform(-0.02, 0.02) * h
    if opts.variant == "jump":
        origin_y -= h * 0.08
    body, accents, details = [], [], []
    for row_index, row in enumerate(pattern):
        shift = size * 0.35 if opts.variant == "walk" and row_index % 2 else 0
        for col_index, char in enumerate(row):
            if char == ".":
                continue
            rect = _rect(origin_x + col_index * size + shift,
                         origin_y + row_index * size, size * 0.92, size * 0.92)
            {"1": body, "2": accents, "3": details}.get(char, body).append(rect)
    shadow = [
        _circle(x + w * 0.5, origin_y + total_h + size * 0.35,
                total_w * 0.34, 18),
        _rect(x + w * 0.28, origin_y + total_h + size * 0.2,
              w * 0.44, size * 0.18),
    ]
    palette = _palette(theme)
    return [
        _compound(slide, "sprite", "Sprite Body", body, palette[0],
                  0.96 * opts.opacity, box,
                  glow=opts.glow, glow_color=palette[0]),
        _compound(slide, "sprite", "Sprite Accent", accents,
                  palette[1] if len(palette) > 1 else palette[0],
                  0.96 * opts.opacity, box),
        _compound(slide, "sprite", "Sprite Details", details,
                  _light(theme), 0.94 * opts.opacity, box),
        _compound(slide, "sprite", "Sprite Shadow", shadow, _dark(theme),
                  0.34 * opts.opacity, box),
    ]


def _scene_bricks(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("bricks", seed, opts.variant)
    rows = _count(density, opts, 5, 8, 12)
    brick_h = h / rows
    brick_w = w / 6
    groups = [[], [], []]
    mortar = []
    for row in range(rows):
        by = y + row * brick_h
        shift = brick_w * 0.5 if row % 2 else 0
        shift += (opts.depth - 0.5) * brick_w * 0.25 * row
        for col in range(-1, 7):
            bx = x + col * brick_w + shift
            if opts.variant == "herringbone" and (row + col) % 2:
                rect = _rect(bx, by, brick_w * 0.46, brick_h * 0.92)
            else:
                rect = _rect(bx, by, brick_w * 0.94, brick_h * 0.82)
            groups[rng.randrange(3)].append(rect)
        if row:
            mortar.append(_rect(x, by - brick_h * 0.09, w, brick_h * 0.10))
    palette = _palette(theme)
    colors = [palette[0], palette[1] if len(palette) > 1 else palette[0],
              v._blend(palette[0], _light(theme), 0.35)]
    return [
        _compound(slide, "bricks", f"Bricks {index + 1}", polys, color,
                  (0.88 - index * 0.10) * opts.opacity, box)
        for index, (polys, color) in enumerate(zip(groups, colors))
    ] + [
        _compound(slide, "bricks", "Mortar", mortar, _light(theme),
                  0.52 * opts.opacity, box,
                  glow=opts.glow, glow_color=_light(theme)),
    ]


def _scene_light_shafts(slide, box, theme, style, density, opts, seed):
    x, y, w, h = box
    rng = _seed("light_shafts", seed, opts.variant)
    light, accent, alt = _light(theme), _color(theme, "accent"), _color(theme, "accent2")
    if opts.variant in {"window", "spotlight"}:
        sx, sy = x + w * 0.04, y + h * 0.45
        source = _solid(slide, "light_shafts", "Source", sx - h * 0.05,
                        sy - h * 0.22, h * 0.10, h * 0.44, light, box,
                        shape_type=MSO_SHAPE.OVAL, opacity=0.88 * opts.opacity,
                        glow=opts.glow, glow_color=light)
        beams_a, beams_b = [], []
        for index in range(_count(density, opts, 4, 7, 11)):
            spread = h * (0.04 + 0.05 * rng.random()) * (0.6 + 0.8 * opts.intensity)
            target = y + h * rng.uniform(0.08, 0.92)
            beam = [(sx, sy - spread), (sx, sy + spread),
                    (x + w, target + spread * (1.4 + opts.depth)),
                    (x + w, target - spread * (1.4 + opts.depth))]
            (beams_a if index % 2 else beams_b).append(beam)
    else:
        sx, sy = x + w * 0.52, y + h * 0.02
        source = _solid(slide, "light_shafts", "Source", sx - w * 0.10,
                        sy - h * 0.03, w * 0.20, h * 0.06, light, box,
                        shape_type=MSO_SHAPE.OVAL, opacity=0.88 * opts.opacity,
                        glow=opts.glow, glow_color=light)
        beams_a, beams_b = [], []
        for index in range(_count(density, opts, 4, 7, 11)):
            spread = w * (0.025 + 0.03 * rng.random()) * (0.6 + 0.8 * opts.intensity)
            target = x + w * rng.uniform(0.08, 0.92)
            beam = [(sx - spread, sy), (sx + spread, sy),
                    (target + spread * (1.4 + opts.depth), y + h),
                    (target - spread * (1.4 + opts.depth), y + h)]
            (beams_a if index % 2 else beams_b).append(beam)
    motes = []
    for _ in range(_count(density, opts, 12, 22, 38)):
        motes.append(_circle(x + rng.random() * w, y + rng.random() * h,
                             min(w, h) * 0.005, 8))
    return [
        source,
        _compound(slide, "light_shafts", "Warm Beams", beams_a, accent,
                  0.32 * opts.opacity, box),
        _compound(slide, "light_shafts", "Cool Beams", beams_b, alt,
                  0.26 * opts.opacity, box),
        _compound(slide, "light_shafts", "Dust Motes", motes, light,
                  0.72 * opts.opacity, box,
                  glow=opts.glow, glow_color=light),
    ]


_RENDERERS = {
    "starfield": _scene_starfield,
    "rocket": _scene_rocket,
    "marquee": _scene_marquee,
    "pixel_world": _scene_pixel_world,
    "underwater": _scene_underwater,
    "confetti": _scene_confetti,
    "speedlines": _scene_speedlines,
    "fireworks": _scene_fireworks,
    "sunburst": _scene_sunburst,
    "grid": _scene_grid,
    "risograph": _scene_risograph,
    "glitch": _scene_glitch,
    "smoke": _scene_smoke,
    "bubbles": _scene_bubbles,
    "coral": _scene_coral,
    "curtains": _scene_curtains,
    "bulbs": _scene_bulbs,
    "sprite": _scene_sprite,
    "bricks": _scene_bricks,
    "light_shafts": _scene_light_shafts,
}

_SCENE_ALIASES = {
    "theater_marquee": "marquee",
    "pixel_boss": "pixel_world",
    "underwater_world": "underwater",
    "rocket_liftoff": "rocket",
}

def render_scene(slide, theme, style, name, options=None, seed="", *,
                 region=None, density=None, foreground=True) -> list:
    """Draw a named native scene on *slide* and return its shapes.

    ``region`` is an optional ``(x, y, w, h)`` tuple in inches; it is clipped
    to the slide.  ``seed`` makes placement deterministic.  Set
    ``foreground=False`` to place the scene behind existing slide shapes.
    ``options`` and ``seed`` may also be passed positionally for compiler use.
    """
    key = str(name or "").strip().lower().replace(" ", "_").replace("-", "_")
    key = _SCENE_ALIASES.get(key, key)
    if key not in SCENE_LIBRARY:
        raise SceneError(f"Unknown scene {name!r}. Valid scenes: {sorted(SCENE_LIBRARY)}.")
    meta = SCENE_LIBRARY[key]
    raw_options = {} if options is None else dict(options)
    requested_density = density if density is not None else raw_options.get("density")
    resolved_density = _density(requested_density or "medium", "medium")
    opts = _parse_options(key, options)
    box = _resolve_region(slide, region)
    theme_obj = _resolve_theme(theme)
    style_obj = get_style(style)
    shapes = [shape for shape in _RENDERERS[key](
        slide, box, theme_obj, style_obj, resolved_density, opts, _canonical_seed(seed)
    ) if shape is not None]
    budget = meta["shape_budget"]
    if len(shapes) > budget:  # defensive; renderers are designed to fit exactly
        for extra in shapes[budget:]:
            element = extra._element
            if element.getparent() is not None:
                element.getparent().remove(element)
        shapes = shapes[:budget]
    _set_layer(slide, shapes, bool(foreground))
    return shapes


__all__ = ["SceneError", "SCENE_LIBRARY", "scene_catalog", "render_scene"]
