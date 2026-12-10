"""Bounded Visual IR and scene-graph schema for Deckwright.

The IR is deliberately small and flat: a scene is a list of at most 48
editable intents (``environment``, ``text``, ``chart``, ...), never raw slide
coordinates.  A concept names a reusable composition; a program supplies the
nodes directly.  Every public entry point returns a fresh, JSON-safe dict and
never mutates caller data.

Concept validation is imported lazily from :mod:`deckwright.concepts` so the
concept library and this schema can import each other without a cycle.
"""

from __future__ import annotations

import importlib
import inspect
import math
import re
from dataclasses import dataclass
from typing import Any

VERSION = 1

VISUAL_OPS_ORDER = (
    "environment", "illustration", "text", "annotation",
    "shape", "connector", "chart", "picture",
)
VISUAL_OPS = frozenset(VISUAL_OPS_ORDER)

TEXT_ROLES_ORDER = (
    "eyebrow", "headline", "subhead", "body", "proof",
    "annotation", "label", "cta", "detail",
)
TEXT_ROLES = frozenset(TEXT_ROLES_ORDER)

SCENE_LIBRARY_NAMES = frozenset({
    "starfield", "rocket", "marquee", "pixel_world", "underwater",
    "confetti", "speedlines", "fireworks", "sunburst", "grid",
    "risograph", "glitch", "smoke", "bubbles", "coral", "curtains",
    "bulbs", "sprite", "bricks", "light_shafts",
})

ANCHORS_ORDER = (
    "left", "right", "center", "top", "bottom", "full", "full_bleed",
)
ANCHORS = frozenset(ANCHORS_ORDER)
DENSITIES_ORDER = ("low", "medium", "high")
DENSITIES = frozenset(DENSITIES_ORDER)

PALETTE_TOKENS_ORDER = (
    "bg", "bg_alt", "ink", "ink_soft", "accent", "accent2",
    "tint", "tint2", "ok", "warn",
)
PALETTE_TOKENS = frozenset(PALETTE_TOKENS_ORDER)
_MIN_PALETTE_COLORS = 2
_MAX_PALETTE_COLORS = 6

SCENE_STACK_KEYS = frozenset({
    "scene", "variant", "density", "opacity", "palette", "seed",
    "foreground",
})
_MIN_SCENE_STACK = 1
_MAX_SCENE_STACK = 4

GRADIENT_KINDS_ORDER = ("linear", "radial")
GRADIENT_KINDS = frozenset(GRADIENT_KINDS_ORDER)
PATTERN_KINDS_ORDER = ("halftone", "grid", "stripes")
PATTERN_KINDS = frozenset(PATTERN_KINDS_ORDER)
ROUTE_ORDER = ("straight", "elbow", "curve")
ROUTES = frozenset(ROUTE_ORDER)
CLIPS_ORDER = ("none", "rect", "rounded", "pill", "circle", "oval",
               "triangle", "hexagon", "diamond", "arch")
CLIPS = frozenset(CLIPS_ORDER)

_MAX_NODES = 48
_MAX_SEED_LENGTH = 64
_MAX_SEED_INT = 10 ** 12
_MAX_ID_LENGTH = 64
_MAX_NAME_LENGTH = 64
_MAX_CONTENT_LENGTH = 2_000
_MAX_OPTION_STRING = 500
_MAX_PROPS = 24
_MAX_OPTIONS = 32
_MAX_CATEGORIES = 64
_MAX_SERIES = 16
_MAX_SERIES_VALUES = 256
_MAX_MATRIX_SIDE = 64
_MAX_CONTAINER = 64
_MAX_JSON_VALUES = 2_048
_MAX_DEPTH = 6
_MAX_INT = 10 ** 12

_MAX_RUNS = 64
_MAX_GRADIENT_COLORS = 4
_RUN_KEYS = frozenset({
    "text", "color", "bold", "italic", "size", "font", "break",
})
_GRADIENT_KEYS = frozenset({"kind", "colors", "angle", "opacity"})
_SHADOW_KEYS = frozenset({"color", "opacity", "blur", "distance", "angle"})
_PATTERN_KEYS = frozenset({"kind", "density", "color"})
_TRANSFORM_KEYS = frozenset({"rotation", "flip_h", "flip_v", "clip"})
_SHADOW_RANGES = {"blur": (0, 24), "distance": (0, 20), "angle": (0, 360)}

_ID_RE = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_.:-]*\Z")
_SPEC_KEYS = frozenset({"version", "seed", "concept", "roles", "options", "nodes"})
_NODE_KEYS = frozenset({"id", "op", "props"})

_HINT_KEYS = frozenset({
    "anchor", "scale", "density", "intensity", "priority",
    "variant", "target", "content",
})
_META_KEYS = frozenset({
    "label", "role", "note", "layer", "opacity", "color", "style", "seed",
})
_OP_PROP_KEYS = {
    "environment": _HINT_KEYS | _META_KEYS | {
        "scene", "scene_stack", "palette", "motion", "grain",
    },
    "illustration": _HINT_KEYS | _META_KEYS | {
        "scene", "palette", "detail", "motif", "transform", "clip",
    },
    "text": _HINT_KEYS | _META_KEYS | {
        "level", "align", "size", "weight", "font", "wrap", "runs",
    },
    "annotation": _HINT_KEYS | _META_KEYS | {
        "pointer", "side", "marker",
    },
    "shape": _HINT_KEYS | _META_KEYS | {
        "fill", "line", "radius", "rotation", "gradient", "shadow", "pattern",
    },
    "connector": _HINT_KEYS | _META_KEYS | {
        "source", "line", "line_width", "arrow", "route",
    },
    "chart": _HINT_KEYS | _META_KEYS | {
        "chart_type", "categories", "series", "title",
        "legend", "value_suffix", "colors",
    },
    "picture": _HINT_KEYS | _META_KEYS | {
        "image", "fit", "crop", "credit", "alt",
    },
}
_SERIES_KEYS = frozenset({
    "name", "label", "color", "values", "points",
    "matrix", "row_labels", "col_labels", "unit",
})
_IMAGE_KEYS = frozenset({
    "query", "source", "path", "url", "folder", "pick",
    "alt", "caption", "fallback",
})
_ENUM_KEYS = {
    "anchor": ANCHORS,
    "density": DENSITIES,
    "role": TEXT_ROLES,
    "scene": SCENE_LIBRARY_NAMES,
    "align": frozenset({"left", "center", "right"}),
    "fit": frozenset({"cover", "contain", "stretch"}),
    "side": frozenset({"left", "right", "top", "bottom"}),
    "fallback": frozenset({"placeholder", "none"}),
    "clip": CLIPS,
    "route": ROUTES,
}
_NUMBER_RANGES = {
    "scale": (0.25, 3.0),
    "intensity": (0.0, 1.0),
    "opacity": (0.0, 1.0),
    "priority": (0.0, 10.0),
}
_FALLBACK_CHART_TYPES = (
    "column", "bar", "stacked_column", "stacked_bar", "line", "area",
    "area_stacked", "pie", "doughnut", "scatter", "scatter_markers",
    "bubble", "radar", "radar_filled", "slope", "pyramid", "waterfall",
    "heatmap", "funnel", "treemap", "gantt", "waffle",
)


class VisualError(ValueError):
    """An actionable Visual IR error; ``validation_path`` locates the field."""


def _fail(path: str, message: str) -> None:
    error = VisualError(f"{path}: {message}" if path else message)
    error.validation_path = path
    raise error


def _sorted_keys(keys) -> list:
    """Sort arbitrary mapping keys without relying on cross-type comparison."""
    return sorted(keys, key=lambda key: (type(key).__name__, repr(key)))


def _choices(values, order=None) -> str:
    items = tuple(order) if order else tuple(sorted(values))
    return ", ".join(str(item) for item in items)


def _is_number(value: Any, path: str = "value") -> bool:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    try:
        return math.isfinite(value)
    except OverflowError:
        _fail(path, "number is too large to be finite.")


def _bounded_str(value: Any, path: str, *, limit: int = _MAX_NAME_LENGTH,
                 allow_empty: bool = False, strip: bool = True) -> str:
    if not isinstance(value, str):
        _fail(path, f"expected a string; got {type(value).__name__}.")
    text = value.strip() if strip else value
    if not text and not allow_empty:
        _fail(path, "cannot be empty.")
    if len(text) > limit:
        _fail(path, f"string exceeds the {limit}-character limit (got {len(text)}).")
    return text


def _enum(value: Any, allowed, path: str, *, order=None) -> str:
    if not isinstance(value, str):
        _fail(path, f"expected one of: {_choices(allowed, order)}.")
    result = value.strip().lower()
    if result not in allowed:
        _fail(path, f"unknown {path.rsplit('.', 1)[-1]!r} {value!r}. "
                    f"Valid: {_choices(allowed, order)}.")
    return result


def _number(value: Any, path: str, low: float, high: float):
    if not _is_number(value, path):
        _fail(path, f"must be a finite number between {low:g} and {high:g}; got {value!r}.")
    if not low <= value <= high:
        _fail(path, f"must be between {low:g} and {high:g}; got {value!r}.")
    return value


def _integer(value: Any, path: str, low: int, high: int) -> int:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        _fail(path, f"must be a whole number between {low} and {high}; got {value!r}.")
    try:
        finite = math.isfinite(value)
    except OverflowError:
        finite = False
        _fail(path, f"must be a whole number between {low} and {high}; "
                    "integer is too large to be finite.")
    if not finite or int(value) != value or not low <= value <= high:
        _fail(path, f"must be a whole number between {low} and {high}; got {value!r}.")
    return int(value)


def _sequence(value: Any, path: str, *, minimum: int, maximum: int) -> list:
    if not isinstance(value, (list, tuple)):
        _fail(path, f"must be a list with {minimum}-{maximum} items.")
    if not minimum <= len(value) <= maximum:
        _fail(path, f"must contain {minimum}-{maximum} items; got {len(value)}.")
    return list(value)


def _json_clone(value: Any, path: str, *, depth: int = 0,
                budget: list[int] | None = None, active: frozenset[int] = frozenset(),
                string_limit: int = _MAX_OPTION_STRING) -> Any:
    """Copy a bounded JSON-safe value; reject cycles and unsafe objects."""
    budget = [0] if budget is None else budget
    budget[0] += 1
    if budget[0] > _MAX_JSON_VALUES:
        _fail(path, f"value graph exceeds the {_MAX_JSON_VALUES}-item limit.")
    if depth > _MAX_DEPTH:
        _fail(path, f"nesting exceeds the {_MAX_DEPTH}-level limit.")

    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, int):
        if abs(value) > _MAX_INT:
            _fail(path, f"integer exceeds the {_MAX_INT} magnitude limit.")
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            _fail(path, "numbers must be finite (no NaN or infinity).")
        return value
    if isinstance(value, str):
        return _bounded_str(value, path, limit=string_limit, allow_empty=True)

    if not isinstance(value, (dict, list, tuple)):
        _fail(path, f"unsupported value type {type(value).__name__}; "
                    "only JSON scalars, lists and objects are allowed.")

    marker = id(value)
    if marker in active:
        _fail(path, "cyclic value graph is not allowed.")
    active = active | {marker}
    if len(value) > _MAX_CONTAINER:
        _fail(path, f"container exceeds the {_MAX_CONTAINER}-item limit.")

    if isinstance(value, dict):
        for key in value:
            if not isinstance(key, str):
                _fail(path, f"object keys must be strings; got {key!r}.")
            _bounded_str(key, path, limit=_MAX_NAME_LENGTH)
        return {
            key: _json_clone(value[key], f"{path}.{key}", depth=depth + 1,
                             budget=budget, active=active, string_limit=string_limit)
            for key in sorted(value)
        }
    return [
        _json_clone(item, f"{path}[{index}]", depth=depth + 1, budget=budget,
                    active=active, string_limit=string_limit)
        for index, item in enumerate(value)
    ]


@dataclass(frozen=True)
class Rect:
    """A finite, non-negative slide rectangle in abstract layout units."""

    x: float
    y: float
    w: float
    h: float

    def __post_init__(self) -> None:
        for name in ("x", "y", "w", "h"):
            value = getattr(self, name)
            if not _is_number(value, f"Rect.{name}"):
                _fail(f"Rect.{name}", f"must be a finite number; got {value!r}.")
        if self.w < 0 or self.h < 0:
            _fail("Rect", "width and height must be non-negative.")

    def as_tuple(self) -> tuple[float, float, float, float]:
        return (self.x, self.y, self.w, self.h)


@dataclass(frozen=True)
class LayoutPlan:
    """Resolved regions and their human-readable names (no raw geometry in IR)."""

    regions: dict[str, Rect]
    names: dict[str, str]
    metadata: dict


@dataclass(frozen=True)
class VisualNode:
    """One bounded visual intent."""

    id: str
    op: str
    props: dict

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "op": self.op,
            "props": _json_clone(self.props, f"nodes.{self.id}.props",
                                 string_limit=_MAX_CONTENT_LENGTH),
        }


def _normalize_seed(seed: Any, path: str = "seed") -> str:
    if seed is None:
        return "0"
    if isinstance(seed, bool):
        _fail(path, "must be a string or integer, not a boolean.")
    if isinstance(seed, int):
        if abs(seed) > _MAX_SEED_INT:
            _fail(path, f"integer seed must be within +/-{_MAX_SEED_INT}.")
        return str(seed)
    if isinstance(seed, str):
        text = " ".join(seed.split())
        if not text:
            _fail(path, "cannot be empty.")
        if len(text) > _MAX_SEED_LENGTH:
            _fail(path, f"exceeds the {_MAX_SEED_LENGTH}-character limit.")
        return text
    _fail(path, f"must be a string or integer; got {type(seed).__name__}.")


def _normalize_roles(roles: Any) -> dict:
    """Concept roles are open-ended but bounded; text *nodes* use TEXT_ROLES."""
    if roles is None:
        return {}
    if not isinstance(roles, dict):
        _fail("roles", "must be an object mapping concept role names to content.")
    if len(roles) > _MAX_OPTIONS:
        _fail("roles", f"must contain at most {_MAX_OPTIONS} keys; got {len(roles)}.")
    for key in roles:
        if not isinstance(key, str):
            _fail("roles", f"role names must be strings; got {key!r}.")
        _bounded_str(key, "roles", limit=_MAX_NAME_LENGTH)
    return {
        key: _json_clone(roles[key], f"roles.{key}", string_limit=_MAX_CONTENT_LENGTH)
        for key in sorted(roles)
    }


def _normalize_options(options: Any) -> dict:
    if options is None:
        return {}
    if not isinstance(options, dict):
        _fail("options", "must be an object of bounded concept options.")
    if len(options) > _MAX_OPTIONS:
        _fail("options", f"must contain at most {_MAX_OPTIONS} keys; got {len(options)}.")
    return _json_clone(options, "options")


def _chart_types() -> tuple[str, ...]:
    try:
        from .charts import CHART_TYPES
    except Exception:  # pragma: no cover - fallback keeps the schema import-light
        return _FALLBACK_CHART_TYPES
    return tuple(CHART_TYPES)


def _categories(value: Any, path: str) -> list:
    result = _sequence(value, path, minimum=0, maximum=_MAX_CATEGORIES)
    out = []
    for index, label in enumerate(result):
        item_path = f"{path}[{index}]"
        if isinstance(label, str):
            out.append(_bounded_str(label, item_path, limit=_MAX_NAME_LENGTH, allow_empty=True))
        elif _is_number(label, item_path):
            out.append(label)
        else:
            _fail(item_path, "category labels must be strings or finite numbers.")
    return out


def _numbers(value: Any, path: str, *, minimum: int = 1, maximum: int = _MAX_SERIES_VALUES) -> list:
    result = _sequence(value, path, minimum=minimum, maximum=maximum)
    out = []
    for index, item in enumerate(result):
        item_path = f"{path}[{index}]"
        if not _is_number(item, item_path):
            _fail(item_path, "series values must be finite numbers.")
        out.append(item)
    return out


def _series(value: Any, path: str) -> list:
    rows = _sequence(value, path, minimum=1, maximum=_MAX_SERIES)
    out = []
    for index, row in enumerate(rows):
        row_path = f"{path}[{index}]"
        if not isinstance(row, dict):
            _fail(row_path, "series rows must be objects.")
        unknown = set(row) - _SERIES_KEYS
        if unknown:
            _fail(row_path, f"unknown series key(s) {_sorted_keys(unknown)}. "
                            f"Valid: {_choices(_SERIES_KEYS)}.")
        result = {}
        for key in sorted(row):
            key_path = f"{row_path}.{key}"
            item = row[key]
            if key in ("name", "label", "color"):
                result[key] = _bounded_str(item, key_path, limit=_MAX_NAME_LENGTH, allow_empty=True)
            elif key == "values":
                result[key] = _numbers(item, key_path)
            elif key == "unit":
                result[key] = _number(item, key_path, 0, _MAX_INT)
            elif key in ("row_labels", "col_labels"):
                labels = _sequence(item, key_path, minimum=0, maximum=_MAX_MATRIX_SIDE)
                result[key] = [
                    _bounded_str(label, f"{key_path}[{i}]", limit=_MAX_NAME_LENGTH, allow_empty=True)
                    if isinstance(label, str) else _number(label, f"{key_path}[{i}]", -_MAX_INT, _MAX_INT)
                    for i, label in enumerate(labels)
                ]
            elif key == "points":
                points = _sequence(item, key_path, minimum=1, maximum=_MAX_SERIES_VALUES)
                result[key] = [
                    _numbers(point, f"{key_path}[{i}]", minimum=2, maximum=3)
                    for i, point in enumerate(points)
                ]
            elif key == "matrix":
                matrix = _sequence(item, key_path, minimum=1, maximum=_MAX_MATRIX_SIDE)
                width = None
                for i, row_values in enumerate(matrix):
                    cells = _numbers(row_values, f"{key_path}[{i}]",
                                     minimum=1, maximum=_MAX_MATRIX_SIDE)
                    if width is None:
                        width = len(cells)
                    elif len(cells) != width:
                        _fail(f"{key_path}[{i}]", f"matrix rows must all have {width} cells.")
                    result.setdefault(key, []).append(cells)
        out.append(result)
    return out


def _image(value: Any, path: str):
    if isinstance(value, str):
        return _bounded_str(value, path, limit=_MAX_OPTION_STRING)
    if not isinstance(value, dict):
        _fail(path, f"image must be a bounded string or object with keys {_choices(_IMAGE_KEYS)}.")
    unknown = set(value) - _IMAGE_KEYS
    if unknown:
        _fail(path, f"unknown image key(s) {_sorted_keys(unknown)}. Valid: {_choices(_IMAGE_KEYS)}.")
    result = {}
    for key in sorted(value):
        item = value[key]
        key_path = f"{path}.{key}"
        if key == "source":
            result[key] = _enum(item, frozenset({"wikimedia", "pexels", "local", "unsplash"}), key_path)
        elif key == "fallback":
            result[key] = _enum(item, frozenset({"placeholder", "none"}), key_path)
        elif key == "pick":
            if isinstance(item, str):
                result[key] = _bounded_str(item, key_path, limit=_MAX_NAME_LENGTH)
            else:
                result[key] = _integer(item, key_path, 0, _MAX_INT)
        else:
            result[key] = _bounded_str(item, key_path, limit=_MAX_OPTION_STRING, allow_empty=True)
    return result


def _object_fields(value: Any, allowed: frozenset[str], path: str,
                   label: str) -> dict:
    """Validate one small closed object nested inside a single prop."""
    if not isinstance(value, dict):
        _fail(path, f"{label} must be an object with keys {_choices(allowed)}.")
    unknown = set(value) - allowed
    if unknown:
        _fail(path, f"unknown {label} key(s) {_sorted_keys(unknown)}. "
                    f"Valid: {_choices(allowed)}.")
    return value


def _color(value: Any, path: str) -> str:
    return _bounded_str(value, path, limit=_MAX_NAME_LENGTH)


def _palette(value: Any, path: str) -> dict | list:
    """A closed theme-token mapping or a bounded 2-6 color list."""
    if isinstance(value, dict):
        unknown = set(value) - PALETTE_TOKENS
        if unknown:
            _fail(path, f"unknown palette token(s) {_sorted_keys(unknown)}. "
                        f"Valid: {_choices(PALETTE_TOKENS_ORDER, PALETTE_TOKENS_ORDER)}.")
        return {
            key: _color(value[key], f"{path}.{key}") for key in sorted(value)
        }
    colors = _sequence(value, path, minimum=_MIN_PALETTE_COLORS,
                       maximum=_MAX_PALETTE_COLORS)
    return [_color(color, f"{path}[{index}]")
            for index, color in enumerate(colors)]


def _scene_stack(value: Any, path: str) -> list:
    """A flat, bounded stack of full-bleed scene layers; never a node graph."""
    layers = _sequence(value, path, minimum=_MIN_SCENE_STACK,
                       maximum=_MAX_SCENE_STACK)
    result = []
    for index, layer in enumerate(layers):
        layer_path = f"{path}[{index}]"
        if not isinstance(layer, dict):
            _fail(layer_path, "scene layers must be objects.")
        unknown = set(layer) - SCENE_STACK_KEYS
        if unknown:
            _fail(layer_path, f"unknown scene layer key(s) {_sorted_keys(unknown)}. "
                              f"Valid: {_choices(SCENE_STACK_KEYS)}.")
        if layer.get("scene") is None:
            _fail(f"{layer_path}.scene", "scene layers require a 'scene'.")
        item: dict[str, Any] = {}
        for key in sorted(layer):
            raw = layer[key]
            if raw is None:  # absent optional layer hint
                continue
            key_path = f"{layer_path}.{key}"
            if key == "scene":
                item[key] = _enum(raw, SCENE_LIBRARY_NAMES, key_path,
                                  order=tuple(sorted(SCENE_LIBRARY_NAMES)))
            elif key == "variant":
                item[key] = _bounded_str(raw, key_path, limit=_MAX_NAME_LENGTH)
            elif key == "density":
                item[key] = _enum(raw, DENSITIES, key_path, order=DENSITIES_ORDER)
            elif key == "opacity":
                low, high = _NUMBER_RANGES["opacity"]
                item[key] = _number(raw, key_path, low, high)
            elif key == "palette":
                item[key] = _palette(raw, key_path)
            elif key == "seed":
                item[key] = _normalize_seed(raw, key_path)
            elif key == "foreground":
                if type(raw) is not bool:
                    _fail(key_path, "must be true or false.")
                item[key] = raw
        result.append(item)
    return result

def _runs(value: Any, path: str) -> list:
    """Rich text spans: bounded text, colors, fonts, sizes and strict flags."""
    runs = _sequence(value, path, minimum=1, maximum=_MAX_RUNS)
    result = []
    for index, run in enumerate(runs):
        run_path = f"{path}[{index}]"
        if not isinstance(run, dict):
            _fail(run_path, "text runs must be objects.")
        unknown = set(run) - _RUN_KEYS
        if unknown:
            _fail(run_path, f"unknown run key(s) {_sorted_keys(unknown)}. "
                            f"Valid: {_choices(_RUN_KEYS)}.")
        styled: dict[str, Any] = {}
        for key in sorted(run):
            item = run[key]
            if item is None:  # absent optional span hint
                continue
            item_path = f"{run_path}.{key}"
            if key == "text":
                styled[key] = _bounded_str(item, item_path,
                                           limit=_MAX_CONTENT_LENGTH,
                                           allow_empty=True, strip=False)
            elif key in ("color", "font"):
                styled[key] = _color(item, item_path)
            elif key in ("bold", "italic", "break"):
                if type(item) is not bool:
                    _fail(item_path, "must be true or false.")
                styled[key] = item
            elif key == "size":
                styled[key] = _number(item, item_path, 6, 144)
        result.append(styled)
    return result


def _gradient(value: Any, path: str) -> dict:
    """A native 2-4 stop linear or radial fill; no geometry or coordinates."""
    gradient = _object_fields(value, _GRADIENT_KEYS, path, "gradient")
    result: dict[str, Any] = {"kind": "linear"}
    for key in sorted(gradient):
        item = gradient[key]
        if item is None:
            continue
        item_path = f"{path}.{key}"
        if key == "kind":
            result[key] = _enum(item, GRADIENT_KINDS, item_path,
                                order=GRADIENT_KINDS_ORDER)
        elif key == "colors":
            colors = _sequence(item, item_path, minimum=2,
                               maximum=_MAX_GRADIENT_COLORS)
            result[key] = [_color(color, f"{item_path}[{index}]")
                           for index, color in enumerate(colors)]
        elif key == "angle":
            result[key] = _number(item, item_path, 0, 360)
        elif key == "opacity":
            low, high = _NUMBER_RANGES["opacity"]
            result[key] = _number(item, item_path, low, high)
    if "colors" not in result:
        _fail(path, "gradient requires 2-4 'colors'.")
    return result


def _shadow(value: Any, path: str) -> dict:
    """A bounded native drop-shadow hint."""
    shadow = _object_fields(value, _SHADOW_KEYS, path, "shadow")
    result: dict[str, Any] = {}
    for key in sorted(shadow):
        item = shadow[key]
        if item is None:
            continue
        item_path = f"{path}.{key}"
        if key == "color":
            result[key] = _color(item, item_path)
        elif key == "opacity":
            low, high = _NUMBER_RANGES["opacity"]
            result[key] = _number(item, item_path, low, high)
        else:
            low, high = _SHADOW_RANGES[key]
            result[key] = _number(item, item_path, low, high)
    return result


def _pattern(value: Any, path: str) -> dict:
    """A named, bounded native fill pattern (never a raster or a path)."""
    pattern = _object_fields(value, _PATTERN_KEYS, path, "pattern")
    result: dict[str, Any] = {"kind": "halftone"}
    for key in sorted(pattern):
        item = pattern[key]
        if item is None:
            continue
        item_path = f"{path}.{key}"
        if key == "kind":
            result[key] = _enum(item, PATTERN_KINDS, item_path,
                                order=PATTERN_KINDS_ORDER)
        elif key == "density":
            result[key] = _number(item, item_path, 0, 1)
        elif key == "color":
            result[key] = _color(item, item_path)
    return result


def _transform(value: Any, path: str) -> dict:
    """Rotation, flips and a named clip; all abstract, never coordinates."""
    transform = _object_fields(value, _TRANSFORM_KEYS, path, "transform")
    result: dict[str, Any] = {}
    for key in sorted(transform):
        item = transform[key]
        if item is None:
            continue
        item_path = f"{path}.{key}"
        if key == "rotation":
            result[key] = _number(item, item_path, -360, 360)
        elif key in ("flip_h", "flip_v"):
            if type(item) is not bool:
                _fail(item_path, "must be true or false.")
            result[key] = item
        elif key == "clip":
            result[key] = _enum(item, CLIPS, item_path, order=CLIPS_ORDER)
    return result


def _validate_props(op: str, raw: Any, path: str) -> dict:
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        _fail(path, "props must be an object of bounded layout hints.")
    allowed = _OP_PROP_KEYS[op]
    unknown = set(raw) - allowed
    if unknown:
        _fail(path, f"unknown prop(s) {_sorted_keys(unknown)} for op {op!r}. "
                    f"Valid: {_choices(allowed)}.")
    if len(raw) > _MAX_PROPS:
        _fail(path, f"at most {_MAX_PROPS} props are allowed; got {len(raw)}.")

    result: dict[str, Any] = {}
    for key in sorted(raw):
        value = raw[key]
        if value is None:  # absent optional hint
            continue
        key_path = f"{path}.{key}"
        if key in _ENUM_KEYS:
            order = None
            if key == "anchor":
                order = ANCHORS_ORDER
            elif key == "density":
                order = DENSITIES_ORDER
            elif key == "role":
                order = TEXT_ROLES_ORDER
            elif key == "scene":
                order = tuple(sorted(SCENE_LIBRARY_NAMES))
            elif key == "clip":
                order = CLIPS_ORDER
            elif key == "route":
                order = ROUTE_ORDER
            result[key] = _enum(value, _ENUM_KEYS[key], key_path, order=order)
        elif key in _NUMBER_RANGES:
            low, high = _NUMBER_RANGES[key]
            result[key] = _number(value, key_path, low, high)
        elif key in ("level", "line_width"):
            result[key] = _number(value, key_path, 0, 20)
        elif key == "size":
            result[key] = _number(value, key_path, 6, 144)
        elif key == "rotation":
            result[key] = _number(value, key_path, -360, 360)
        elif key == "runs":
            result[key] = _runs(value, key_path)
        elif key == "gradient":
            result[key] = _gradient(value, key_path)
        elif key == "shadow":
            result[key] = _shadow(value, key_path)
        elif key == "pattern":
            result[key] = _pattern(value, key_path)
        elif key == "transform":
            result[key] = _transform(value, key_path)
        elif key == "palette":
            result[key] = _palette(value, key_path)
        elif key == "scene_stack":
            result[key] = _scene_stack(value, key_path)
        elif key in ("legend", "wrap", "visible"):
            if type(value) is not bool:
                _fail(key_path, "must be true or false.")
            result[key] = value
        elif key == "content":
            result[key] = _bounded_str(value, key_path, limit=_MAX_CONTENT_LENGTH, allow_empty=True)
        elif key == "chart_type":
            types = _chart_types()
            result[key] = _enum(value, frozenset(types), key_path, order=types)
        elif key == "categories":
            result[key] = _categories(value, key_path)
        elif key == "series":
            result[key] = _series(value, key_path)
        elif key == "image":
            result[key] = _image(value, key_path)
        elif key in ("target", "source"):
            result[key] = _bounded_str(value, key_path, limit=_MAX_ID_LENGTH)
            if not _ID_RE.fullmatch(result[key]):
                _fail(key_path, f"must be a node ID matching {_ID_RE.pattern[:-2]}.")
        else:
            result[key] = _json_clone(value, key_path)
    return result


def _node_dict(node: Any, index: int) -> dict:
    if isinstance(node, VisualNode):
        return node.to_dict()
    if isinstance(node, dict):
        if "props" in node:
            extra = set(node) - _NODE_KEYS
            if extra:
                _fail(f"nodes[{index}]", f"unknown node key(s) {_sorted_keys(extra)}. "
                                          f"Valid: {_choices(_NODE_KEYS)}.")
            return dict(node)
        return {"id": node.get("id"), "op": node.get("op"),
                "props": {k: v for k, v in node.items() if k not in ("id", "op")}}
    _fail(f"nodes[{index}]", "nodes must be objects with 'op' and 'props'.")


def _normalize_nodes(raw_nodes: Any, *, minimum: int, path: str = "nodes") -> list[dict]:
    nodes = _sequence(raw_nodes, path, minimum=minimum, maximum=_MAX_NODES)
    dicts = [_node_dict(node, index) for index, node in enumerate(nodes)]

    reserved: set[str] = set()
    for index, node in enumerate(dicts):
        identifier = node.get("id")
        if isinstance(identifier, str):
            candidate = identifier.strip()
            if _ID_RE.fullmatch(candidate):
                reserved.add(candidate)

    result: list[dict] = []
    seen: set[str] = set()
    for index, node in enumerate(dicts):
        node_path = f"{path}[{index}]"
        op = _enum(node.get("op"), VISUAL_OPS, f"{node_path}.op", order=VISUAL_OPS_ORDER)
        identifier = node.get("id")
        if identifier is None:
            number = 1
            while f"n{number}" in reserved or f"n{number}" in seen:
                number += 1
            identifier = f"n{number}"
        else:
            identifier = _bounded_str(identifier, f"{node_path}.id", limit=_MAX_ID_LENGTH)
            if not _ID_RE.fullmatch(identifier):
                _fail(f"{node_path}.id", f"must match {_ID_RE.pattern[:-2]}.")
            if identifier in seen:
                _fail(f"{node_path}.id", f"duplicate node ID {identifier!r}.")
        seen.add(identifier)
        result.append({
            "id": identifier,
            "op": op,
            "props": _validate_props(op, node.get("props"), f"{node_path}.props"),
        })

    _reject_reference_cycles(result, path)
    return result


def _reject_reference_cycles(nodes: list[dict], path: str) -> None:
    """Target/source references between node IDs must form a DAG."""
    edges: dict[str, list[str]] = {node["id"]: [] for node in nodes}
    for node in nodes:
        for key in ("target", "source"):
            value = node["props"].get(key)
            if isinstance(value, str) and value in edges:
                edges[node["id"]].append(value)
    state: dict[str, int] = {}

    def visit(identifier: str) -> None:
        state[identifier] = 1
        for neighbor in edges[identifier]:
            if state.get(neighbor) == 1:
                _fail(path, f"node reference cycle through {neighbor!r}.")
            if state.get(neighbor) is None:
                visit(neighbor)
        state[identifier] = 2

    for identifier in edges:
        if state.get(identifier) is None:
            visit(identifier)


def _concept_call(validator, concept: str, roles: dict, options: dict, seed: str):
    """Call ``validate_concept`` with the arguments it actually declares."""
    try:
        signature = inspect.signature(validator)
    except (TypeError, ValueError):
        return validator(concept, roles=roles, options=options)
    params = signature.parameters
    accepts_kwargs = any(p.kind == inspect.Parameter.VAR_KEYWORD
                         for p in params.values())
    declared = (inspect.Parameter.POSITIONAL_OR_KEYWORD,
                inspect.Parameter.KEYWORD_ONLY)
    has_role_kw = "roles" in params and params["roles"].kind in declared
    has_option_kw = "options" in params and params["options"].kind in declared
    has_seed_kw = "seed" in params and params["seed"].kind in declared
    positional = [p for p in params.values() if p.kind in (
        inspect.Parameter.POSITIONAL_ONLY, inspect.Parameter.POSITIONAL_OR_KEYWORD)]

    if len(params) == 1 and next(iter(params)) in ("spec", "data", "payload"):
        return validator({"concept": concept, "roles": dict(roles),
                          "options": dict(options), "seed": seed})
    if accepts_kwargs:
        kwargs = {"roles": dict(roles), "options": dict(options)}
        if has_seed_kw:
            kwargs["seed"] = seed
        return validator(concept, **kwargs)
    if has_role_kw or has_option_kw or has_seed_kw:
        kwargs = {}
        if has_role_kw:
            kwargs["roles"] = dict(roles)
        if has_option_kw:
            kwargs["options"] = dict(options)
        if has_seed_kw:
            kwargs["seed"] = seed
        return validator(concept, **kwargs)
    if len(positional) >= 4:
        return validator(concept, dict(roles), dict(options), seed)
    if len(positional) >= 3:
        return validator(concept, dict(roles), dict(options))
    if len(positional) >= 2:
        return validator(concept, dict(roles))
    return validator(concept)


def _concept_result(concept: str, roles: dict, options: dict,
                    seed: str) -> tuple[list, dict, dict]:
    """Lazily delegate deep concept validation; return contributed nodes."""
    try:
        module = importlib.import_module("deckwright.concepts")
    except ModuleNotFoundError as exc:
        if exc.name in ("deckwright.concepts", "deckwright"):
            # The concept library is an optional, lazily loaded peer. Shape
            # validation still happens here; no concept nodes are contributed.
            return [], {}, {}
        _fail("concept", f"concept validation is unavailable: {exc}")
    except ImportError as exc:
        _fail("concept", f"concept validation is unavailable: {exc}")

    validator = getattr(module, "validate_concept", None)
    if not callable(validator):
        _fail("concept", "deckwright.concepts.validate_concept is missing or not callable.")
    try:
        result = _concept_call(validator, concept, roles, options, seed)
    except VisualError:
        raise
    except Exception as exc:
        _fail("concept", f"validate_concept({concept!r}) failed: {exc}")

    if result is None:
        return [], {}, {}
    if isinstance(result, (VisualNode, dict, list, tuple)):
        if isinstance(result, VisualNode):
            return [result], {}, {}
        if isinstance(result, (list, tuple)):
            return list(result), {}, {}
        if "nodes" in result:
            nodes = result["nodes"]
            if isinstance(nodes, (list, tuple)):
                nodes = list(nodes)
            elif nodes is None:
                nodes = []
            else:
                nodes = [nodes]
            extra_roles = _normalize_roles(result.get("roles"))
            extra_options = _normalize_options(result.get("options"))
            return nodes, extra_roles, extra_options
        if "op" in result:
            return [result], {}, {}
        return [], _normalize_roles(result.get("roles")), _normalize_options(result.get("options"))
    _fail("concept", f"validate_concept must return nodes, an object or None; got "
                     f"{type(result).__name__}.")


def normalize_visual_spec(*, concept: Any = None, roles: Any = None,
                          options: Any = None, program: Any = None,
                          seed: Any = None) -> dict:
    """Normalize a concept name or a bounded program into the canonical IR."""
    if concept is not None and program is not None:
        _fail("spec", "exactly one of 'concept' or 'program' is required; both were given.")
    if concept is None and program is None:
        _fail("spec", "exactly one of 'concept' or 'program' is required; neither was given.")

    canonical_seed = _normalize_seed(seed)
    input_roles = _normalize_roles(roles)
    input_options = _normalize_options(options)

    if concept is not None:
        concept_name = _bounded_str(concept, "concept", limit=_MAX_NAME_LENGTH)
        contributed, concept_roles, concept_options = _concept_result(
            concept_name, input_roles, input_options, canonical_seed)
        merged_roles = {**concept_roles, **input_roles}
        merged_options = {**concept_options, **input_options}
        nodes = _normalize_nodes(contributed, minimum=0)
    else:
        concept_name = None
        merged_roles, merged_options = input_roles, input_options
        nodes = _normalize_nodes(program, minimum=1)

    return validate_visual_spec({
        "version": VERSION,
        "seed": canonical_seed,
        "concept": concept_name,
        "roles": merged_roles,
        "options": merged_options,
        "nodes": nodes,
    })


def validate_visual_spec(spec: dict) -> dict:
    """Validate a canonical spec dict and return a fresh canonical copy."""
    if not isinstance(spec, dict):
        _fail("spec", f"must be a dict; got {type(spec).__name__}.")
    unknown = set(spec) - _SPEC_KEYS
    if unknown:
        _fail("spec", f"unknown key(s) {_sorted_keys(unknown)}. Valid: {_choices(_SPEC_KEYS)}.")

    version = spec.get("version", VERSION)
    if isinstance(version, bool) or version != VERSION:
        _fail("version", f"must be {VERSION}; got {version!r}.")

    concept = spec.get("concept")
    if concept is not None:
        concept = _bounded_str(concept, "concept", limit=_MAX_NAME_LENGTH)
    roles = _normalize_roles(spec.get("roles"))
    options = _normalize_options(spec.get("options"))
    raw_nodes = spec.get("nodes")
    nodes = _normalize_nodes([] if raw_nodes is None else raw_nodes, minimum=0)
    if concept is None and not nodes:
        _fail("spec", "a visual spec needs either a 'concept' or at least one program node.")

    return {
        "version": VERSION,
        "seed": _normalize_seed(spec.get("seed")),
        "concept": concept,
        "roles": roles,
        "options": options,
        "nodes": nodes,
    }


__all__ = [
    "VisualError", "Rect", "LayoutPlan", "VisualNode", "SCENE_LIBRARY_NAMES",
    "VISUAL_OPS", "TEXT_ROLES", "VERSION", "normalize_visual_spec",
    "validate_visual_spec", "GRADIENT_KINDS", "PATTERN_KINDS", "ROUTES",
    "CLIPS", "GRADIENT_KINDS_ORDER", "PATTERN_KINDS_ORDER", "ROUTE_ORDER",
    "CLIPS_ORDER", "ANCHORS", "ANCHORS_ORDER", "DENSITIES", "DENSITIES_ORDER",
    "PALETTE_TOKENS", "PALETTE_TOKENS_ORDER", "SCENE_STACK_KEYS",
]
