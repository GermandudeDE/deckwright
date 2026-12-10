"""Dynamic composition compiler for Deckwright's bounded Visual IR.

``compile_layout`` lowers a small, executable *semantic* layout grammar into a
flat program of existing Visual IR nodes (``environment``, ``illustration``,
``text``, ``annotation``, ``shape``, ``connector``, ``chart``, ``picture``).
Semantics live here; geometry never does.  Operators may only use symbolic
anchors, scales and priorities, so a compiled program remains editable and
within the compiler's node/text/annotation budgets.

Grammar (every entry is an operator object, or a list of them):

    {"op": "hierarchy", "roles": ["headline", "body"], "children": [...]}
    {"op": "split", "roles": ["before", "after"], "axis": "horizontal"}
    {"op": "grid", "items": ["...", "..."], "columns": 2}
    {"op": "sequence", "roles": [...], "route": "elbow"}
    {"op": "focus", "target": "headline", "strength": 0.8}
    {"op": "silence", "fill": "bg"}
    {"op": "compare", "roles": ["left", "right"]}
    {"op": "place", "target": "body", "anchor": "right", "scale": 1.1}
    {"op": "repeat", "target": "body", "count": 3}
    {"op": "annotate", "target": "chart_1", "content": "..."}
    {"op": "connect", "source": "a", "target": "b", "arrow": "end"}
    {"op": "chart", "data": {"categories": [...], "series": [...]}}
    {"op": "scene", "scene": "starfield", "density": "medium"}
    {"op": "frame", "target": "headline"}
    {"op": "ground", "fill": "tint"}
    {"op": "bleed", "scene": "sunburst", "scale": 1.4}
    {"op": "echo", "target": "headline", "count": 2}
    {"op": "shadow", "target": "headline", "blur": 6}
    {"op": "overprint", "target": "a", "mode": "halftone"}
    {"op": "reflow", "roles": ["body", "proof"]}

Shape-producing ops lower ``rotation`` or ``transform.rotation`` to the IR's
shape ``rotation``; illustration ops keep ``transform`` for rotation, flips and
named clips.  ``shadow`` accepts blur/distance/angle/opacity/color hints.
``scene_stack`` layers accept the IR palette token mapping or color list.

Layouts may also contain the eight primitive program operators directly.
References resolve to declared operator IDs or to semantic/text role names.
All failures are :class:`CompositionError` with a ``validation_path`` that
points at the offending layout field.  Nothing here touches a slide.
"""

from __future__ import annotations

import math
import random
import re
from dataclasses import dataclass, field
from typing import Any

__all__ = ["CompositionError", "compile_layout", "SEMANTIC_OPS", "PROGRAM_OPS"]

SEMANTIC_OPS_ORDER = (
    "hierarchy", "split", "grid", "sequence", "focus", "silence", "compare",
    "place", "repeat", "annotate", "connect", "chart", "scene", "frame",
    "ground", "bleed", "echo", "shadow", "overprint", "reflow",
)
SEMANTIC_OPS = frozenset(SEMANTIC_OPS_ORDER)
PROGRAM_OPS_ORDER = (
    "environment", "illustration", "text", "annotation",
    "shape", "connector", "chart", "picture",
)
PROGRAM_OPS = frozenset(PROGRAM_OPS_ORDER)

MAX_PROGRAM_OPS = 12
MAX_DEPTH = 6
MAX_TEXTS = 16
MAX_ANNOTATIONS = 10

_MAX_ID = 64
_MAX_NAME = 64
_MAX_STRING = 500
_MAX_CONTENT = 2_000
_MAX_INT = 10 ** 12
_MAX_CONTAINER = 64
_MAX_NESTING = 6

_ID_RE = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_.:-]*\Z")
_KEY_RE = re.compile(r"[a-z0-9_.:-]+")
_SAFE_RE = re.compile(r"[^A-Za-z0-9_.:-]+")
_MISSING = object()

_ANCHORS = frozenset({"left", "right", "center", "top", "bottom", "full",
                      "full_bleed"})
_DENSITIES = frozenset({"low", "medium", "high"})
_ROUTES = frozenset({"straight", "elbow", "curve"})
_CLIPS = frozenset({"none", "rect", "rounded", "pill", "circle", "oval",
                    "triangle", "hexagon", "diamond", "arch"})
_PATTERNS = frozenset({"halftone", "grid", "stripes"})
_TEXT_ROLES = frozenset({"eyebrow", "headline", "subhead", "body", "proof",
                         "annotation", "label", "cta", "detail"})
_FALLBACK_CHART_TYPES = frozenset({
    "column", "bar", "stacked_column", "stacked_bar", "line", "area",
    "area_stacked", "pie", "doughnut", "scatter", "scatter_markers", "bubble",
    "radar", "radar_filled", "slope", "pyramid", "waterfall", "heatmap",
    "funnel", "treemap", "gantt", "waffle",
})
_FALLBACK_SCENES = frozenset({
    "starfield", "rocket", "marquee", "pixel_world", "underwater", "confetti",
    "speedlines", "fireworks", "sunburst", "grid", "risograph", "glitch",
    "smoke", "bubbles", "coral", "curtains", "bulbs", "sprite", "bricks",
    "light_shafts",
})
_FALLBACK_ROLES = ("detail", "label", "body", "proof", "cta", "annotation")

# Symbolic hierarchy bands: each role owns a distinct anchor/scale band so the
# rendered text cannot collapse onto the same region.
_HIERARCHY_BANDS = {
    "eyebrow": ("top", 0.45, 7.0),
    "headline": ("center", 0.72, 9.0),
    "subhead": ("right", 0.52, 6.0),
    "body": ("bottom", 0.66, 5.0),
}
_HIERARCHY_SPARE_BANDS = (
    ("left", 0.62, 5.0), ("right", 0.48, 4.0),
    ("bottom", 0.48, 3.0), ("top", 0.38, 2.0),
    ("center", 0.38, 1.0),
)
# Prefer roles that are unlikely to already be declared by the caller. Every
# candidate is a valid Visual IR text role, so a duplicate cannot be dropped
# by the renderer's role de-duplication pass.
_SPARE_TEXT_ROLES = ("label", "cta", "annotation", "detail", "proof",
                     "eyebrow", "subhead", "body", "headline")
# Echoes fade toward the background through Visual IR's closed palette-token
# vocabulary.  The renderer consumes ``color``/``size``/``anchor`` on these
# roles even where text ``opacity`` is ignored, so the visible progression is
# carried by all four hints rather than by opacity alone.
_ECHO_FADE_TOKENS_ORDER = ("ink_soft", "tint", "bg_alt", "bg")
_ECHO_FADE_TOKENS = frozenset(_ECHO_FADE_TOKENS_ORDER)
# Roles whose emitted ``color`` is honored by the text renderer.
_ECHO_COLOR_ROLES = ("label", "cta", "annotation", "detail", "proof", "body")
_ECHO_ANCHORS = ("left", "top", "right", "bottom")
_ECHO_SIZES = (12.0, 11.0, 10.0, 9.0)

# Roles in a semantic layout are open-ended; emitted text nodes use the IR's
# closed text-role vocabulary.
ROLE_ALIASES = {
    "kicker": "eyebrow", "eyebrow": "eyebrow", "title": "headline",
    "headline": "headline", "hero": "headline", "claim": "headline",
    "subtitle": "subhead", "subhead": "subhead", "deck": "subhead",
    "text": "body", "body": "body", "transcript": "body", "quote": "body",
    "proof": "proof", "evidence": "proof", "after": "proof",
    "contrast": "proof", "annotation": "annotation", "callout": "annotation",
    "label": "label", "cta": "cta", "footnote": "detail", "caption": "detail",
    "detail": "detail", "before": "detail", "stops": "detail",
    "branch": "detail", "items": "detail", "data": "detail",
}

# Props shared by every IR node (hint + meta keys).  ``source`` is deliberately
# *not* common: Visual IR only allows it on connectors.  It is accepted on
# semantic operators so the compiler can translate or drop it before emission.
_COMMON_PROPS = frozenset({
    "anchor", "scale", "density", "intensity", "priority", "variant",
    "target", "content", "label", "role", "note", "layer",
    "opacity", "color", "style", "seed",
})
_HINT_PROPS = frozenset({
    "anchor", "scale", "density", "intensity", "priority", "variant",
    "target", "content",
})
_META_PROPS = frozenset({
    "label", "role", "note", "layer", "opacity", "color", "style", "seed",
})
# Exactly the prop keys Visual IR accepts for each program operator.  Keeping
# this in lockstep with ``visual_ir`` is what makes every emitted node
# normalizable; ``visible``/``chart_title`` are translated before this point.
_IR_PROPS = {
    "environment": _HINT_PROPS | _META_PROPS | {
        "scene", "scene_stack", "palette", "motion", "grain"},
    "illustration": _HINT_PROPS | _META_PROPS | {
        "scene", "palette", "detail", "motif", "transform", "clip"},
    "text": _HINT_PROPS | _META_PROPS | {
        "level", "align", "size", "weight", "font", "wrap", "runs"},
    "annotation": _HINT_PROPS | _META_PROPS | {"pointer", "side", "marker"},
    "shape": _HINT_PROPS | _META_PROPS | {
        "fill", "line", "radius", "rotation", "gradient", "shadow", "pattern"},
    "connector": _HINT_PROPS | _META_PROPS | {
        "source", "line", "line_width", "arrow", "route"},
    "chart": _HINT_PROPS | _META_PROPS | {
        "chart_type", "categories", "series", "title",
        "legend", "value_suffix", "colors"},
    "picture": _HINT_PROPS | _META_PROPS | {
        "image", "fit", "crop", "credit", "alt"},
}
# Extra keys accepted on semantic operators, then lowered into IR props.
# ``gap``/``rows`` are intentionally absent: they are raw geometry, so they are
# rejected at parse time instead of being silently ignored.
_SEMANTIC_PROPS = frozenset({
    "id", "roles", "items", "count", "name", "data", "mode", "axis",
    "direction", "route", "arrow", "links", "divider", "foreground", "quiet",
    "tone", "draw", "columns", "strength", "halo", "blend",
    "kind", "value", "rate", "steps", "echoes", "fill", "line",
    "radius", "rotation", "gradient", "pattern", "shadow", "transform",
    "clip", "scene", "scene_stack", "palette", "motion", "grain", "detail", "motif",
    "chart_type", "categories", "series", "title", "chart_title", "legend", "value_suffix",
    "colors", "image", "fit", "crop", "credit", "alt", "align", "wrap",
    "size", "weight", "font", "runs", "level", "pointer", "side", "marker",
    "line_width", "source", "visible",
})
_SHADOW_HINT_PROPS = frozenset({"blur", "distance", "angle"})
_ALLOWED_SEMANTIC_PROPS = {
    name: _IR_PROPS[name] | _SEMANTIC_PROPS for name in PROGRAM_OPS_ORDER
}
for _semantic in SEMANTIC_OPS_ORDER:
    _ALLOWED_SEMANTIC_PROPS[_semantic] = (
        _COMMON_PROPS | _SEMANTIC_PROPS | {
            "scene", "scene_stack", "palette", "motion", "grain", "detail", "motif",
            "transform", "clip", "fill", "line", "radius", "rotation",
            "gradient", "shadow", "pattern", "route", "arrow", "line_width",
            "chart_type", "categories", "series", "title", "chart_title", "legend",
            "value_suffix", "colors", "image", "fit", "crop", "credit",
            "alt", "align", "wrap", "runs", "level", "pointer", "side",
            "marker", "size", "weight", "font",
        }
    )
_ALLOWED_SEMANTIC_PROPS["shadow"] |= _SHADOW_HINT_PROPS

_COORD_KEYS = frozenset({
    "x", "y", "w", "h", "x1", "x2", "y1", "y2", "cx", "cy", "width",
    "height", "left", "top", "right", "bottom_px", "px", "pt", "inches",
    "emu", "rect", "bbox", "bounds", "coords", "coordinates", "point",
    "pos", "position", "offset_x", "offset_y", "dx", "dy", "at", "origin",
})
_REF_KEYS = ("target", "source")
_STRUCTURAL_KEYS = frozenset({
    "op", "type", "kind", "operator", "concept", "id", "props", "options",
    "children", "ops", "steps",
})


class CompositionError(ValueError):
    """An actionable composition error with a layout-bearing path."""

    def __init__(self, message: str, path: str = "layout") -> None:
        self.path = path
        self.validation_path = path
        super().__init__(f"{path}: {message}" if path else message)


def _fail(path: str, message: str) -> None:
    raise CompositionError(message, path)


def _string(value: Any, path: str, *, limit: int = _MAX_NAME,
            allow_empty: bool = False) -> str:
    if not isinstance(value, str):
        _fail(path, f"expected a string; got {type(value).__name__}.")
    text = " ".join(value.split()) if limit == _MAX_NAME else value.strip()
    if not text and not allow_empty:
        _fail(path, "cannot be empty.")
    if len(text) > limit:
        _fail(path, f"exceeds the {limit}-character limit (got {len(text)}).")
    return text


def _enum(value: Any, allowed, path: str, *, limit: int = _MAX_NAME) -> str:
    text = _string(value, path, limit=limit).lower()
    if text not in allowed:
        _fail(path, f"unknown value {value!r}. Valid: "
                    f"{', '.join(sorted(str(item) for item in allowed))}.")
    return text


def _number(value: Any, path: str, low: float, high: float):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        _fail(path, f"must be a finite number between {low:g} and {high:g}; got {value!r}.")
    try:
        finite = math.isfinite(value)
    except OverflowError:
        finite = False
    if not finite or not low <= value <= high:
        _fail(path, f"must be between {low:g} and {high:g}; got {value!r}.")
    return value


def _whole(value: Any, path: str, low: int, high: int) -> int:
    number = _number(value, path, low, high)
    if int(number) != number:
        _fail(path, f"must be a whole number between {low} and {high}; got {value!r}.")
    return int(number)


def _boolean(value: Any, path: str) -> bool:
    if type(value) is not bool:
        _fail(path, "must be true or false.")
    return value


def _clone(value: Any, path: str, *, depth: int = 0,
           string_limit: int = _MAX_STRING) -> Any:
    """Copy a bounded, JSON-safe value; reject coordinates and cycles."""
    if depth > _MAX_NESTING:
        _fail(path, f"nesting exceeds the {_MAX_NESTING}-level limit.")
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, int):
        if abs(value) > _MAX_INT:
            _fail(path, f"integer exceeds the {_MAX_INT} magnitude limit.")
        return value
    if isinstance(value, float):
        return _number(value, path, -_MAX_INT, _MAX_INT)
    if isinstance(value, str):
        return _string(value, path, limit=string_limit, allow_empty=True)
    if not isinstance(value, (dict, list, tuple)):
        _fail(path, f"unsupported value type {type(value).__name__}.")
    if isinstance(value, dict):
        out = {}
        if len(value) > _MAX_CONTAINER:
            _fail(path, f"object exceeds the {_MAX_CONTAINER}-key limit.")
        for key in sorted(value, key=lambda item: str(item)):
            if not isinstance(key, str):
                _fail(path, f"object keys must be strings; got {key!r}.")
            key_path = f"{path}.{key}"
            if key in _COORD_KEYS:
                _fail(key_path, "arbitrary coordinates are not allowed; "
                                "use symbolic anchor/scale instead.")
            out[key] = _clone(value[key], key_path, depth=depth + 1,
                              string_limit=string_limit)
        return out
    if len(value) > _MAX_CONTAINER:
        _fail(path, f"list exceeds the {_MAX_CONTAINER}-item limit.")
    return [_clone(item, f"{path}[{index}]", depth=depth + 1,
                   string_limit=string_limit) for index, item in enumerate(value)]

def _clone_options(options: dict, path: str) -> dict:
    """Clone top-level hints, ignoring coordinate-like option keys.

    Only the authored option namespace is permissive: operator props are still
    cloned by ``_clone``, which rejects arbitrary coordinates at their own
    validation path.
    """
    hints = {key: value for key, value in options.items()
             if key not in _COORD_KEYS}
    return _clone(hints, path)


def _role_key(value: Any, path: str) -> str:
    text = _string(value, path, limit=_MAX_NAME).lower()
    key = _SAFE_RE.sub("_", text).strip("_")
    if not key or not _KEY_RE.fullmatch(key):
        _fail(path, f"invalid role name {value!r}.")
    return key


def _guard_role_value(value: Any, path: str, *, _depth: int = 0,
                      _active: frozenset[int] = frozenset()) -> None:
    """Walk every branch of a role value, including keys text extraction skips."""
    if _depth > _MAX_NESTING:
        _fail(path, f"role value nesting exceeds the {_MAX_NESTING}-level limit.")
    if not isinstance(value, (dict, list, tuple)):
        return
    marker = id(value)
    if marker in _active:
        _fail(path, "cyclic role value.")
    active = _active | {marker}
    if isinstance(value, dict):
        for key, item in value.items():
            _guard_role_value(item, f"{path}.{key}", _depth=_depth + 1,
                              _active=active)
    else:
        for index, item in enumerate(value):
            _guard_role_value(item, f"{path}[{index}]", _depth=_depth + 1,
                              _active=active)

def _role_text(value: Any, path: str, *, _depth: int = 0,
               _active: frozenset[int] = frozenset()) -> str:
    """Flatten bounded role content, rejecting cycles and runaway nesting."""
    if _depth > _MAX_NESTING:
        _fail(path, f"role value nesting exceeds the {_MAX_NESTING}-level limit.")
    if isinstance(value, (dict, list, tuple)):
        _guard_role_value(value, path)
    if isinstance(value, str):
        return _string(value, path, limit=_MAX_CONTENT, allow_empty=True).strip()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(_number(value, path, -_MAX_INT, _MAX_INT))
    if isinstance(value, dict):
        marker = id(value)
        if marker in _active:
            _fail(path, "cyclic role value.")
        active = _active | {marker}
        for key in ("text", "content", "value", "label", "body"):
            if key in value:
                return _role_text(value[key], f"{path}.{key}",
                                  _depth=_depth + 1, _active=active)
        _fail(path, "role object needs a 'text', 'content' or 'value' field.")
    if isinstance(value, (list, tuple)):
        marker = id(value)
        if marker in _active:
            _fail(path, "cyclic role value.")
        active = _active | {marker}
        parts = [_role_text(item, f"{path}[{index}]",
                            _depth=_depth + 1, _active=active)
                 for index, item in enumerate(value)]
        return " ".join(part for part in parts if part)
    if value is None:
        return ""
    _fail(path, f"role content must be text; got {type(value).__name__}.")


def _safe_id(value: str, fallback: str) -> str:
    text = _SAFE_RE.sub("_", str(value)).strip("_")[:_MAX_ID]
    if not text or not _ID_RE.fullmatch(text) or text[0].isdigit():
        text = f"{fallback}_{text}"[:_MAX_ID]
    return text


def _chart_types() -> frozenset[str]:
    try:  # optional import; the fallback keeps this module import-light
        from .charts import CHART_TYPES
        return frozenset(CHART_TYPES)
    except Exception:  # pragma: no cover - fallback list is authoritative enough
        return _FALLBACK_CHART_TYPES


def _scene_names() -> frozenset[str]:
    try:
        from .visual_ir import SCENE_LIBRARY_NAMES
        return frozenset(SCENE_LIBRARY_NAMES)
    except Exception:  # pragma: no cover
        return _FALLBACK_SCENES


def _palette_tokens() -> frozenset[str]:
    """Visual IR's closed color-token vocabulary, with a local fallback."""
    try:
        from .visual_ir import PALETTE_TOKENS
        return frozenset(PALETTE_TOKENS)
    except Exception:  # pragma: no cover
        return _ECHO_FADE_TOKENS


def _normalize_ir_prop(op: str, key: str, value: Any, path: str) -> Any:
    """Round-trip one prop through Visual IR and remap its error path."""
    try:
        from .visual_ir import VisualError, validate_visual_spec
    except Exception:  # pragma: no cover - visual_ir ships with the package
        return value
    try:
        spec = validate_visual_spec({
            "nodes": [{"id": "n1", "op": op, "props": {key: value}}],
        })
    except VisualError as exc:
        visual_path = getattr(exc, "validation_path", "") or ""
        prefix = f"nodes[0].props.{key}"
        if visual_path.startswith(prefix):
            tail = visual_path[len(prefix):]
        else:
            tail = ""
        message = str(exc)
        if ":" in message:
            message = message.split(": ", 1)[1]
        _fail(f"{path}{tail}", message)
    return spec["nodes"][0]["props"].get(key)


@dataclass(frozen=True)
class _Op:
    name: str
    props: dict
    children: tuple["_Op", ...]
    path: str
    explicit_id: str | None
    prop_paths: dict[str, str] = field(default_factory=dict)


@dataclass
class _Compiler:
    roles: dict[str, str] = field(default_factory=dict)
    options: dict = field(default_factory=dict)
    seed: str = "0"
    role_paths: dict[str, str] = field(default_factory=dict)
    role_ids: dict[str, str] = field(default_factory=dict)
    role_aliases: dict[str, str] = field(default_factory=dict)
    declared_ids: dict[str, str] = field(default_factory=dict)
    suffix_ids: dict[tuple[str, str], str] = field(default_factory=dict)
    op_ids: dict[str, str] = field(default_factory=dict)
    program: list[dict] = field(default_factory=list)
    sources: dict[str, str] = field(default_factory=dict)
    effects: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    dropped: set[str] = field(default_factory=set)
    counters: dict[str, int] = field(default_factory=dict)
    max_ops: int = MAX_PROGRAM_OPS
    max_depth: int = MAX_DEPTH
    max_texts: int = MAX_TEXTS
    max_annotations: int = MAX_ANNOTATIONS
    variation: bool = True
    current_op: _Op | None = None
    touched: list[str] = field(default_factory=list)

    # ------------------------------------------------------------------ setup
    def rng(self, path: str) -> random.Random:
        return random.Random(f"{self.seed}|{path}")

    def note(self, text: str) -> None:
        if text not in self.notes and len(self.notes) < 32:
            self.notes.append(text)

    def effect(self, name: str) -> None:
        if name not in self.effects:
            self.effects.append(name)
    def _value_path(self, op: _Op | None, key: str) -> str:
        """Point at the real source of a value: the operator or the options."""
        if op is not None and key in op.prop_paths:
            return op.prop_paths[key]
        if op is not None and key in op.props:
            return f"{op.path}.{key}"
        if key in self.options:
            return f"options.{key}"
        return f"{op.path}.{key}" if op is not None else f"options.{key}"

    def _prop_path(self, key: str, value: Any, path: str) -> str:
        op = self.current_op
        if op is not None and key in op.prop_paths:
            return op.prop_paths[key]
        if (op is not None and key not in op.props and key in self.options
                and value == self.options[key]):
            return f"options.{key}"
        return f"{path}.props.{key}"

    def _allocate_id(self, base: str, path: str) -> str:
        """Reserve a collision-free, bounded ID before it is ever emitted."""
        root = _safe_id(base, "n")
        candidate = root
        index = 2
        while candidate in self.declared_ids:
            suffix = f"_{index}"
            trimmed = root[:max(1, _MAX_ID - len(suffix))].rstrip("_") or "n"
            candidate = f"{trimmed}{suffix}"
            index += 1
        self.declare(candidate, path)
        return candidate

    def _suffix_id(self, op: _Op, tag: str) -> str:
        key = (op.path, tag)
        if key not in self.suffix_ids:
            self.suffix_ids[key] = self._allocate_id(
                f"{self.op_ids[op.path]}_{tag}", op.path)
        return self.suffix_ids[key]

    @staticmethod
    def _bounded_count(value: Any, default: int, low: int, high: int) -> int:
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return default
        return max(low, min(high, int(value)))

    def _role_identifier(self, role: str, path: str) -> str:
        if role in self.role_ids:
            return self.role_ids[role]
        identifier = self._allocate_id(_safe_id(role, "role"), path)
        self.role_ids[role] = identifier
        self.role_paths.setdefault(role, path)
        self.role_aliases[role] = ROLE_ALIASES.get(role, self._fallback_role(role))
        return identifier


    def normalize_roles(self, roles: Any) -> None:
        if roles is None:
            return
        path = "roles"
        if isinstance(roles, (list, tuple)):
            if len(roles) > 32:
                _fail(path, "at most 32 roles are allowed.")
            entries: list[tuple[str, Any]] = []
            for index, item in enumerate(roles):
                item_path = f"{path}[{index}]"
                if isinstance(item, str):
                    key = _role_key(item, item_path)
                    entries.append((key, ""))
                elif isinstance(item, dict):
                    key = _role_key(item.get("role", item.get("name", "")),
                                    f"{item_path}.role")
                    entries.append((key, item.get("content", item.get("text", ""))))
                else:
                    _fail(item_path, "role entries must be strings or objects.")
        elif isinstance(roles, dict):
            if len(roles) > 32:
                _fail(path, "at most 32 roles are allowed.")
            entries = []
            for key in sorted(roles, key=str):
                entries.append((_role_key(key, f"{path}.{key}"), roles[key]))
        else:
            _fail(path, f"must be an object or list; got {type(roles).__name__}.")
        for key, raw in entries:
            item_path = self.role_paths.get(key, f"{path}.{key}")
            if key in self.roles:
                self.note(f"duplicate role {key!r}; first value kept.")
                continue
            self.roles[key] = _role_text(raw, item_path)
            self.role_paths[key] = item_path
            self.role_aliases[key] = ROLE_ALIASES.get(key, self._fallback_role(key))

    @staticmethod
    def _fallback_role(key: str) -> str:
        digest = sum(byte for byte in key.encode("utf-8"))
        return _FALLBACK_ROLES[digest % len(_FALLBACK_ROLES)]

    def normalize_options(self, options: Any) -> None:
        if options is None:
            return
        if not isinstance(options, dict):
            _fail("options", f"must be an object; got {type(options).__name__}.")
        self.options = _clone_options(options, "options")
        for limit_name, attribute, low, high in (
            ("max_ops", "max_ops", 1, MAX_PROGRAM_OPS),
            ("max_depth", "max_depth", 1, MAX_DEPTH),
            ("max_texts", "max_texts", 1, MAX_TEXTS),
            ("max_annotations", "max_annotations", 1, MAX_ANNOTATIONS),
        ):
            if limit_name in self.options:
                setattr(self, attribute, _whole(self.options[limit_name],
                                                f"options.{limit_name}", low, high))
        if "variation" in self.options:
            self.variation = _boolean(self.options["variation"], "options.variation")

    def normalize_seed(self, seed: Any) -> None:
        if seed is None:
            self.seed = "0"
        elif isinstance(seed, bool):
            _fail("seed", "must be a string or integer, not a boolean.")
        elif isinstance(seed, int):
            if abs(seed) > _MAX_INT:
                _fail("seed", f"integer seed must be within +/-{_MAX_INT}.")
            self.seed = str(seed)
        elif isinstance(seed, str):
            text = " ".join(seed.split())
            if not text:
                _fail("seed", "cannot be empty.")
            if len(text) > 64:
                _fail("seed", "exceeds the 64-character limit.")
            self.seed = text
        else:
            _fail("seed", f"must be a string or integer; got {type(seed).__name__}.")

    # ---------------------------------------------------------------- parsing
    def parse(self, layout: Any) -> tuple[_Op, ...]:
        path = "layout"
        if isinstance(layout, str):
            raw_ops = [{"op": layout}]
        elif isinstance(layout, dict):
            wrapper = next((key for key in ("ops", "layout", "nodes",
                                            "operators", "steps")
                            if isinstance(layout.get(key), (list, tuple))), None)
            if wrapper is not None:
                raw_ops = list(layout[wrapper])
                path = f"layout.{wrapper}"
            elif any(key in layout for key in ("op", "type", "kind", "operator",
                                               "concept")):
                raw_ops = [layout]
            elif "roles" in layout:
                raw_ops = [{"op": "hierarchy", "roles": layout["roles"]}]
            else:
                _fail(path, "a layout needs an 'op', an operator list or 'roles'.")
        elif isinstance(layout, (list, tuple)):
            raw_ops = list(layout)
        else:
            _fail(path, f"must be an operator, list or object; got {type(layout).__name__}.")
        if len(raw_ops) > 32:
            _fail(path, "at most 32 semantic operators are allowed.")
        ops = tuple(self.parse_op(raw, f"{path}[{index}]")
                    for index, raw in enumerate(raw_ops))

        def count(op: _Op) -> int:
            return 1 + sum(count(child) for child in op.children)

        if sum(count(op) for op in ops) > 32:
            _fail(path, "at most 32 semantic operators are allowed, "
                        "including nested children.")
        return ops

    def parse_op(self, raw: Any, path: str) -> _Op:
        if isinstance(raw, str):
            raw = {"op": raw}
        if not isinstance(raw, dict):
            _fail(path, f"operator must be an object or string; got {type(raw).__name__}.")
        name_value = next((raw[key] for key in ("op", "type", "kind", "operator",
                                                "concept") if key in raw), None)
        if name_value is None:
            _fail(f"{path}.op", "missing semantic operator name.")
        name = _enum(name_value, SEMANTIC_OPS | PROGRAM_OPS, f"{path}.op")
        explicit = raw.get("id")
        if explicit is not None:
            explicit = _string(explicit, f"{path}.id", limit=_MAX_ID)
            if not _ID_RE.fullmatch(explicit):
                _fail(f"{path}.id", f"must match {_ID_RE.pattern[:-2]}.")
        props: dict[str, Any] = {}
        if "props" in raw:
            if not isinstance(raw["props"], dict):
                _fail(f"{path}.props", "must be an object of bounded hints.")
            for key in sorted(raw["props"], key=str):
                props[key] = ("props", raw["props"][key])
        for key in sorted(raw, key=str):
            if key in _STRUCTURAL_KEYS or key in props:
                continue
            value = raw[key]
            target_key = "target" if key in ("ref", "on", "for", "of", "apply") else key
            props[target_key] = (key, value)
        for key, (origin, value) in list(props.items()):
            if key not in _ALLOWED_SEMANTIC_PROPS[name]:
                prop_path = f"{path}.{origin}" if origin != "props" else f"{path}.props.{key}"
                if key in _COORD_KEYS:
                    _fail(prop_path, "arbitrary coordinates are not allowed; "
                                     "use symbolic anchor/scale instead.")
                _fail(prop_path, f"unknown prop {key!r} for operator {name!r}.")
            props[key] = (origin, _clone(value, f"{path}.{origin}"
                                         if origin != "props" else f"{path}.props.{key}",
                                         string_limit=_MAX_CONTENT))
        children = ()
        for key in ("children", "steps", "ops"):
            if key in raw and raw[key] is not None:
                if not isinstance(raw[key], (list, tuple)):
                    _fail(f"{path}.{key}", "must be a list of operators.")
                children = tuple(self.parse_op(child, f"{path}.{key}[{index}]")
                                 for index, child in enumerate(raw[key]))
                break
        flat = {key: value for key, (_, value) in props.items()}
        prop_paths = {key: (f"{path}.{origin}" if origin != "props"
                            else f"{path}.props.{key}")
                      for key, (origin, _) in props.items()}
        return _Op(name=name, props=flat, children=children, path=path,
                   explicit_id=explicit, prop_paths=prop_paths)

    def prepare(self, ops: tuple[_Op, ...]) -> None:
        """Pre-register roles, operator IDs and generated suffix IDs."""
        for key in sorted(self.roles):
            self.role_ids[key] = self._role_identifier(key, self.role_paths[key])
        flat: list[_Op] = []

        def walk(op: _Op) -> None:
            flat.append(op)
            for child in op.children:
                walk(child)

        for op in ops:
            walk(op)
        # Explicit IDs must all win before any generated name is reserved.
        for op in flat:
            self.prepare_op(op)
        for op in flat:
            self._reserve_suffixes(op)

    def prepare_op(self, op: _Op) -> None:
        if op.path in self.op_ids:
            return
        self.counters[op.name] = self.counters.get(op.name, 0) + 1
        if op.explicit_id is not None:
            if (op.explicit_id in self.declared_ids
                    and self.declared_ids[op.explicit_id] != op.path):
                _fail(f"{op.path}.id", f"duplicate operator ID {op.explicit_id!r} "
                                       f"(first declared at "
                                       f"{self.declared_ids[op.explicit_id]}).")
            self.op_ids[op.path] = op.explicit_id
            self.declare(op.explicit_id, op.path)
            return
        identifier = f"{op.name}_{self.counters[op.name]}"
        self.op_ids[op.path] = self._allocate_id(identifier, op.path)

    def _reserve_suffixes(self, op: _Op) -> None:
        """Register every ID a lowerer may generate before it emits it."""
        raw_roles = op.props.get("roles", op.props.get("items"))
        if isinstance(raw_roles, (list, tuple, dict)):
            role_count = len(raw_roles)
        elif isinstance(raw_roles, str):
            role_count = 1
        else:
            role_count = len(self.roles)
        if op.name in ("split", "compare"):
            for index in range(1, 3):
                self._suffix_id(op, f"panel{index}")
            if self.boolean(op, "divider", True):
                self._suffix_id(op, "divider")
            if op.name == "compare":
                self._suffix_id(op, "label")
        elif op.name == "grid":
            for index in range(1, min(6, role_count) + 1):
                self._suffix_id(op, f"card{index}")
        elif op.name == "scene":
            self._suffix_id(op, "fg")
        elif op.name == "hierarchy" and self.value(op, "links", True):
            for index in range(1, min(6, role_count)):
                self._suffix_id(op, f"link{index}")
        elif op.name == "sequence":
            for index in range(1, min(5, role_count)):
                self._suffix_id(op, f"step{index}")
        elif op.name == "repeat":
            count = self._bounded_count(self.value(op, "count", 3), 3, 2, 6)
            for index in range(2, count + 1):
                self._suffix_id(op, f"r{index}")
        elif op.name == "annotate":
            targets = self.value(op, "target", self.value(op, "roles"))
            count = len(targets) if isinstance(targets, (list, tuple)) else 1
            for index in range(2, min(10, count) + 1):
                self._suffix_id(op, f"a{index}")
        elif op.name == "connect":
            self._suffix_id(op, "label")
        elif op.name == "echo":
            count = self._bounded_count(
                self.value(op, "count", self.value(op, "echoes", 2)), 2, 2, 4)
            for index in range(2, count + 1):
                self._suffix_id(op, f"e{index}")

    def declare(self, identifier: str, path: str) -> None:
        if identifier in self.declared_ids and self.declared_ids[identifier] != path:
            _fail(f"{path}.id", f"duplicate operator ID {identifier!r} "
                                f"(first declared at {self.declared_ids[identifier]}).")
        self.declared_ids[identifier] = path

    # -------------------------------------------------------------- emitting
    def _visibility(self, owner: _Op | None, props: dict,
                    path: str) -> bool | object:
        """Consume ``visible`` at its real source path before IR validation."""
        if "visible" in props:
            raw = props.pop("visible")
            source_path = self._value_path(owner, "visible")
        else:
            if owner is None or ("visible" not in owner.props
                                 and "visible" not in self.options):
                return _MISSING
            raw = self.value(owner, "visible")
            source_path = self._value_path(owner, "visible")
        return _boolean(raw, source_path)

    @staticmethod
    def _hide(node: dict | None, visible: bool | object) -> None:
        if node is not None and visible is False:
            node["props"]["opacity"] = 0.0
            node["props"].setdefault("note", "hidden")

    def _apply_transform_hints(self, op_name: str, props: dict, path: str) -> None:
        """Translate semantic transform hints to the IR props each op accepts."""
        owner = self.current_op
        explicit = "transform" in props
        raw = props.get("transform") if explicit else None
        if explicit and raw is None:
            props.pop("transform")
        elif (not explicit and owner is not None
              and op_name in {"shape", "illustration"}
              and ("transform" in owner.props or "transform" in self.options)):
            raw = self.value(owner, "transform")
            if raw is not None:
                props["transform"] = raw
        if "transform" not in props:
            if (op_name == "shape" and owner is not None
                    and "rotation" not in props
                    and ("rotation" in owner.props or "rotation" in self.options)):
                props["rotation"] = self.value(owner, "rotation")
            return
        key_path = (self._prop_path("transform", raw, path) if explicit
                    else self._value_path(owner, "transform"))
        transform = self.check_prop("transform", raw, key_path)
        if op_name == "shape":
            props.pop("transform", None)
            unsupported = sorted(set(transform) - {"rotation"})
            if unsupported:
                _fail(f"{key_path}.{unsupported[0]}",
                      "shape transform only supports rotation; flips and "
                      "clips belong on illustration nodes.")
            if "rotation" in transform:
                props["rotation"] = transform["rotation"]
        elif op_name != "illustration":
            _fail(key_path, f"transform is only supported on shape and "
                            f"illustration nodes, not {op_name!r}.")
        else:
            props["transform"] = transform

    def emit(self, identifier: str, op: str, props: dict, path: str,
             *, kind: str | None = None) -> str | None:
        if identifier not in self.declared_ids:
            self.declare(identifier, path)
        if identifier in self.dropped:
            return None
        props = dict(props)
        visible = self._visibility(self.current_op or None, props, path)
        self._apply_transform_hints(op, props, path)
        checked = self.check_props(op, props, path)
        existing = next((node for node in self.program
                         if node["id"] == identifier), None)
        if existing is not None:
            # A role/operator can be revisited by later semantic operators;
            # refine the emitted intent instead of duplicating its ID.
            existing["op"] = op
            existing["props"].update(checked)
            self._hide(existing, visible)
            self.sources[identifier] = path
            self.touched.append(identifier)
            return identifier
        if len(self.program) >= self.max_ops:
            self.dropped.add(identifier)
            self.note(f"dropped {identifier!r}: program budget of "
                      f"{self.max_ops} nodes reached.")
            return None
        if kind == "text":
            count = sum(1 for node in self.program if node["op"] == "text")
            if count >= self.max_texts:
                self.dropped.add(identifier)
                self.note(f"dropped {identifier!r}: text budget reached.")
                return None
        if kind == "annotation":
            count = sum(1 for node in self.program if node["op"] == "annotation")
            if count >= self.max_annotations:
                self.dropped.add(identifier)
                self.note(f"dropped {identifier!r}: annotation budget reached.")
                return None
        node = {"id": identifier, "op": op, "props": checked}
        self._hide(node, visible)
        self.program.append(node)
        self.sources[identifier] = path
        self.touched.append(identifier)
        return identifier

    def check_props(self, op: str, props: dict, path: str) -> dict:
        if op not in PROGRAM_OPS:
            _fail(f"{path}.op", f"unknown program operator {op!r}.")
        allowed = _IR_PROPS[op]
        result: dict[str, Any] = {}
        for original_key in sorted(props, key=str):
            value = props[original_key]
            key_path = self._prop_path(original_key, value, path)
            if value is None:
                continue
            key = "title" if (op == "chart" and original_key == "chart_title"
                              and "title" not in props) else original_key
            if key not in allowed:
                if original_key in _COORD_KEYS:
                    _fail(key_path, "arbitrary coordinates are not allowed.")
                if (original_key in _COMMON_PROPS
                        or original_key in {"visible", "source"}):
                    self.note(f"removed unsupported prop {original_key!r} "
                              f"from {op!r} node.")
                    continue
                _fail(key_path, f"unknown prop {original_key!r} "
                                f"for program op {op!r}.")
            checked = self.check_prop(key, value, key_path)
            if checked is not None:
                result[key] = _normalize_ir_prop(op, key, checked, key_path)
        if len(result) > 24:
            _fail(f"{path}.props", "at most 24 props are allowed per node.")
        for key in _REF_KEYS:
            if isinstance(result.get(key), str):
                self.resolve_ref(result[key],
                                 self._prop_path(key, result[key], path))
        return result

    def check_prop(self, key: str, value: Any, path: str):
        if key == "anchor":
            return _enum(value, _ANCHORS, path)
        if key == "density":
            return _enum(value, _DENSITIES, path)
        if key == "role":
            role = _enum(value, _TEXT_ROLES, path)
            return role
        if key == "scale":
            return round(_number(value, path, 0.25, 3.0), 6)
        if key == "intensity":
            return round(_number(value, path, 0.0, 1.0), 6)
        if key == "opacity":
            return round(_number(value, path, 0.0, 1.0), 6)
        if key == "priority":
            return round(_number(value, path, 0.0, 10.0), 6)
        if key in ("level", "line_width"):
            return round(_number(value, path, 0.0, 20.0), 6)
        if key == "size":
            return round(_number(value, path, 6.0, 144.0), 6)
        if key == "rotation":
            return round(_number(value, path, -360.0, 360.0), 6)
        if key == "radius":
            return round(_number(value, path, 0.0, 20.0), 6)
        if key in ("align",):
            return _enum(value, frozenset({"left", "center", "right"}), path)
        if key == "fit":
            return _enum(value, frozenset({"cover", "contain", "stretch"}), path)
        if key == "side":
            return _enum(value, frozenset({"left", "right", "top", "bottom"}), path)
        if key == "fallback":
            return _enum(value, frozenset({"placeholder", "none"}), path)
        if key == "clip":
            return _enum(value, _CLIPS, path)
        if key == "route":
            return _enum(value, _ROUTES, path)
        if key == "arrow":
            return self.check_arrow(value, path)
        if key in ("wrap", "legend", "flip_h", "flip_v"):
            return _boolean(value, path)
        if key in ("target", "source"):
            return _string(value, path, limit=_MAX_ID)
        if key == "title":
            return _string(value, path, limit=_MAX_STRING, allow_empty=True)
        if key == "content":
            return _string(value, path, limit=_MAX_CONTENT, allow_empty=True)
        if key == "chart_type":
            return _enum(value, _chart_types(), path)
        if key == "categories":
            if not isinstance(value, (list, tuple)) or len(value) > 64:
                _fail(path, "categories must be a list of at most 64 labels.")
            return [_clone(item, f"{path}[{index}]", string_limit=_MAX_NAME)
                    for index, item in enumerate(value)]
        if key == "series":
            return self.check_series(value, path)
        if key == "scene_stack":
            return self.check_scene_stack(value, path)
        if key == "image":
            return _clone(value, path)
        if key == "gradient":
            return self.check_gradient(value, path)
        if key == "shadow":
            return self.check_shadow(value, path)
        if key == "pattern":
            return self.check_pattern(value, path)
        if key == "transform":
            return self.check_transform(value, path)
        if key == "runs":
            return self.check_runs(value, path)
        if key in ("colors",):
            if not isinstance(value, (list, tuple)) or len(value) > 16:
                _fail(path, "colors must be a list of at most 16 tokens.")
            return [_string(item, f"{path}[{index}]") for index, item in enumerate(value)]
        return _clone(value, path)

    @staticmethod
    def check_arrow(value: Any, path: str):
        """Keep semantic arrow directions; only legacy true/false are booleans."""
        if type(value) is bool:
            return value
        if isinstance(value, str):
            text = value.strip().lower()
            if text in {"true", "false"}:
                return text == "true"
            return _enum(text, frozenset({"start", "end", "both", "none"}), path)
        _fail(path, "arrow must be true/false or start/end/both/none.")

    @staticmethod
    def check_scene_stack(value: Any, path: str) -> list:
        """Validate the IR's bounded stack of full-bleed scene layers."""
        if not isinstance(value, (list, tuple)) or not 1 <= len(value) <= 4:
            _fail(path, "scene_stack must contain 1-4 scene layers.")
        allowed = frozenset({"scene", "variant", "density", "opacity",
                             "palette", "seed", "foreground"})
        out = []
        for index, layer in enumerate(value):
            layer_path = f"{path}[{index}]"
            if not isinstance(layer, dict):
                _fail(layer_path, "scene layers must be objects.")
            unknown = set(layer) - allowed
            if unknown:
                _fail(f"{layer_path}.{sorted(unknown)[0]}",
                      f"unknown scene layer key(s) {sorted(unknown)}.")
            if "scene" not in layer:
                _fail(f"{layer_path}.scene", "scene layers require a 'scene'.")
            result: dict[str, Any] = {}
            for key in sorted(layer, key=str):
                item = layer[key]
                item_path = f"{layer_path}.{key}"
                if item is None:
                    continue
                if key == "scene":
                    result[key] = _enum(item, _scene_names(), item_path)
                elif key == "density":
                    result[key] = _enum(item, _DENSITIES, item_path)
                elif key == "opacity":
                    result[key] = _number(item, item_path, 0.0, 1.0)
                elif key == "foreground":
                    result[key] = _boolean(item, item_path)
                elif key == "palette":
                    result[key] = _normalize_ir_prop(
                        "environment", "palette", item, item_path)
                else:
                    result[key] = _string(item, item_path)
            out.append(result)
        return out

    @staticmethod
    def check_series(value: Any, path: str) -> list:
        if not isinstance(value, (list, tuple)) or not 1 <= len(value) <= 16:
            _fail(path, "series must contain 1-16 objects.")
        out = []
        for index, row in enumerate(value):
            row_path = f"{path}[{index}]"
            if not isinstance(row, dict):
                _fail(row_path, "series rows must be objects.")
            result = {}
            for key in sorted(row, key=str):
                if key not in {"name", "label", "color", "values", "points",
                               "matrix", "row_labels", "col_labels", "unit"}:
                    _fail(f"{row_path}.{key}", f"unknown series key {key!r}.")
                item = row[key]
                item_path = f"{row_path}.{key}"
                if key == "values":
                    if not isinstance(item, (list, tuple)) or not 1 <= len(item) <= 256:
                        _fail(item_path, "values must contain 1-256 finite numbers.")
                    result[key] = [_number(number, f"{item_path}[{i}]",
                                           -_MAX_INT, _MAX_INT)
                                   for i, number in enumerate(item)]
                elif key == "unit":
                    result[key] = _number(item, item_path, 0, _MAX_INT)
                else:
                    result[key] = _clone(item, item_path)
            out.append(result)
        return out

    @staticmethod
    def check_gradient(value: Any, path: str) -> dict:
        if not isinstance(value, dict):
            _fail(path, "gradient must be an object.")
        result: dict[str, Any] = {}
        for key in sorted(value, key=str):
            if key not in {"kind", "colors", "angle", "opacity"}:
                _fail(f"{path}.{key}", f"unknown gradient key {key!r}.")
            item = value[key]
            item_path = f"{path}.{key}"
            if key == "kind":
                result[key] = _enum(item, frozenset({"linear", "radial"}), item_path)
            elif key == "colors":
                if not isinstance(item, (list, tuple)) or not 2 <= len(item) <= 4:
                    _fail(item_path, "gradient needs 2-4 colors.")
                result[key] = [_string(color, f"{item_path}[{i}]")
                               for i, color in enumerate(item)]
            elif key == "angle":
                result[key] = _number(item, item_path, 0, 360)
            else:
                result[key] = _number(item, item_path, 0, 1)
        if "colors" not in result:
            _fail(path, "gradient requires 'colors'.")
        return result

    @staticmethod
    def check_shadow(value: Any, path: str) -> dict:
        if not isinstance(value, dict):
            _fail(path, "shadow must be an object.")
        ranges = {"blur": (0, 24), "distance": (0, 20), "angle": (0, 360)}
        result = {}
        for key in sorted(value, key=str):
            item_path = f"{path}.{key}"
            if key not in set(ranges) | {"color", "opacity"}:
                _fail(item_path, f"unknown shadow key {key!r}.")
            if key == "color":
                result[key] = _string(value[key], item_path)
            elif key == "opacity":
                result[key] = _number(value[key], item_path, 0, 1)
            else:
                result[key] = _number(value[key], item_path, *ranges[key])
        return result

    @staticmethod
    def check_pattern(value: Any, path: str) -> dict:
        if not isinstance(value, dict):
            _fail(path, "pattern must be an object.")
        result: dict[str, Any] = {}
        for key in sorted(value, key=str):
            if key not in {"kind", "density", "color"}:
                _fail(f"{path}.{key}", f"unknown pattern key {key!r}.")
            item_path = f"{path}.{key}"
            if key == "kind":
                result[key] = _enum(value[key], _PATTERNS, item_path)
            elif key == "density":
                result[key] = _number(value[key], item_path, 0, 1)
            else:
                result[key] = _string(value[key], item_path)
        return result

    @staticmethod
    def check_transform(value: Any, path: str) -> dict:
        if not isinstance(value, dict):
            _fail(path, "transform must be an object.")
        result: dict[str, Any] = {}
        for key in sorted(value, key=str):
            if key not in {"rotation", "flip_h", "flip_v", "clip"}:
                _fail(f"{path}.{key}", f"unknown transform key {key!r}.")
            item_path = f"{path}.{key}"
            if key == "rotation":
                result[key] = _number(value[key], item_path, -360, 360)
            elif key == "clip":
                result[key] = _enum(value[key], _CLIPS, item_path)
            else:
                result[key] = _boolean(value[key], item_path)
        return result

    @staticmethod
    def check_runs(value: Any, path: str) -> list:
        if not isinstance(value, (list, tuple)) or not 1 <= len(value) <= 64:
            _fail(path, "runs must contain 1-64 objects.")
        keys = {"text", "color", "bold", "italic", "size", "font", "break"}
        out = []
        for index, run in enumerate(value):
            run_path = f"{path}[{index}]"
            if not isinstance(run, dict):
                _fail(run_path, "text runs must be objects.")
            result = {}
            for key in sorted(run, key=str):
                if key not in keys:
                    _fail(f"{run_path}.{key}", f"unknown run key {key!r}.")
                if key in ("bold", "italic", "break"):
                    result[key] = _boolean(run[key], f"{run_path}.{key}")
                elif key == "size":
                    result[key] = _number(run[key], f"{run_path}.{key}", 6, 144)
                else:
                    result[key] = _clone(run[key], f"{run_path}.{key}",
                                         string_limit=_MAX_CONTENT)
            out.append(result)
        return out

    # -------------------------------------------------------------- resolving
    def resolve_ref(self, value: Any, path: str) -> str:
        if not isinstance(value, str):
            _fail(path, "reference must be a string operator or role ID.")
        key = value.strip()
        if not key:
            _fail(path, "reference cannot be empty.")
        if key in self.declared_ids:
            return key
        role = _role_key(key, path)
        if role in self.role_ids:
            return self.role_ids[role]
        alias = ROLE_ALIASES.get(role)
        if alias and alias in self.role_ids:
            return self.role_ids[alias]
        if role not in self.roles and not _ID_RE.fullmatch(role):
            _fail(path, f"invalid reference {value!r}.")
        _fail(path, f"unresolved reference {value!r}; expected a declared "
                    "operator ID or a role name.")
        raise AssertionError  # pragma: no cover - _fail always raises

    def ref_of(self, op: _Op, key: str = "target", *, required: bool = True) -> str | None:
        path = f"{op.path}.{key}"
        if key not in op.props:
            if required:
                _fail(path, f"{op.name!r} requires a {key!r} reference.")
            return None
        return self.resolve_ref(op.props[key], path)

    def role_list(self, op: _Op, *, minimum: int = 0, maximum: int = 8) -> list[str]:
        raw = op.props.get("roles", op.props.get("items"))
        source_key = "roles" if "roles" in op.props else "items"
        list_path = (f"{op.path}.{source_key}" if raw is not None
                     else f"{op.path}.roles")
        if raw is None:
            if len(self.roles) > maximum:
                _fail(list_path, f"{op.name!r} accepts at most {maximum} roles; "
                                 f"got {len(self.roles)}.")
            keys = list(self.roles)
            if len(keys) < minimum:
                _fail(list_path, f"{op.name!r} needs at least "
                                 f"{minimum} roles.")
            return keys
        if isinstance(raw, str):
            values = [raw]
        elif isinstance(raw, dict):
            values = []
            for key in sorted(raw, key=str):
                values.append(_role_key(key, f"{op.path}.{source_key}.{key}"))
                inline = raw[key]
                role = values[-1]
                if role not in self.roles and isinstance(inline, (str, int, float, dict, list)):
                    item_path = self.role_paths.get(
                        role, f"{op.path}.{source_key}.{key}")
                    self.roles[role] = _role_text(inline, item_path)
                    self.role_paths[role] = item_path
                    self._role_identifier(role, item_path)
        elif isinstance(raw, (list, tuple)):
            values = []
            for index, item in enumerate(raw):
                if isinstance(item, dict):
                    key = item.get("role", item.get("name"))
                    values.append(_role_key(
                        key, f"{op.path}.{source_key}[{index}].role"))
                    role = values[-1]
                    if role not in self.roles and "content" in item:
                        inline_path = (f"{op.path}.{source_key}[{index}].content")
                        self.roles[role] = _role_text(item["content"], inline_path)
                        self.role_paths[role] = inline_path
                        self._role_identifier(role, inline_path)
                else:
                    values.append(_role_key(
                        item, f"{op.path}.{source_key}[{index}]"))
        else:
            _fail(list_path, "roles must be a string, list or object.")
        if len(values) > maximum:
            _fail(list_path, f"{op.name!r} accepts at most {maximum} roles; "
                             f"got {len(values)}.")
        out: list[str] = []
        for index, key in enumerate(values):
            if key not in self.role_ids:
                role_path = f"{op.path}.{source_key}[{index}]"
                self._role_identifier(key, role_path)
                self.roles.setdefault(key, "")
            if key not in out:
                out.append(key)
        if len(out) < minimum:
            _fail(list_path, f"{op.name!r} needs at least {minimum} roles.")
        return out

    def node(self, identifier: str) -> dict | None:
        return next((node for node in self.program if node["id"] == identifier), None)

    def value(self, op: _Op, key: str, default=None):
        return op.props.get(key, self.options.get(key, default))
    def num(self, op: _Op, key: str, low: float, high: float, default: float) -> float:
        if key not in op.props and key not in self.options:
            return default
        return _number(self.value(op, key, default), self._value_path(op, key),
                       low, high)

    def boolean(self, op: _Op, key: str, default: bool) -> bool:
        if key not in op.props and key not in self.options:
            return default
        return _boolean(self.value(op, key, default), self._value_path(op, key))

    def text_role_id(self, role: str, path: str) -> str:
        return self._role_identifier(role, path)


    def _used_ir_roles(self) -> set[str]:
        """Roles the renderer may already own, including declared aliases."""
        used = set(self.role_aliases.values())
        for role in self.roles:
            used.add(ROLE_ALIASES.get(role, self._fallback_role(role)))
        for node in self.program:
            if node["op"] == "text":
                role = node["props"].get("role")
                if isinstance(role, str):
                    used.add(role)
        raw = self.options.get("roles")
        keys: list[str] = []
        if isinstance(raw, dict):
            keys = [str(key) for key in raw]
        elif isinstance(raw, (list, tuple)):
            for item in raw:
                value = (item.get("role", item.get("name", ""))
                         if isinstance(item, dict) else item)
                if isinstance(value, str):
                    keys.append(value)
        elif isinstance(raw, str):
            keys = [raw]
        for key in keys:
            role = _role_key(key, "options.roles") if key.strip() else ""
            if role:
                used.add(ROLE_ALIASES.get(role, self._fallback_role(role)))
        return used

    def _free_text_role(self, preferred: str | None = None) -> str:
        """Pick a valid IR role no other emitted text node can claim."""
        used = self._used_ir_roles()
        for candidate in (preferred, *_SPARE_TEXT_ROLES):
            if isinstance(candidate, str) and candidate in _TEXT_ROLES \
                    and candidate not in used:
                return candidate
        counts = {role: 0 for role in _SPARE_TEXT_ROLES}
        for node in self.program:
            if node["op"] == "text":
                role = node["props"].get("role")
                if role in counts:
                    counts[role] += 1
        return min(counts, key=lambda role: (counts[role],
                                             _SPARE_TEXT_ROLES.index(role)))

    def _echo_text_role(self, preferred: str | None) -> str:
        """Pick a free text role whose emitted ``color`` the renderer honors."""
        used = self._used_ir_roles()
        for candidate in (preferred, *_ECHO_COLOR_ROLES):
            if candidate in _ECHO_COLOR_ROLES and candidate not in used:
                return candidate
        return self._free_text_role(
            preferred if preferred in _ECHO_COLOR_ROLES else None)

    @staticmethod
    def _echo_anchor(source_anchor: str, index: int, used: set[str]) -> str:
        """Offset each echo from the source and from its sibling echoes."""
        candidates = [anchor for anchor in _ECHO_ANCHORS
                      if anchor != source_anchor] or list(_ECHO_ANCHORS)
        for offset in range(len(candidates)):
            candidate = candidates[(index + offset) % len(candidates)]
            if candidate not in used:
                return candidate
        return candidates[index % len(candidates)]

    @staticmethod
    def _echo_number(value: Any) -> float | None:
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return None
        try:
            number = float(value)
        except (TypeError, ValueError, OverflowError):  # pragma: no cover
            return None
        return number if math.isfinite(number) else None

    def _place_echoes_behind(self, source: str, identifiers: list[str]) -> None:
        """Put rendered echoes before their source in the flat program order."""
        if source not in identifiers and not any(
                node["id"] == source for node in self.program):
            return
        echoes = [node for node in self.program if node["id"] in identifiers]
        if not echoes:
            return
        rest = [node for node in self.program if node["id"] not in identifiers]
        source_index = next((index for index, node in enumerate(rest)
                             if node["id"] == source), None)
        if source_index is None:
            return
        self.program[:] = rest[:source_index] + echoes + rest[source_index:]

    def emit_text(self, role: str, path: str, *, identifier: str | None = None,
                  content: str | None = None, extra: dict | None = None) -> str | None:
        identifier = identifier or self.text_role_id(role, path)
        props: dict[str, Any] = {
            "role": self.role_aliases.get(role, self._fallback_role(role)),
            "content": self.roles.get(role, "") if content is None else content,
        }
        if extra:
            props.update(extra)
        return self.emit(identifier, "text", props, path, kind="text")

    def anchor_for(self, op: _Op, index: int = 0) -> str:
        raw = self.value(op, "anchor")
        if raw is not None:
            return _enum(raw, _ANCHORS, self._value_path(op, "anchor"))
        return ("top", "left", "right", "bottom", "center")[index % 5]

    def gradient_hint(self, op: _Op, *, kind: str, count: int) -> dict | None:
        raw = self.value(op, "gradient")
        if raw is None:
            return None
        path = self._value_path(op, "gradient")
        if isinstance(raw, dict):
            return self.check_gradient(raw, path)
        if type(raw) is bool:
            if not raw:
                return None
            return {"kind": kind, "colors": self.colors(op, count)}
        if isinstance(raw, str):
            return {"kind": _enum(raw, frozenset({"linear", "radial"}), path),
                    "colors": self.colors(op, count)}
        _fail(path, "gradient must be an object, string or boolean.")

    def pattern_hint(self, op: _Op) -> dict | None:
        raw = self.value(op, "pattern")
        if raw is None:
            return None
        path = self._value_path(op, "pattern")
        if isinstance(raw, dict):
            return self.check_pattern(raw, path)
        if type(raw) is bool:
            if not raw:
                return None
            raw = "halftone"
        if isinstance(raw, str):
            return {"kind": _enum(raw, _PATTERNS, path),
                    "density": round(0.35 + (self.rng(f"{op.path}.pattern").random()
                                             if self.variation else 0.5) * 0.35, 3),
                    "color": self.value(op, "color", "accent")}
        _fail(path, "pattern must be an object, string or boolean.")

    def scale_for(self, op: _Op, index: int = 0, *, base: float = 1.0) -> float:
        jitter = 0.0
        if self.variation:
            jitter = self.rng(f"{op.path}.scale[{index}]").uniform(-0.08, 0.08)
        return round(min(3.0, max(0.25, base + jitter)), 4)

    def colors(self, op: _Op, count: int = 3) -> list[str]:
        raw = self.value(op, "colors", self.options.get("palette"))
        if isinstance(raw, (list, tuple)) and len(raw) >= 2:
            return [str(item) for item in raw[:4]]
        return ["accent", "accent2", "ink", "bg"][:count]

    # ------------------------------------------------------------ lowerers
    def lower(self, ops: tuple[_Op, ...]) -> None:
        for op in ops:
            self.lower_op(op)

    def lower_op(self, op: _Op) -> None:
        handler = getattr(self, f"_lower_{op.name}", None)
        if handler is None:  # pragma: no cover - guarded by parse()
            _fail(f"{op.path}.op", f"unsupported semantic operator {op.name!r}.")
        previous_op, previous_touched = self.current_op, self.touched
        self.current_op, self.touched = op, []
        try:
            handler(op)
            for child in op.children:
                self.lower_op(child)
            visible = self._visibility(op, {}, op.path)
            for identifier in dict.fromkeys(self.touched):
                self._hide(self.node(identifier), visible)
        finally:
            self.current_op, self.touched = previous_op, previous_touched

    def _lower_ground(self, op: _Op) -> None:
        self.effect("ground")
        props: dict[str, Any] = {
            "anchor": self.anchor_for(op),
            "scale": self.num(op, "scale", 0.25, 3.0, 1.0),
            "color": self.value(op, "color", self.value(op, "fill", "tint")),
            "density": self.value(op, "density", self.options.get("density", "medium")),
            "intensity": self.num(op, "intensity", 0.0, 1.0, 0.5),
        }
        if "opacity" in op.props:
            props["opacity"] = self.num(op, "opacity", 0.0, 1.0, 1.0)
        if "scene" in op.props:
            props["scene"] = _enum(op.props["scene"], _scene_names(), f"{op.path}.scene")
        if "variant" in op.props:
            props["variant"] = op.props["variant"]
        if "scene_stack" in op.props:
            props["scene_stack"] = self.check_scene_stack(
                op.props["scene_stack"], f"{op.path}.scene_stack")
        gradient = self.gradient_hint(op, kind="linear", count=3)
        if gradient is not None:
            props["gradient"] = gradient
        pattern = self.pattern_hint(op)
        if pattern is not None:
            props["pattern"] = pattern
        if isinstance(op.props.get("shadow"), dict):
            props["shadow"] = self.check_shadow(
                op.props["shadow"], f"{op.path}.shadow")
        kind = "shape" if any(key in props for key in
                              ("gradient", "pattern", "shadow")) else "environment"
        if kind == "shape":
            props.pop("scene", None)
            props.pop("scene_stack", None)
        self.emit(self.op_ids[op.path], kind, props, op.path)
    def _lower_scene(self, op: _Op) -> None:
        self.effect("scene")
        stack = (self.check_scene_stack(op.props["scene_stack"],
                                        f"{op.path}.scene_stack")
                 if "scene_stack" in op.props else None)
        name_key = ("scene" if ("scene" in op.props or "scene" in self.options)
                    else "name")
        name = self.value(op, name_key)
        if name is None and stack:
            name = stack[0]["scene"]
        if name is None:
            _fail(self._value_path(op, name_key), "'scene' requires a scene name.")
        props: dict[str, Any] = {
            "scene": _enum(name, _scene_names(), self._value_path(op, name_key)),
            "anchor": _enum(self.value(op, "anchor", "full_bleed"), _ANCHORS,
                            self._value_path(op, "anchor")),
            "scale": 1.0,
            "density": self.value(op, "density", self.options.get("density", "medium")),
            "intensity": self.num(op, "intensity", 0.0, 1.0, 0.6),
        }
        if "variant" in op.props:
            props["variant"] = op.props["variant"]
        if "grain" in op.props:
            props["grain"] = op.props["grain"]
        if "motion" in op.props:
            props["motion"] = op.props["motion"]
        if stack is not None:
            props["scene_stack"] = stack
        self.emit(self.op_ids[op.path], "environment", props, op.path)
        if self.boolean(op, "foreground", False) and len(self.program) < self.max_ops:
            ident = self._suffix_id(op, "fg")
            self.emit(ident, "illustration", {
                "scene": props["scene"], "anchor": "right", "scale": 1.05,
                "priority": 2, "variant": "hero",
            }, op.path)

    def _lower_hierarchy(self, op: _Op) -> None:
        self.effect("hierarchy")
        roles = self.role_list(op, minimum=1, maximum=6)
        ids = [self.text_role_id(role, f"{op.path}.roles[{index}]")
               for index, role in enumerate(roles)]
        used_bands: set[str] = set()
        for index, role in enumerate(roles):
            ir_role = self.role_aliases.get(role, self._fallback_role(role))
            band = _HIERARCHY_BANDS.get(ir_role)
            if band is None or band[0] in used_bands:
                band = next(
                    (item for item in _HIERARCHY_SPARE_BANDS
                     if item[0] not in used_bands),
                    ("center", 0.4, max(0.0, 6.0 - index)))
            anchor, scale, priority = band
            used_bands.add(anchor)
            self.emit_text(role, f"{op.path}.roles[{index}]", identifier=ids[index], extra={
                "anchor": anchor, "scale": scale, "priority": priority,
                "level": index,
            })
        if self.boolean(op, "links", True) and len(ids) > 1:
            for index in range(len(ids) - 1):
                self.emit(self._suffix_id(op, f"link{index + 1}"), "connector", {
                    "source": ids[index + 1], "target": ids[index],
                    "route": "elbow", "priority": 1,
                }, op.path)

    def _split_like(self, op: _Op, *, with_link: bool) -> None:
        roles = self.role_list(op, minimum=2, maximum=2)
        axis = _enum(self.value(op, "axis", "horizontal"),
                     frozenset({"horizontal", "vertical", "h", "v"}),
                     self._value_path(op, "axis"))
        vertical = axis in ("vertical", "v")
        anchors = ("top", "bottom") if vertical else ("left", "right")
        divider = self.boolean(op, "divider", True)
        link = with_link and self.boolean(op, "links", True)
        raw_colors = self.value(op, "colors")
        fills = (tuple(raw_colors[:2]) if isinstance(raw_colors, (list, tuple))
                 and len(raw_colors) >= 2 else ("tint", "tint2"))
        ids = [self.text_role_id(role, f"{op.path}.roles[{index}]")
               for index, role in enumerate(roles)]
        panel_scales = [self.scale_for(op, index, base=1.0) for index in range(2)]
        for index in range(2):
            if with_link or divider:
                panel_id = self._suffix_id(op, f"panel{index + 1}")
            else:
                panel_id = (self.op_ids[op.path] if index == 0 else
                            self._suffix_id(op, f"panel{index + 1}"))
            self.emit(panel_id, "shape", {
                "anchor": anchors[index],
                "scale": panel_scales[index],
                "priority": round(1.5 - index * 0.25, 3),
                "opacity": 0.32,
                "fill": fills[index % len(fills)],
                "label": f"{op.name} panel {index + 1}",
            }, op.path)
        if divider:
            divider_id = (self._suffix_id(op, "divider") if with_link else
                          self.op_ids[op.path])
            self.emit(divider_id, "shape", {
                "anchor": "center", "scale": 0.36, "opacity": 0.65,
                "fill": self.value(op, "fill", "accent"), "line": "accent",
                "label": "divider", "priority": 2.5,
            }, op.path)
        # Text is emitted after its panels so it renders above them.
        for index, role in enumerate(roles):
            self.emit_text(role, f"{op.path}.roles[{index}]", identifier=ids[index], extra={
                "anchor": anchors[index],
                "scale": round(panel_scales[index] * 0.9, 3),
                "priority": 8.0 - index,
            })
        if with_link:
            label = (_string(self.value(op, "label", "versus"),
                             self._value_path(op, "label"), limit=_MAX_NAME,
                             allow_empty=True) or "versus")
            self.emit(self._suffix_id(op, "label"), "text", {
                "role": self._free_text_role("label"), "content": label,
                "anchor": "center", "scale": 0.8, "priority": 7.5,
                "label": "versus",
            }, op.path, kind="text")
            if link:
                self.emit(self.op_ids[op.path], "connector", {
                    "source": ids[0], "target": ids[1], "route": "straight",
                    "arrow": "end", "label": label, "priority": 2.5,
                }, op.path)

    def _lower_split(self, op: _Op) -> None:
        self.effect("split")
        self._split_like(op, with_link=False)

    def _lower_compare(self, op: _Op) -> None:
        self.effect("compare")
        self._split_like(op, with_link=True)

    def _lower_grid(self, op: _Op) -> None:
        self.effect("grid")
        roles = self.role_list(op, minimum=1, maximum=6)
        count = len(roles)
        pools = {
            1: (("center",),),
            2: (("left", "right"), ("top", "bottom")),
            3: (("left", "center", "right"), ("top", "center", "bottom")),
        }
        pool = pools.get(count)
        if pool is None:
            pool = (("top", "left", "right", "bottom", "center"),)
        rng = self.rng(f"{op.path}.grid")
        anchors = pool[rng.randrange(len(pool))] if self.variation else pool[0]
        if "columns" in op.props or "columns" in self.options:
            columns = _whole(self.value(op, "columns", count),
                             self._value_path(op, "columns"), 1, 6)
        else:
            columns = count
        if 2 <= columns <= 4 and count > columns:
            anchors = ("top", "left", "right", "bottom")[:count]
        text_scales = [self.scale_for(op, index, base=0.95)
                       for index in range(count)]
        card_scales = [round(min(3.0, scale + 0.12), 3)
                       for scale in text_scales]
        fills = ("tint", "tint2", "bg_alt", "tint")
        # One bounded card per text cell, emitted behind its text.
        for index in range(count):
            card_id = (self.op_ids[op.path] if index == 0 else
                       self._suffix_id(op, f"card{index + 1}"))
            self.emit(card_id, "shape", {
                "anchor": anchors[index % len(anchors)],
                "scale": card_scales[index],
                "priority": round(max(0.0, 1.5 - index * 0.15), 3),
                "opacity": 0.26,
                "fill": fills[index % len(fills)],
                "label": f"grid card {index + 1}",
            }, op.path)
        for index, role in enumerate(roles):
            path = f"{op.path}.roles[{index}]"
            self.emit_text(role, path, identifier=self.text_role_id(role, path), extra={
                "anchor": anchors[index % len(anchors)],
                "scale": text_scales[index],
                "priority": round(max(0.0, 7.0 - index), 3),
            })

    def _lower_sequence(self, op: _Op) -> None:
        self.effect("sequence")
        roles = self.role_list(op, minimum=1, maximum=5)
        anchors = ("left", "center", "right", "top", "bottom")
        ids = []
        for index, role in enumerate(roles):
            path = f"{op.path}.roles[{index}]"
            ident = self.text_role_id(role, path)
            ids.append(ident)
            self.emit_text(role, path, identifier=ident, extra={
                "anchor": anchors[index % len(anchors)],
                "scale": self.scale_for(op, index, base=0.55),
                "priority": round(max(0.0, 8.0 - index), 3),
                "variant": "sequence",
            })
        route = _enum(self.value(op, "route", "elbow"), _ROUTES,
                      self._value_path(op, "route"))
        for index in range(len(ids) - 1):
            self.emit(self._suffix_id(op, f"step{index + 1}"), "connector", {
                "source": ids[index], "target": ids[index + 1],
                "route": route, "arrow": True, "priority": 2,
            }, op.path)

    def _lower_focus(self, op: _Op) -> None:
        self.effect("focus")
        target = self.ref_of(op)
        node = self.node(target)
        strength = self.num(op, "strength", 0.0, 1.0, 0.7)
        priority = round(6.0 + strength * 4.0, 3)
        scale = round(1.05 + strength * 0.45, 3)
        base_anchor = "center"
        base_scale = scale
        if node is not None:
            base_anchor = node["props"].get("anchor") or "center"
            node["props"]["priority"] = max(float(node["props"].get("priority", 0)), priority)
            node["props"]["scale"] = scale
            node["props"]["note"] = "focus"
            base_scale = scale
            self.touched.append(target)
        else:
            self.emit_text(self._role_key_from_id(target), f"{op.path}.target", extra={
                "anchor": base_anchor, "scale": scale, "priority": priority,
                "note": "focus",
            })
        if self.boolean(op, "halo", True):
            halo_scale = round(min(3.0, base_scale + 0.18 + strength * 0.12), 3)
            self.emit(self.op_ids[op.path], "shape", {
                "target": target, "anchor": base_anchor, "scale": halo_scale,
                "opacity": round(0.2 + strength * 0.18, 3),
                "fill": self.value(op, "fill", "accent"), "label": "focus halo",
                "priority": 1.0,
            }, op.path)

    def _lower_silence(self, op: _Op) -> None:
        self.effect("silence")
        rng = self.rng(f"{op.path}.silence")
        scale = round(0.7 + (rng.random() if self.variation else 0.5) * 0.2, 3)
        opacity = round(0.08 + (rng.random() if self.variation else 0.5) * 0.12, 3)
        self.emit(self.op_ids[op.path], "shape", {
            "anchor": self.anchor_for(op), "scale": scale,
            "opacity": opacity, "intensity": 0.15,
            "fill": self.value(op, "fill", "bg"), "label": "silence",
            "note": "negative space",
        }, op.path)

    def _lower_place(self, op: _Op) -> None:
        self.effect("place")
        target = self.ref_of(op)
        node = self.node(target)
        extra = {}
        if "anchor" in op.props:
            extra["anchor"] = _enum(op.props["anchor"], _ANCHORS, f"{op.path}.anchor")
        if "scale" in op.props:
            extra["scale"] = _number(op.props["scale"], f"{op.path}.scale", 0.25, 3.0)
        if "priority" in op.props:
            extra["priority"] = _number(op.props["priority"], f"{op.path}.priority", 0.0, 10.0)
        if not extra:
            extra["anchor"] = "center"
        if node is not None:
            node["props"].update(extra)
            node["props"]["note"] = "place"
            self.touched.append(target)
        else:
            role = self._role_key_from_id(target)
            self.emit_text(role, f"{op.path}.target", extra={**extra, "note": "place"})

    def _role_key_from_id(self, identifier: str) -> str:
        for role, role_id in self.role_ids.items():
            if role_id == identifier:
                return role
        return identifier

    def _lower_repeat(self, op: _Op) -> None:
        self.effect("repeat")
        count = _whole(self.value(op, "count", 3), self._value_path(op, "count"),
                       2, 6)
        source = self.ref_of(op, required=False)
        anchors = ("left", "center", "right", "top", "bottom", "full")
        if source and self.node(source):
            original = self.node(source)
            base_op = original["op"]
            base_props = {key: value for key, value in original["props"].items()
                          if key not in set(_REF_KEYS) | {"id", "note"}}
        else:
            roles = self.role_list(op, minimum=1, maximum=6)
            source = self.text_role_id(roles[0], f"{op.path}.roles[0]")
            base_op = "text"
            base_props = {"role": self.role_aliases.get(roles[0], "detail"),
                          "content": self.roles.get(roles[0], "")}
        for index in range(count):
            props = dict(base_props)
            props.update({
                "target": source,
                "anchor": anchors[index % len(anchors)],
                "scale": self.scale_for(op, index, base=0.9),
                "opacity": round(max(0.2, 0.85 - index * 0.15), 3),
                "priority": round(max(0.0, 6.0 - index), 3),
                "variant": "repeat",
                "label": f"repeat {index + 1}",
            })
            ident = (self.op_ids[op.path] if index == 0 else
                     self._suffix_id(op, f"r{index + 1}"))
            self.emit(ident, base_op if base_op != "chart" else "shape",
                      props, op.path, kind="text" if base_op == "text" else None)

    def _lower_annotate(self, op: _Op) -> None:
        self.effect("annotate")
        target_key = ("target" if ("target" in op.props or "target" in self.options)
                      else "roles")
        targets = self.value(op, target_key)
        base_path = self._value_path(op, target_key)
        if isinstance(targets, (list, tuple)):
            if len(targets) > self.max_annotations:
                _fail(base_path, f"annotate accepts at most {self.max_annotations} "
                                 f"targets; got {len(targets)}.")
            refs = [self.resolve_ref(item, f"{base_path}[{index}]")
                    for index, item in enumerate(targets)]
        elif targets is None:
            refs = [self.ref_of(op)]
        else:
            refs = [self.resolve_ref(targets, base_path)]
        content_key = ("content" if ("content" in op.props
                                     or "content" in self.options) else "text")
        content = self.value(op, content_key, "Annotation")
        content = _string(content, self._value_path(op, content_key),
                          limit=_MAX_CONTENT, allow_empty=True)
        side = self.value(op, "side")
        side = (_enum(side, frozenset({"left", "right", "top", "bottom"}),
                      self._value_path(op, "side")) if side is not None
                else "right")
        for index, target in enumerate(refs):
            props = {
                "target": target, "content": content, "side": side,
                "role": "annotation", "label": op.props.get("label", "annotation"),
                "marker": self.value(op, "marker", "dot"),
                "priority": self.num(op, "priority", 0.0, 10.0, 3.0),
            }
            if "pointer" in op.props:
                props["pointer"] = op.props["pointer"]
            ident = (self.op_ids[op.path] if len(refs) == 1 else
                     self._suffix_id(op, f"a{index + 1}"))
            self.emit(ident, "annotation", props, op.path, kind="annotation")

    def _lower_connect(self, op: _Op) -> None:
        self.effect("connect")
        source = self.ref_of(op, key="source")
        target = self.ref_of(op, key="target")
        route = _enum(self.value(op, "route", "elbow"), _ROUTES,
                      self._value_path(op, "route"))
        label = (_string(self.value(op, "label", "relation"),
                         self._value_path(op, "label"), limit=_MAX_NAME,
                         allow_empty=True) or "relation")
        props: dict[str, Any] = {
            "source": source, "target": target, "route": route,
            "arrow": self.check_arrow(self.value(op, "arrow", True),
                                      self._value_path(op, "arrow")),
            "priority": self.num(op, "priority", 0.0, 10.0, 2.0),
            "label": label,
        }
        if "color" in op.props:
            props["color"] = op.props["color"]
        if "line_width" in op.props:
            props["line_width"] = self.num(op, "line_width", 0.0, 20.0, 2.0)
        connector_id = self.emit(self.op_ids[op.path], "connector", props, op.path)
        if connector_id is not None:
            # The renderer keeps connector labels as alt text only; emit the
            # same label as an editable text node so it remains visible.
            self.emit(self._suffix_id(op, "label"), "text", {
                "role": self._free_text_role("label"), "content": label,
                "anchor": "center", "scale": 0.7, "priority": 3.0,
                "target": connector_id, "label": "connector label",
            }, op.path, kind="text")

    def _chart_data(self, op: _Op) -> tuple[list, list[dict]]:
        data_key = "data" if ("data" in op.props or "data" in self.options) else None
        raw = self.value(op, "data", self.options.get("data")) if data_key else None
        data_path = self._value_path(op, "data")
        if raw is not None and not isinstance(raw, (dict, list, tuple)):
            _fail(data_path, "chart data must be an object or a list of categories.")
        categories = op.props.get("categories")
        categories_path = op.prop_paths.get("categories", f"{op.path}.categories")
        series = op.props.get("series")
        series_path = op.prop_paths.get("series", f"{op.path}.series")
        if isinstance(raw, dict):
            if "categories" in raw:
                categories = raw["categories"]
                categories_path = f"{data_path}.categories"
            if "series" in raw:
                series = raw["series"]
                series_path = f"{data_path}.series"
        elif isinstance(raw, (list, tuple)):
            categories = list(raw)
            categories_path = data_path
        if categories is None:
            categories = list(self.roles) or ["A", "B", "C"]
        if series is None:
            rng = self.rng(f"{op.path}.series")
            series = [{"name": "values", "values": [
                rng.randint(1, 100) if self.variation else 50
                for _ in categories]}]
        categories = self.check_prop("categories", categories, categories_path)
        series = self.check_prop("series", series, series_path)
        return list(categories), list(series)

    def _lower_chart(self, op: _Op) -> None:
        self.effect("chart")
        categories, series = self._chart_data(op)
        chart_type = _enum(self.value(op, "chart_type", "column"), _chart_types(),
                           self._value_path(op, "chart_type"))
        title_key = ("title" if ("title" in op.props or "title" in self.options)
                     else "chart_title")
        title = _string(self.value(op, title_key, ""),
                        self._value_path(op, title_key),
                        limit=_MAX_STRING, allow_empty=True)
        props: dict[str, Any] = {
            "chart_type": chart_type,
            "categories": categories, "series": series,
            "anchor": self.anchor_for(op), "scale": self.num(op, "scale", 0.25, 3.0, 1.0),
            "title": title,
            "legend": self.boolean(op, "legend", len(series) > 1),
        }
        for key in ("value_suffix", "colors"):
            if key in op.props or key in self.options:
                props[key] = self.value(op, key)
        self.emit(self.op_ids[op.path], "chart", props, op.path)

    def _lower_frame(self, op: _Op) -> None:
        self.effect("frame")
        target = self.ref_of(op, required=False)
        node = self.node(target) if target else None
        props: dict[str, Any] = {
            "anchor": self.anchor_for(op), "scale": self.num(op, "scale", 0.25, 3.0, 1.02),
            "fill": self.value(op, "fill", "bg"), "line": self.value(op, "line", "accent"),
            "opacity": self.num(op, "opacity", 0.0, 1.0, 0.85),
            "radius": self.num(op, "radius", 0.0, 20.0, 4.0),
            "label": self.value(op, "label", "frame"),
        }
        if node:
            props["anchor"] = node["props"].get("anchor", "center")
            props["scale"] = round(min(3.0, float(node["props"].get("scale", 1.0)) + 0.08), 3)
            props["target"] = target
        gradient = self.gradient_hint(op, kind="linear", count=2)
        if gradient is not None:
            props["gradient"] = gradient
        if self.boolean(op, "shadow", False):
            props["shadow"] = {"blur": 8, "distance": 5, "angle": 45, "opacity": 0.3,
                               "color": "ink"}
        self.emit(self.op_ids[op.path], "shape", props, op.path)

    def _lower_bleed(self, op: _Op) -> None:
        self.effect("bleed")
        rng = self.rng(f"{op.path}.bleed")
        default_scale = round(1.2 + (rng.random() if self.variation else 0.5) * 0.35, 3)
        scale = self.num(op, "scale", 1.0, 3.0, default_scale) \
            if op.props.get("scale") is not None or "scale" in self.options \
            else default_scale
        props: dict[str, Any] = {
            "anchor": _enum(self.value(op, "anchor", "full_bleed"), _ANCHORS,
                            self._value_path(op, "anchor")),
            "scale": scale, "intensity": self.num(op, "intensity", 0.0, 1.0, 0.8),
            "priority": self.num(op, "priority", 0.0, 10.0, 1.0), "label": "bleed",
        }
        target = self.ref_of(op, required=False)
        if target:
            props["target"] = target
        image = self.value(op, "image")
        scene = self.value(op, "scene")
        gradient = self.gradient_hint(op, kind="radial", count=3)
        pattern = self.pattern_hint(op)
        if gradient is not None or pattern is not None:
            kind = "shape"
            if gradient is not None:
                props["gradient"] = gradient
            if pattern is not None:
                props["pattern"] = pattern
        elif image is not None:
            kind = "picture"
            props["image"] = self.check_prop("image", image,
                                             self._value_path(op, "image"))
            fit = _enum(self.value(op, "fit", "cover"),
                        frozenset({"cover", "contain", "stretch"}),
                        self._value_path(op, "fit"))
            props["fit"] = fit
        else:
            kind = "illustration"
            if scene is not None:
                props["scene"] = _enum(scene, _scene_names(),
                                       self._value_path(op, "scene"))
            if "clip" in op.props:
                props["clip"] = _enum(op.props["clip"], _CLIPS,
                                      f"{op.path}.clip")
        self.emit(self.op_ids[op.path], kind, props, op.path)

    def _lower_echo(self, op: _Op) -> None:
        self.effect("echo")
        count_key = "count" if ("count" in op.props or "count" in self.options) else "echoes"
        count = _whole(self.value(op, count_key, 2),
                       self._value_path(op, count_key), 2, 4)
        target = self.ref_of(op)
        node = self.node(target)
        preferred: str | None = None
        source_props = node["props"] if node is not None else {}
        source_anchor = source_props.get("anchor")
        if source_anchor not in _ANCHORS:
            source_anchor = "center"
        source_priority = self._echo_number(source_props.get("priority")) or 0.0
        source_scale = self._echo_number(source_props.get("scale")) or 1.0
        source_size = self._echo_number(source_props.get("size"))
        copied = _IR_PROPS["text"] - set(_REF_KEYS) - {
            "role", "note", "opacity", "priority", "color", "size", "anchor",
            "scale", "level", "layer", "variant", "label", "runs",
        }
        base: dict[str, Any] = {}
        if node is not None:
            preferred = source_props.get("role")
            base = {key: value for key, value in source_props.items()
                    if key in copied}
            content = source_props.get("content")
            if not isinstance(content, str) or not content:
                content = source_props.get("label") or self.roles.get(
                    self._role_key_from_id(target), "")
            base["content"] = content if isinstance(content, str) else ""
        else:
            role_key = self._role_key_from_id(target)
            preferred = self.role_aliases.get(role_key)
            base = {"content": self.roles.get(role_key, "")}
        scale_base = min(0.82, max(0.25, source_scale * 0.75))
        priority_base = min(2.0, max(0.0, source_priority - 1.0))
        used_anchors = {source_anchor}
        emitted: list[str] = []
        for index in range(count):
            anchor = self._echo_anchor(source_anchor, index, used_anchors)
            used_anchors.add(anchor)
            color = _enum(_ECHO_FADE_TOKENS_ORDER[index % len(_ECHO_FADE_TOKENS_ORDER)],
                          _palette_tokens(), f"{op.path}.color[{index + 1}]")
            size = _ECHO_SIZES[index % len(_ECHO_SIZES)]
            if source_size is not None:
                size = min(size, max(6.0, source_size - 1.0 - index * 0.5))
            props = dict(base)
            props["role"] = self._echo_text_role(preferred)
            props.update({
                "target": target, "variant": "echo", "anchor": anchor,
                "scale": round(max(0.25, scale_base - index * 0.07), 4),
                "size": round(size, 3),
                "opacity": round(max(0.2, 0.62 - index * 0.14), 3),
                "color": color,
                "priority": round(max(0.0, priority_base - index * 0.25), 3),
                "layer": "behind", "label": f"echo {index + 1}",
            })
            ident = (self.op_ids[op.path] if index == 0 else
                     self._suffix_id(op, f"e{index + 1}"))
            if self.emit(ident, "text", props, op.path, kind="text") is not None:
                emitted.append(ident)
        self._place_echoes_behind(target, emitted)

    def _lower_shadow(self, op: _Op) -> None:
        self.effect("shadow")
        target = self.ref_of(op)
        strength = self.num(op, "strength", 0.0, 1.0, 0.6)
        shadow = {
            "color": _string(self.value(op, "color", "ink"),
                             self._value_path(op, "color")),
            "opacity": self.num(op, "opacity", 0.0, 1.0, round(0.2 + strength * 0.25, 3)),
            "blur": self.num(op, "blur", 0.0, 24.0, round(2.0 + strength * 8.0, 3)),
            "distance": self.num(op, "distance", 0.0, 20.0, round(2.0 + strength * 5.0, 3)),
            "angle": self.num(op, "angle", 0.0, 360.0, 45.0),
        }
        raw_shadow = self.value(op, "shadow")
        if isinstance(raw_shadow, dict):
            shadow.update(self.check_shadow(raw_shadow,
                                            self._value_path(op, "shadow")))
        shadow = self.check_shadow(shadow, self._value_path(op, "shadow"))
        node = self.node(target)
        if node is not None and node["op"] == "shape":
            node["props"]["shadow"] = shadow
            node["props"]["note"] = "shadow"
            self.touched.append(target)
            return
        props: dict[str, Any] = {
            "target": target, "anchor": node["props"].get("anchor", "center") if node else "center",
            "scale": round(min(3.0, float(node["props"].get("scale", 1.0)) + 0.04)
                           if node else 1.04, 3),
            "opacity": 0.9, "fill": self.value(op, "fill", "bg"),
            "shadow": shadow, "label": "shadow",
        }
        self.emit(self.op_ids[op.path], "shape", props, op.path)

    def _lower_overprint(self, op: _Op) -> None:
        self.effect("overprint")
        rng = self.rng(f"{op.path}.overprint")
        mode_key = ("mode" if ("mode" in op.props or "mode" in self.options)
                    else "blend")
        kind = _enum(self.value(op, mode_key, "halftone"), _PATTERNS,
                     self._value_path(op, mode_key))
        props: dict[str, Any] = {
            "anchor": self.anchor_for(op), "scale": self.num(op, "scale", 0.25, 3.0, 1.03),
            "opacity": self.num(op, "opacity", 0.0, 1.0, 0.55),
            "pattern": {"kind": kind,
                        "density": round(0.35 + (rng.random()
                                                if self.variation else 0.5) * 0.35, 3),
                        "color": self.value(op, "color", "accent")},
            "label": "overprint",
        }
        pattern = self.pattern_hint(op)
        if pattern is not None:
            props["pattern"].update(pattern)
        target = self.ref_of(op, required=False)
        if target:
            props["target"] = target
            node = self.node(target)
            if node:
                props["anchor"] = node["props"].get("anchor", props["anchor"])
                props["scale"] = round(min(3.0, float(node["props"].get("scale", 1.0)) + 0.03), 3)
        gradient = self.gradient_hint(op, kind="linear", count=3)
        if gradient is not None:
            props["gradient"] = gradient
        self.emit(self.op_ids[op.path], "shape", props, op.path)

    def _lower_reflow(self, op: _Op) -> None:
        self.effect("reflow")
        targets: list[str] = []
        target_key = ("target" if ("target" in op.props or "target" in self.options)
                      else "roles")
        target_path = self._value_path(op, target_key)
        if target_key == "target":
            raw = self.value(op, "target")
            if isinstance(raw, (list, tuple)):
                targets = [self.resolve_ref(item, f"{target_path}[{index}]")
                           for index, item in enumerate(raw)]
            elif raw is not None:
                targets = [self.resolve_ref(raw, target_path)]
        else:
            roles = self.role_list(op, minimum=0, maximum=6)
            targets = [self.text_role_id(role, f"{op.path}.roles[{index}]")
                       for index, role in enumerate(roles)]
        if not targets:
            targets = [node["id"] for node in self.program if node["op"] == "text"]
        if len(targets) > 8:
            _fail(target_path, f"reflow accepts at most 8 targets; got {len(targets)}.")
        for index, target in enumerate(targets):
            node = self.node(target)
            if node is None:
                role = self._role_key_from_id(target)
                self.emit_text(role, f"{op.path}.target[{index}]", extra={
                    "anchor": "bottom", "scale": 0.45,
                    "variant": "reflow", "wrap": True, "note": "reflow"})
                continue
            node["props"]["anchor"] = "bottom"
            node["props"]["scale"] = min(
                0.55, max(0.25, self._echo_number(node["props"].get("scale")) or 0.45))
            node["props"]["variant"] = "reflow"
            node["props"]["align"] = node["props"].get("align", "left")
            node["props"]["wrap"] = True
            node["props"]["note"] = "reflow"
            self.touched.append(target)
            if "runs" in op.props:
                node["props"]["runs"] = self.check_prop(
                    "runs", op.props["runs"], f"{op.path}.runs")

    # ------------------------------------------------------------- primitives
    def _lower_primitive(self, op: _Op) -> None:
        ident = self.op_ids[op.path]
        props = {key: value for key, value in op.props.items()
                 if key != "id" and (key in _IR_PROPS[op.name]
                                     or key in _COMMON_PROPS
                                     or key in {"visible", "source"})}
        role_values: list[str] = []
        if op.name == "text" and ("roles" in op.props or "items" in op.props):
            role_values = self.role_list(op, minimum=0, maximum=1)
            if op.explicit_id is None and role_values:
                ident = self.text_role_id(role_values[0], op.path)
        if op.name == "text" and isinstance(props.get("role"), str):
            props["role"] = ROLE_ALIASES.get(props["role"].lower(), props["role"])
        if op.name == "text":
            if "content" not in props and role_values:
                props["content"] = self.roles.get(role_values[0], "")
            if "role" not in props and role_values:
                props["role"] = self.role_aliases.get(role_values[0], "detail")
        if op.name == "chart":
            categories, series = self._chart_data(op)
            props.setdefault("categories", categories)
            props.setdefault("series", series)
            props.setdefault("chart_type", "column")
            if "chart_title" in op.props and "title" not in props:
                props["title"] = op.props["chart_title"]
        if op.name == "annotation" and "target" not in props and self.role_ids:
            props["target"] = self.resolve_ref(
                list(self.role_ids.values())[0], f"{op.path}.target")
        self.emit(ident, op.name, props, op.path,
                  kind="text" if op.name == "text" else
                  "annotation" if op.name == "annotation" else None)


# Bind the primitive pass-through under each IR operator name.
for _primitive in PROGRAM_OPS_ORDER:
    if not hasattr(_Compiler, f"_lower_{_primitive}"):
        setattr(_Compiler, f"_lower_{_primitive}", _Compiler._lower_primitive)


# ------------------------------------------------------------------- finish
def _edges(program: list[dict]) -> dict[str, list[str]]:
    edges: dict[str, list[str]] = {node["id"]: [] for node in program}
    for node in program:
        for key in _REF_KEYS:
            value = node["props"].get(key)
            if isinstance(value, str) and value in edges:
                edges[node["id"]].append(value)
    return edges


def _depths(edges: dict[str, list[str]], path: str) -> dict[str, int]:
    state: dict[str, int] = {}
    depth: dict[str, int] = {}

    def visit(identifier: str) -> int:
        if state.get(identifier) == 1:
            _fail(f"{path}[{identifier!r}]",
                  f"reference cycle through {identifier!r}.")
        if state.get(identifier) == 2:
            return depth[identifier]
        state[identifier] = 1
        value = 0
        for target in edges[identifier]:
            value = max(value, 1 + visit(target))
        state[identifier] = 2
        depth[identifier] = value
        return value

    for identifier in edges:
        visit(identifier)
    return depth


def compile_layout(layout: Any, roles: Any = None, options: Any = None,
                   seed: Any = 0) -> dict:
    """Lower a semantic layout into a flat, bounded Visual IR program.

    The caller's inputs are never mutated.  The result is JSON-safe and has
    exactly two keys: ``program`` (IR nodes) and ``metadata`` (paths, counts,
    resolved roles and the deterministic seed).
    """
    compiler = _Compiler()
    compiler.normalize_seed(seed)
    compiler.normalize_options(options)
    compiler.normalize_roles(roles)
    ops = compiler.parse(layout)
    compiler.prepare(ops)
    compiler.lower(ops)

    # Drop refs to nodes skipped by a budget, then bound DAG depth.
    for node in compiler.program:
        for key in _REF_KEYS:
            value = node["props"].get(key)
            if isinstance(value, str) and value in compiler.dropped:
                node["props"].pop(key)
                compiler.note(f"dropped {key!r} reference to {value!r} "
                              f"from {node['id']!r}.")
    program = compiler.program[:compiler.max_ops]
    if len(compiler.program) > len(program):
        for node in compiler.program[len(program):]:
            compiler.dropped.add(node["id"])
        compiler.note(f"trimmed program to {len(program)} nodes.")
    for node in program:
        for key in _REF_KEYS:
            value = node["props"].get(key)
            if isinstance(value, str) and value in compiler.dropped:
                node["props"].pop(key)
    edges = _edges(program)
    depth = _depths(edges, "layout.program")
    guard = 0
    while depth and max(depth.values()) > compiler.max_depth and guard < 64:
        deepest = sorted(depth, key=lambda ident: (-depth[ident], ident))[0]
        targets = edges[deepest]
        if not targets:
            break
        target = targets[0]
        edges[deepest].remove(target)
        node = next(item for item in program if item["id"] == deepest)
        for key in _REF_KEYS:
            if node["props"].get(key) == target:
                node["props"].pop(key)
                break
        compiler.note(f"shortened reference {deepest!r} -> {target!r} "
                      f"to enforce depth {compiler.max_depth}.")
        depth = _depths(edges, "layout.program")
        guard += 1
    depth = _depths(edges, "layout.program")

    texts = sum(1 for node in program if node["op"] == "text")
    annotations = sum(1 for node in program if node["op"] == "annotation")
    if texts > compiler.max_texts or annotations > compiler.max_annotations:
        _fail("layout", "compiler exceeded its text or annotation budget.")
    for node in program:
        if not _ID_RE.fullmatch(node["id"]):
            _fail(f"{compiler.sources[node['id']]}.id", "invalid node ID.")
        for key in node["props"]:
            if key in _COORD_KEYS:
                _fail(f"{compiler.sources[node['id']]}.props.{key}",
                      "arbitrary coordinates are not allowed.")

    metadata = {
        "seed": compiler.seed,
        "operators": [op.name for op in ops],
        "counts": {
            "program": len(program), "texts": texts,
            "annotations": annotations, "connectors": sum(
                1 for node in program if node["op"] == "connector"),
        },
        "depth": max(depth.values()) if depth else 0,
        "role_ids": dict(sorted(compiler.role_ids.items())),
        "role_aliases": dict(sorted(compiler.role_aliases.items())),
        "sources": dict(sorted(compiler.sources.items())),
        "effects": sorted(compiler.effects),
        "notes": list(compiler.notes),
    }
    return {"program": program, "metadata": metadata}
