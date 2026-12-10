"""Deterministic, offline validation for Deckwright JSON specs.

``preflight_spec`` catches schema, catalog, motion and chart-data mistakes
without creating a presentation, fetching images or touching the network. It
is intentionally a static check: rendered fit, contrast and exact animation
shape targets still require ``build_from_spec`` followed by ``audit_deck``.
"""

from __future__ import annotations

import json
import copy
import re

from .chart_validation import validate_chart_data
from .charts import ChartError
from .motion import normalize_animation, normalize_transition
from .diagrams import LAYOUTS
from . import maps as maps_mod
from .spec import SLIDE_TYPES, _ALIASES, _TOP_KEYS
from .styles import DEFAULT_STYLE, STYLES, customize_style, get_style
from .theme import DEFAULT_THEME, THEMES, get_theme

_MAX_NODES = 50_000
_MAX_DEPTH = 40
_MAX_VALUES = 10_000
_IMAGE_SOURCES = ("wikimedia", "pexels", "local")


class _Checker:
    def __init__(self) -> None:
        self.issues: list[dict] = []
        self.warnings: list[dict] = []

    def add(self, path: str, message: str, *, slide=None, valid=None,
            warning: bool = False) -> None:
        row = {"slide": slide, "path": path, "message": message}
        if valid is not None:
            row["valid"] = list(valid)
        (self.warnings if warning else self.issues).append(row)

    def text(self, value, path: str, *, slide=None, required: bool = False) -> bool:
        if not isinstance(value, str):
            self.add(path, "must be a string.", slide=slide)
            return False
        if required and not value.strip():
            self.add(path, "must be a non-empty string.", slide=slide)
            return False
        return True

    def sequence(self, value, path: str, *, slide=None, minimum=0,
                 maximum=_MAX_VALUES) -> bool:
        if not isinstance(value, (list, tuple)):
            self.add(path, "must be a list.", slide=slide)
            return False
        if not minimum <= len(value) <= maximum:
            self.add(path, f"must contain {minimum}-{maximum} items; got {len(value)}.",
                     slide=slide)
            return False
        return True

def _bounded_tree(check: _Checker, value) -> bool:
    """Reject cyclic/pathological containers before validating their fields."""
    stack = [(value, 0, False)]
    active: set[int] = set()
    nodes = 0
    while stack:
        node, depth, leaving = stack.pop()
        if leaving:
            active.discard(id(node))
            continue
        nodes += 1
        if nodes > _MAX_NODES or depth > _MAX_DEPTH:
            check.add("$", f"spec is too large or deeply nested to preflight safely "
                           f"(limit {_MAX_NODES} containers, depth {_MAX_DEPTH}).")
            return False
        if isinstance(node, dict):
            if id(node) in active:
                check.add("$", "spec contains a cyclic object; JSON cannot contain cycles.")
                return False
            active.add(id(node))
            stack.append((node, depth, True))
            stack.extend((child, depth + 1, False) for child in node.values())
        elif isinstance(node, (list, tuple)):
            if id(node) in active:
                check.add("$", "spec contains a cyclic list; JSON cannot contain cycles.")
                return False
            active.add(id(node))
            stack.append((node, depth, True))
            stack.extend((child, depth + 1, False) for child in node)
    return True


def _items(check: _Checker, value, path: str, slide: int) -> None:
    if isinstance(value, str):
        return
    if not check.sequence(value, path, slide=slide):
        return
    if len(value) > 6:
        check.add(path, "more than six items usually hurts readability; split the slide.",
                  slide=slide, warning=True)
    for i, item in enumerate(value):
        item_path = f"{path}[{i}]"
        if isinstance(item, str):
            continue
        if isinstance(item, (list, tuple)) and len(item) == 2:
            check.text(item[0], item_path + "[0]", slide=slide, required=True)
            if isinstance(item[1], bool) or not isinstance(item[1], int) or item[1] not in (0, 1):
                check.add(item_path + "[1]", "bullet level must be 0 or 1.", slide=slide)
            continue
        check.add(item_path, "item must be a string or [string, 0|1].", slide=slide)


def _image(check: _Checker, value, path: str, slide: int) -> None:
    if isinstance(value, str):
        if not value.strip():
            check.add(path, "image path/query cannot be empty.", slide=slide)
        return
    if not isinstance(value, dict):
        check.add(path, "image must be a path string or an image-spec object.", slide=slide)
        return
    sources = [key for key in ("path", "url", "query") if key in value]
    if len(sources) != 1:
        check.add(path, "image object needs exactly one of 'path', 'url' or 'query'.",
                  slide=slide, valid=("path", "url", "query"))
        return
    check.text(value[sources[0]], path + "." + sources[0], slide=slide, required=True)
    if "source" in value:
        source = value["source"]
        if not isinstance(source, str) or source.lower() not in _IMAGE_SOURCES:
            check.add(path + ".source", "unknown image source.", slide=slide,
                      valid=_IMAGE_SOURCES)
    if "pick" in value and (isinstance(value["pick"], bool)
                            or not isinstance(value["pick"], int) or value["pick"] < 0):
        check.add(path + ".pick", "pick must be a non-negative 0-based integer.", slide=slide)
    if "folder" in value:
        check.text(value["folder"], path + ".folder", slide=slide)
    if "fallback" in value and value["fallback"] != "placeholder":
        check.add(path + ".fallback", "only the 'placeholder' fallback is supported.",
                  slide=slide, valid=("placeholder",))
    for key in ("alt", "caption"):
        if key in value:
            check.text(value[key], path + "." + key, slide=slide)


def _chart(check: _Checker, spec: dict, slide: int) -> None:
    try:
        validate_chart_data(spec.get("chart_type"), spec.get("categories"),
                            spec.get("series"))
    except ChartError as exc:
        path = f"slides[{slide}].{getattr(exc, 'validation_path', 'chart')}"
        check.add(path, str(exc), slide=slide)
def _visual_dependencies():
    """Load the visual validators only for visual slides; never edit them."""
    try:
        from .concepts import validate_concept
        from .visual_ir import VisualError, normalize_visual_spec
    except ImportError as exc:
        return None, f"missing visual validation dependency: {exc}"
    return (normalize_visual_spec, VisualError, validate_concept), None


def _visual_issue_path(exc, index: int) -> str:
    """Map a validator's relative key path onto the slide's spec path."""
    raw = (getattr(exc, "validation_path", None)
           or getattr(exc, "path", None) or getattr(exc, "key", None))
    if not isinstance(raw, str) or not raw.strip() or raw.strip() in (".", "$"):
        return f"slides[{index}]"
    raw = raw.strip()
    if raw.startswith("slides["):
        return raw
    if raw == "spec":
        return f"slides[{index}]"
    raw = raw.lstrip("$").lstrip(".")
    # The IR calls program nodes "nodes"; the slide schema calls the key
    # "program", so report the key the spec author actually wrote.
    if raw == "nodes" or raw.startswith("nodes["):
        raw = "program" + raw[len("nodes"):]
    return f"slides[{index}].{raw}" if raw else f"slides[{index}]"


def _layout_issue_path(exc, index: int) -> str:
    """Map composition/IR paths from a lowered layout onto the slide spec."""
    raw = (getattr(exc, "validation_path", None)
           or getattr(exc, "path", None) or getattr(exc, "key", None))
    if not isinstance(raw, str) or not raw.strip() or raw.strip() in (".", "$"):
        return f"slides[{index}].layout"
    raw = raw.strip()
    if raw.startswith("slides["):
        return raw
    if raw in ("roles", "options", "seed") or raw.startswith(
            ("roles.", "roles[", "options.", "options[", "seed.")):
        return f"slides[{index}].{raw}"
    if raw == "spec":
        return f"slides[{index}].layout"
    if raw == "nodes" or raw.startswith("nodes["):
        # The visual IR calls lowered program nodes "nodes"; point at the
        # layout that produced them.
        return f"slides[{index}].layout.program{raw[len('nodes'):]}"
    if raw == "layout" or raw.startswith(("layout.", "layout[")):
        return f"slides[{index}].{raw}"
    return f"slides[{index}].layout.{raw}"

def _concept_issue_path(exc, index: int) -> str:
    """Concept errors name their key inside the message, not in an attribute."""
    text = str(exc)
    matched = re.search(r"\broles\.([A-Za-z0-9_.:-]+)", text)
    if matched:
        return f"slides[{index}].roles.{matched.group(1).rstrip('.')}"
    if "Unknown role" in text or "requires role" in text:
        return f"slides[{index}].roles"
    if "Unknown option" in text:
        return f"slides[{index}].options"
    return f"slides[{index}].concept"


def _visual_valid(exc):
    """Expose the validator's valid choices in the structured report."""
    valid = getattr(exc, "valid", None)
    if valid is not None:
        if isinstance(valid, str):
            return [valid]
        try:
            return [str(item) for item in valid]
        except TypeError:
            return [str(valid)]
    matched = re.search(r"Valid(?:\s+(?:roles|options|concepts|ops|keys|chart types))?:"
                        r"\s*([^.]+)", str(exc))
    if not matched:
        return None
    items = [item.strip().strip("'\"[]") for item in matched.group(1).split(",")]
    return [item for item in items if item] or None


def _add_issue(check: _Checker, path: str, message: str, index: int, *, valid=None):
    """Keep one issue per exact key/message, so two validators don't double-report."""
    message = str(message)
    if any(row["path"] == path and row["message"] == message
           for row in check.issues):
        return
    check.add(path, message, slide=index, valid=valid)


def _call_concept_validator(validate_concept, payload: dict):
    """Call ``validate_concept`` with the arguments it actually declares."""
    concept = payload.get("concept")
    attempts = (((concept,), {"roles": payload.get("roles"),
                              "options": payload.get("options")}),
                ((concept, payload.get("roles"), payload.get("options")), {}),
                ((payload,), {}))
    last = None
    for args, kwargs in attempts:
        try:
            return None, validate_concept(*args, **kwargs)
        except (ValueError, TypeError, KeyError, AttributeError) as exc:
            last = exc
            text = str(exc)
            if isinstance(exc, TypeError) and any(
                    token in text for token in ("unexpected keyword",
                                                "positional argument",
                                                "required argument")):
                continue
            return exc, None
    return last, None


def _normalize_visual(normalize_visual_spec, payload: dict):
    """Support the keyword IR contract and a dict-shaped collaborator."""
    kwargs = {key: payload.get(key) for key in
              ("concept", "roles", "options", "program", "seed")}
    try:
        return normalize_visual_spec(**kwargs)
    except TypeError as exc:
        text = str(exc)
        if "unexpected keyword" in text or "positional argument" in text:
            return normalize_visual_spec(payload)
        raise


def _visual_layout(check: _Checker, payload: dict, index: int,
                   normalize_visual_spec, VisualError) -> None:
    """Lower a semantic layout to a program, then run the normal IR checks."""
    path = f"slides[{index}].layout"
    try:
        from .composition import CompositionError, compile_layout
    except ImportError as exc:
        check.add(path, "cannot validate a layout slide offline: "
                  f"deckwright.composition is required: {exc}.", slide=index)
        return
    try:
        compiled = compile_layout(payload.get("layout"), payload.get("roles"),
                                  payload.get("options"), payload.get("seed", 0))
    except CompositionError as exc:
        _add_issue(check, _layout_issue_path(exc, index), str(exc), index,
                   valid=_visual_valid(exc))
        return
    except (ValueError, TypeError, KeyError, AttributeError, IndexError,
            RecursionError) as exc:
        _add_issue(check, path, f"invalid layout: {exc}", index)
        return
    # The compiler has already validated roles, options and seed; validate
    # its emitted program through the same IR path an explicit program uses.
    try:
        _normalize_visual(normalize_visual_spec, {
            "program": compiled["program"],
            "roles": payload.get("roles"),
            "options": payload.get("options"),
            "seed": payload.get("seed", 0),
        })
    except VisualError as exc:
        _add_issue(check, _layout_issue_path(exc, index), str(exc), index,
                   valid=_visual_valid(exc))
    except (ValueError, TypeError, KeyError, AttributeError, IndexError) as exc:
        _add_issue(check, path, f"invalid layout program: {exc}", index)


def _visual(check: _Checker, spec: dict, index: int) -> None:
    """Validate a concept/program/layout slide offline, without mutating it."""
    path = f"slides[{index}]"
    deps, reason = _visual_dependencies()
    if deps is None:
        check.add(path + ".visual",
                  "cannot validate a visual slide offline: " + reason +
                  "; deckwright.visual_ir and deckwright.concepts are required.",
                  slide=index)
        return
    normalize_visual_spec, VisualError, validate_concept = deps
    payload = copy.deepcopy(spec)
    intents = {key: payload.get(key) not in (None, "", [], {})
               for key in ("concept", "program", "layout")}
    if sum(intents.values()) != 1:
        flags = ", ".join(f"{key}={value}" for key, value in intents.items())
        _add_issue(check, path,
                   "visual needs exactly one of 'concept', 'program' or "
                   f"'layout'; got {flags}.", index,
                   valid=("concept", "program", "layout"))
    if intents["layout"]:
        _visual_layout(check, payload, index, normalize_visual_spec, VisualError)
        return
    has_concept, has_program = intents["concept"], intents["program"]
    normalized = None
    try:
        normalized = _normalize_visual(normalize_visual_spec, payload)
    except VisualError as exc:
        detailed = None
        if has_concept and (getattr(exc, "validation_path", None) == "concept"
                            or "validate_concept" in str(exc)):
            detailed, _ = _call_concept_validator(validate_concept, payload)
        if detailed is not None:
            _add_issue(check, _concept_issue_path(detailed, index), str(detailed),
                       index, valid=_visual_valid(detailed))
        else:
            _add_issue(check, _visual_issue_path(exc, index), str(exc), index,
                       valid=_visual_valid(exc))
    except (ValueError, TypeError, KeyError, AttributeError, IndexError) as exc:
        _add_issue(check, path + ".visual", f"invalid visual spec: {exc}", index)
    else:
        if has_concept:
            error, _ = _call_concept_validator(validate_concept, payload)
            if error is not None:
                _add_issue(check, _concept_issue_path(error, index), str(error),
                           index, valid=_visual_valid(error))


def _slide(check: _Checker, spec, index: int, deck_style: str) -> None:
    path = f"slides[{index}]"
    if not isinstance(spec, dict):
        check.add(path, "slide must be an object.", slide=index)
        return
    raw_kind = spec.get("type", "")
    kind = str(raw_kind).strip().lower()
    kind = _ALIASES.get(kind, kind)
    if kind not in SLIDE_TYPES:
        check.add(path + ".type", "unknown slide type.", slide=index,
                  valid=sorted(SLIDE_TYPES))
        return
    schema = SLIDE_TYPES[kind]
    missing = [key for key in schema["required"] if key not in spec or spec[key] in (None, "")]
    if missing:
        check.add(path, f"missing required key(s): {missing}.", slide=index,
                  valid=schema["required"])
    extra = set(spec) - set(schema["required"]) - set(schema["optional"]) - {"type"}
    if extra:
        check.add(path, f"unknown slide keys ignored by the builder: {sorted(extra, key=str)}.",
                  slide=index, valid=sorted(set(schema["required"]) | set(schema["optional"]) | {"type"}),
                  warning=True)
    if "note" in spec:
        check.text(spec["note"], path + ".note", slide=index)

    base = deck_style
    if spec.get("style") is not None:
        try:
            base = get_style(spec["style"]).name
        except (ValueError, TypeError) as exc:
            check.add(path + ".style", str(exc), slide=index, valid=sorted(STYLES))
    if "style_options" in spec:
        try:
            customize_style(base, spec["style_options"])
        except (ValueError, TypeError) as exc:
            check.add(path + ".style_options", str(exc), slide=index)
    if spec.get("theme") is not None:
        try:
            get_theme(spec["theme"])
        except (ValueError, TypeError, AttributeError) as exc:
            check.add(path + ".theme", str(exc), slide=index, valid=sorted(THEMES))
    for key, normalizer in (("transition", normalize_transition),
                            ("animation", normalize_animation)):
        if key in spec:
            try:
                normalizer(spec[key])
            except (ValueError, TypeError) as exc:
                check.add(path + "." + key, str(exc), slide=index)

    for key in ("title", "subtitle", "kicker", "text", "attribution",
                "caption", "detail", "value_suffix"):
        if key in spec:
            check.text(spec[key], path + "." + key, slide=index,
                       required=key in schema["required"])
    if "image" in spec:
        _image(check, spec["image"], path + ".image", index)
    if "image_style" in spec and spec["image_style"] not in ("side", "full"):
        check.add(path + ".image_style", "must be 'side' or 'full'.", slide=index,
                  valid=("side", "full"))
    if "image_side" in spec and spec["image_side"] not in ("left", "right"):
        check.add(path + ".image_side", "must be 'left' or 'right'.", slide=index,
                  valid=("left", "right"))
    if "credit" in spec and type(spec["credit"]) is not bool:
        check.add(path + ".credit", "must be true or false.", slide=index)

    if kind == "bullets":
        _items(check, spec.get("bullets"), path + ".bullets", index)
    elif kind == "split":
        _items(check, spec.get("body"), path + ".body", index)
    elif kind == "gallery":
        images = spec.get("images")
        if check.sequence(images, path + ".images", slide=index, minimum=1, maximum=4):
            for i, image in enumerate(images):
                _image(check, image, f"{path}.images[{i}]", index)
        if spec.get("captions") is not None and check.sequence(
                spec["captions"], path + ".captions", slide=index):
            for i, caption in enumerate(spec["captions"]):
                check.text(caption, f"{path}.captions[{i}]", slide=index)
    elif kind == "kpi":
        kpis = spec.get("kpis")
        if check.sequence(kpis, path + ".kpis", slide=index, minimum=1, maximum=4):
            for i, kpi in enumerate(kpis):
                kp = f"{path}.kpis[{i}]"
                if not isinstance(kpi, dict) or "value" not in kpi:
                    check.add(kp, "KPI needs an object with 'value'.", slide=index)
    elif kind == "chart":
        _chart(check, spec, index)
        if spec.get("takeaways") is not None and check.sequence(
                spec["takeaways"], path + ".takeaways", slide=index):
            for i, takeaway in enumerate(spec["takeaways"]):
                check.text(takeaway, f"{path}.takeaways[{i}]", slide=index)
        if spec.get("legend") is not None and type(spec["legend"]) is not bool:
            check.add(path + ".legend", "must be true or false.", slide=index)
    elif kind == "cards":
        cards = spec.get("cards")
        if check.sequence(cards, path + ".cards", slide=index, minimum=2, maximum=3):
            for i, card in enumerate(cards):
                cp = f"{path}.cards[{i}]"
                if not isinstance(card, dict) or "title" not in card:
                    check.add(cp, "card needs an object with 'title'.", slide=index)
                    continue
                check.text(card["title"], cp + ".title", slide=index, required=True)
                _items(check, card.get("items", []), cp + ".items", index)
    elif kind == "comparison":
        for side in ("left", "right"):
            value = spec.get(side)
            sp = f"{path}.{side}"
            if not isinstance(value, dict) or "title" not in value:
                check.add(sp, "comparison side needs an object with 'title'.", slide=index)
                continue
            check.text(value["title"], sp + ".title", slide=index, required=True)
            _items(check, value.get("items", []), sp + ".items", index)
    elif kind == "table":
        headers, rows = spec.get("headers"), spec.get("rows")
        if check.sequence(headers, path + ".headers", slide=index, minimum=1):
            if check.sequence(rows, path + ".rows", slide=index, minimum=1, maximum=24):
                for i, row in enumerate(rows):
                    rp = f"{path}.rows[{i}]"
                    if not check.sequence(row, rp, slide=index):
                        continue
                    if len(row) != len(headers):
                        check.add(rp, f"row needs exactly {len(headers)} cells.", slide=index)
    elif kind == "timeline":
        milestones = spec.get("milestones")
        if check.sequence(milestones, path + ".milestones", slide=index, minimum=2, maximum=6):
            for i, milestone in enumerate(milestones):
                mp = f"{path}.milestones[{i}]"
                if not isinstance(milestone, dict) or "label" not in milestone:
                    check.add(mp, "milestone needs an object with 'label'.", slide=index)
                    continue
                check.text(milestone["label"], mp + ".label", slide=index, required=True)
                if "date" in milestone:
                    check.text(milestone["date"], mp + ".date", slide=index)
    elif kind == "process":
        if spec.get("layout") is not None and str(spec["layout"]).strip().lower() not in LAYOUTS:
            check.add(path + ".layout", "unknown process layout.", slide=index,
                      valid=LAYOUTS)
        steps = spec.get("steps")
        if check.sequence(steps, path + ".steps", slide=index, minimum=2, maximum=8):
            for i, step in enumerate(steps):
                sp = f"{path}.steps[{i}]"
                if isinstance(step, str):
                    check.text(step, sp, slide=index, required=True)
                elif isinstance(step, dict):
                    check.text(step.get("label"), sp + ".label", slide=index, required=True)
                    if "detail" in step:
                        check.text(step["detail"], sp + ".detail", slide=index)
                else:
                    check.add(sp, "step must be a string or object with 'label'.", slide=index)
    elif kind == "map":
        try:
            maps_mod.expand_selection(spec.get("countries"), spec.get("regions"),
                                      path="countries")
        except maps_mod.MapError as exc:
            check.add(path + ".selection", str(exc), slide=index)
        keys = ("projection", "camera", "zoom", "highlight_mode", "highlight_color",
                "land_color", "ocean_color", "border_color", "duration_ms",
                "advance_on_click", "show_labels")
        try:
            maps_mod.normalize_map_options({key: spec[key] for key in keys if key in spec})
        except maps_mod.MapError as exc:
            check.add(path + ".options", str(exc), slide=index)
        for key in ("subtitle", "note"):
            if key in spec:
                check.text(spec[key], path + "." + key, slide=index)
    elif kind == "visual":
        _visual(check, spec, index)

def preflight_spec(spec: dict | str) -> dict:
    """Validate a spec without building, network access, file writes or mutation."""
    check = _Checker()
    if isinstance(spec, str):
        if len(spec) > 4_000_000:
            check.add("$", "spec_json exceeds the 4,000,000-character preflight limit.")
            spec = None
        else:
            try:
                spec = json.loads(spec)
            except (json.JSONDecodeError, RecursionError) as exc:
                check.add("$", f"spec_json is not valid JSON: {exc}")
                spec = None
    if not isinstance(spec, dict):
        if not check.issues:
            check.add("$", f"spec must be a JSON object, got {type(spec).__name__}.")
        return {"ok": False, "issues": check.issues, "warnings": check.warnings,
                "slides": 0, "theme": DEFAULT_THEME, "style": DEFAULT_STYLE,
                "counts": {"error": len(check.issues), "warning": len(check.warnings)},
                "not_checked": ["image availability", "exact animation targets",
                                "rendered fit and contrast"]}
    if not _bounded_tree(check, spec):
        spec = {}

    theme_name, style_name = DEFAULT_THEME, DEFAULT_STYLE
    raw_theme = spec.get("theme")
    if raw_theme is not None and not isinstance(raw_theme, str):
        check.add("theme", "theme must be a string.", valid=sorted(THEMES))
    else:
        try:
            theme_name = get_theme(raw_theme).name
        except ValueError as exc:
            check.add("theme", str(exc), valid=sorted(THEMES))
    try:
        style_name = get_style(spec.get("style") or get_theme(theme_name).default_style).name
    except (ValueError, TypeError) as exc:
        check.add("style", str(exc), valid=sorted(STYLES))
    if "style_options" in spec:
        try:
            customize_style(style_name, spec["style_options"])
        except (ValueError, TypeError) as exc:
            check.add("style_options", str(exc))
    if spec.get("widescreen", True) is not True:
        check.add("widescreen", "layout engine is 16:9 only; remove the key or set it true.",
                  valid=(True,))
    for key in ("title", "author", "footer", "language"):
        if key in spec:
            check.text(spec[key], key)
    unknown = set(spec) - _TOP_KEYS
    if unknown:
        check.add("$", f"unknown top-level keys ignored by the builder: {sorted(unknown, key=str)}.",
                  valid=sorted(_TOP_KEYS), warning=True)
    for key, normalizer in (("transition", normalize_transition),
                            ("animation", normalize_animation)):
        if key in spec:
            try:
                normalizer(spec[key])
            except (ValueError, TypeError) as exc:
                check.add(key, str(exc))

    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        check.add("slides", "must be a non-empty list of slide objects.")
        slides = []
    for index, slide in enumerate(slides):
        _slide(check, slide, index, style_name)

    return {
        "ok": not check.issues,
        "issues": check.issues,
        "warnings": check.warnings,
        "slides": len(slides),
        "theme": theme_name,
        "style": style_name,
        "counts": {"error": len(check.issues), "warning": len(check.warnings)},
        "not_checked": ["image availability", "exact animation targets",
                        "rendered fit and contrast"],
    }
