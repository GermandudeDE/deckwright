"""Named visual concepts and a deterministic, catalog-backed concept advisor.

The registry is intentionally small and explicit: every concept names the
content roles it needs, the visual operators it may use, the options a caller
may tune, and the live Deckwright styles/themes it suits.  Validation is strict
and normalization is fresh: caller dictionaries are never mutated and no
concept reuses a mutable default.  Advice is derived only from bounded keyword
cues and the live style/theme/slide-type catalogs -- no randomness or network.
"""

from __future__ import annotations

import copy
import math
import re
from dataclasses import dataclass

from .chart_validation import ChartError, validate_chart_data
from .charts import CHART_TYPES
from .spec import SLIDE_TYPES
from .styles import DEFAULT_STYLE, STYLES, style_catalog
from .theme import theme_catalog

__all__ = [
    "ConceptError", "VisualConcept", "CONCEPTS", "get_concept",
    "concept_catalog", "validate_concept", "concept_advisor",
]


class ConceptError(ValueError):
    """Raised with an actionable message when a concept request is invalid."""


@dataclass(frozen=True)
class VisualConcept:
    """Immutable description of one reusable visual treatment."""

    name: str
    description: str
    required_roles: tuple[str, ...]
    optional_roles: tuple[str, ...]
    role_types: dict[str, str]
    default_options: dict
    option_schema: dict
    operators: tuple[str, ...]
    reference_slides: tuple[str, ...]
    tags: tuple[str, ...]
    suggested_styles: tuple[str, ...]


_TEXT_LIMIT = 240
_SHORT_LIMIT = 48
_LIST_LIMIT = 24
_ANNOTATION_LIMIT = 16
_STOP_LIMIT = 16
_TRANSCRIPT_LIMIT = 24
_SERIES_LIMIT = 12
_CHART_MAX_VALUES = 10_000  # mirrors deckwright.chart_validation limits
_CHART_MAX_CELLS = 4_096
_STOP_WORDS = {
    "a", "an", "and", "are", "for", "from", "in", "into", "is", "of", "on",
    "or", "the", "to", "with", "deck", "presentation", "slide", "slides",
    "talk", "make", "show", "use", "want", "need", "give",
}
_ROLE_TYPES = frozenset({
    "text", "text_list", "annotations", "stops", "items", "chart",
    "transcript", "branch",
})


def _sorted_keys(values):
    """Sort caller-supplied keys without mixing types in a comparison."""
    return sorted(values, key=lambda value: str(value))



# ---------------------------------------------------------------------------
# Option schema helpers: all emitted values are JSON-safe and bounded.
# ---------------------------------------------------------------------------

def _choice(default, allowed, description=""):
    return {"type": "choice", "default": default, "allowed": list(allowed),
            "description": description}


def _number(default, minimum, maximum, description=""):
    return {"type": "number", "default": default, "min": minimum,
            "max": maximum, "description": description}


def _integer(default, minimum, maximum, description=""):
    return {"type": "integer", "default": default, "min": minimum,
            "max": maximum, "description": description}


def _boolean(default, description=""):
    return {"type": "boolean", "default": default, "description": description}


_COMMON_OPTIONS = {
    "density": _choice("medium", ("low", "medium", "high"),
                       "How much content the treatment carries."),
    "intensity": _number(0.5, 0.0, 1.0,
                         "Strength of the visual treatment, from 0 to 1."),
    "show_annotations": _boolean(True,
                                 "Draw the annotation layer when roles provide one."),
}


def _concept(name, description, required, optional, role_types, operators,
             reference_slides, tags, suggested_styles, **extra_options):
    """Build a concept with fresh option containers and checked role typing."""
    required = tuple(required)
    optional = tuple(optional)
    roles = required + optional
    if len(set(roles)) != len(roles):
        raise RuntimeError(f"Duplicate role in concept {name!r}.")
    missing = set(roles) - set(role_types)
    extra = set(role_types) - set(roles)
    if missing or extra:
        raise RuntimeError(f"Role type mismatch in {name!r}: missing={_sorted_keys(missing)}, extra={_sorted_keys(extra)}.")
    bad_types = {role: kind for role, kind in role_types.items()
                 if kind not in _ROLE_TYPES}
    if bad_types:
        raise RuntimeError(f"Unknown role type in {name!r}: {bad_types}.")
    unknown_styles = [s for s in suggested_styles if s not in STYLES]
    if unknown_styles:
        raise RuntimeError(f"Unknown suggested style(s) in {name!r}: {unknown_styles}.")

    schema = copy.deepcopy(_COMMON_OPTIONS)
    for key, spec in extra_options.items():
        if key in schema:
            raise RuntimeError(f"Option {key!r} overrides a common option in {name!r}.")
        schema[key] = copy.deepcopy(spec)
    defaults = {key: copy.deepcopy(spec["default"])
                for key, spec in schema.items()}
    return VisualConcept(
        name=name,
        description=description,
        required_roles=required,
        optional_roles=optional,
        role_types=copy.deepcopy(role_types),
        default_options=defaults,
        option_schema=schema,
        operators=tuple(operators),
        reference_slides=tuple(reference_slides),
        tags=tuple(tags),
        suggested_styles=tuple(suggested_styles),
    )


# ---------------------------------------------------------------------------
# The 28 named concepts. Registry order is the deterministic advice tie-break.
# ---------------------------------------------------------------------------

CONCEPTS: dict[str, VisualConcept] = {}

CONCEPTS["layered_masthead"] = _concept(
    "layered_masthead",
    "A magazine-style masthead built from stacked, offset and cropped type layers.",
    ("headline",), ("kicker", "support"),
    {"headline": "text", "kicker": "text", "support": "text_list"},
    ("stack", "offset", "shadow", "crop"),
    ("base:1", "vol2:6"),
    ("masthead", "cover", "layer", "magazine", "stack", "headline"),
    ("flex-magazine", "swiss-asymmetry", "mega"),
    variant=_choice("stack", ("stack", "offset", "cutout"), "Masthead construction."),
    depth=_integer(2, 1, 4, "Number of visible type layers."),
)

CONCEPTS["asymmetric_bleed"] = _concept(
    "asymmetric_bleed",
    "An off-grid composition where one element bleeds past the slide edge.",
    ("headline",), ("body",),
    {"headline": "text", "body": "text_list"},
    ("bleed", "crop", "tilt", "offset"),
    ("base:1", "vol2:6"),
    ("asymmetric", "asymmetry", "bleed", "grid", "poster", "swiss", "cover"),
    ("swiss-asymmetry", "flex-magazine", "swiss"),
    variant=_choice("left", ("left", "right", "diagonal"), "Bleed direction."),
)

CONCEPTS["hard_shadow_statement"] = _concept(
    "hard_shadow_statement",
    "One declarative line enlarged with a crisp, hard-edged shadow.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("shadow", "scale", "offset"),
    ("base:1", "vol2:6"),
    ("statement", "shadow", "bold", "poster", "graphic", "hard edge"),
    ("neo-brutalist", "bold-index", "swiss-asymmetry"),
    variant=_choice("solid", ("solid", "double", "long"), "Shadow profile."),
    depth=_integer(2, 1, 3, "Shadow thickness step."),
)

CONCEPTS["editorial_redline"] = _concept(
    "editorial_redline",
    "A before/after edit spread with marginal annotation marks.",
    ("before", "after", "annotations"), (),
    {"before": "text", "after": "text", "annotations": "annotations"},
    ("strike", "annotate", "split", "trace"),
    ("vol2:6", "base:1"),
    ("redline", "red pen", "edit", "editing", "before after", "before", "after",
     "annotation", "annotations", "copy", "editorial"),
    ("red-pen", "editorial", "newsroom"),
    variant=_choice("margin", ("strike", "margin", "split"), "Redline layout."),
)

CONCEPTS["synthwave_environment"] = _concept(
    "synthwave_environment",
    "A neon retro-future environment with a receding grid and luminous horizon.",
    ("headline",), ("detail", "items"),
    {"headline": "text", "detail": "text", "items": "text_list"},
    ("gradient", "grid", "glow", "perspective"),
    ("vol2:6", "base:1"),
    ("synthwave", "neon", "retro", "future", "environment", "grid", "sunset"),
    ("synthwave", "chrome-future", "cinematic"),
    variant=_choice("sunset", ("sunset", "grid", "horizon"), "Environment motif."),
    glow=_number(0.6, 0.0, 1.0, "Neon glow strength."),
)

CONCEPTS["data_spotlight"] = _concept(
    "data_spotlight",
    "A single proof point paired with a native chart or an explicit chart role.",
    ("headline", "proof"), ("chart",),
    {"headline": "text", "proof": "text", "chart": "chart"},
    ("highlight", "chart", "scale", "focus"),
    ("vol2:6", "base:1"),
    ("data", "proof", "chart", "insight", "evidence", "spotlight", "finding"),
    ("data-story", "observatory", "spreadsheet-noir"),
    chart=_choice(None, [None, *CHART_TYPES], "Chart type when no chart role is supplied."),
)

CONCEPTS["newspaper_pastiche"] = _concept(
    "newspaper_pastiche",
    "A broadsheet pastiche with column rules, a headline and a byline.",
    ("headline", "columns"), ("byline",),
    {"headline": "text", "columns": "text_list", "byline": "text"},
    ("columns", "rule", "crop", "typeset"),
    ("vol2:6", "base:1"),
    ("newspaper", "broadsheet", "tabloid", "newsprint", "columns", "editorial"),
    ("broadsheet", "newsroom", "editorial"),
    variant=_choice("broadsheet", ("broadsheet", "tabloid"), "Paper format."),
)

CONCEPTS["geometric_playground"] = _concept(
    "geometric_playground",
    "Primary shapes tiled and rotated into a playful, structured composition.",
    ("headline", "items"), ("detail",),
    {"headline": "text", "items": "items", "detail": "text"},
    ("tile", "rotate", "grid", "clip"),
    ("base:1", "vol2:6"),
    ("geometry", "geometric", "bauhaus", "memphis", "shapes", "playful", "grid"),
    ("bauhaus", "swiss-asymmetry", "risograph"),
    variant=_choice("bauhaus", ("bauhaus", "memphis"), "Shape vocabulary."),
    repeat=_integer(3, 1, 6, "Number of repeated shape groups."),
)

CONCEPTS["meta_infographic"] = _concept(
    "meta_infographic",
    "An infographic about infographics: framed, nested and labelled layers.",
    ("headline", "items"), ("annotations",),
    {"headline": "text", "items": "items", "annotations": "annotations"},
    ("frame", "nest", "layer", "label"),
    ("vol2:6", "base:1"),
    ("infographic", "meta", "taxonomy", "diagram", "labels", "nested"),
    ("blueprint-spec", "taxonomy", "observatory"),
    variant=_choice("nested", ("nested", "ladder", "frame"), "Framing strategy."),
    repeat=_integer(2, 1, 6, "Number of nested frames."),
)

CONCEPTS["typographic_echo"] = _concept(
    "typographic_echo",
    "One word or phrase echoed at several scales, angles and weights.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("echo", "scale", "rotate", "outline"),
    ("base:1", "vol2:6"),
    ("typography", "typographic", "echo", "lettering", "type", "specimen"),
    ("type-specimen", "swiss-asymmetry", "flex-magazine"),
    repeat=_integer(3, 1, 6, "Number of echoes."),
    variant=_choice("scale", ("scale", "rotate", "outline"), "Echo transform."),
)

CONCEPTS["art_deco_frame"] = _concept(
    "art_deco_frame",
    "A symmetrical Art Deco frame with fan, sunburst or chevron ornament.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("frame", "symmetry", "fan", "gild"),
    ("vol2:6", "base:1"),
    ("art deco", "deco", "luxury", "symmetry", "gold", "frame", "sunburst"),
    ("art-deco", "frame", "hotel-concierge"),
    variant=_choice("sunburst", ("sunburst", "fan", "chevron"), "Deco motif."),
    glow=_number(0.2, 0.0, 1.0, "Gilt highlight strength."),
)

CONCEPTS["risograph_overlap"] = _concept(
    "risograph_overlap",
    "Translucent ink layers printed slightly off register, Riso-style.",
    ("headline",), ("items",),
    {"headline": "text", "items": "items"},
    ("overprint", "offset", "halftone", "clip"),
    ("vol2:6", "base:1"),
    ("risograph", "riso", "overprint", "overlap", "zine", "ink", "handmade"),
    ("overprint", "risograph", "fashion-lookbook"),
    variant=_choice("two-color", ("two-color", "three-color", "misregistered"),
                    "Ink registration style."),
)

CONCEPTS["comic_callout"] = _concept(
    "comic_callout",
    "A comic-book burst or tail callout that shouts one short message.",
    ("headline", "detail"), ("annotations",),
    {"headline": "text", "detail": "text", "annotations": "annotations"},
    ("burst", "tail", "outline", "scale"),
    ("vol2:6", "base:1"),
    ("comic", "callout", "burst", "balloon", "pop", "playful", "cartoon"),
    ("starburst", "arcade", "neo-brutalist"),
    variant=_choice("burst", ("burst", "tail", "box"), "Callout silhouette."),
)

CONCEPTS["terminal_transcript"] = _concept(
    "terminal_transcript",
    "A monospace console transcript with speaker lines and phosphor glow.",
    ("headline", "transcript"), ("annotations",),
    {"headline": "text", "transcript": "transcript", "annotations": "annotations"},
    ("mono", "scanline", "glow", "stack"),
    ("vol2:6", "base:1"),
    ("terminal", "transcript", "console", "developer", "code", "log", "shell"),
    ("code-review", "terminal", "cypherphunk"),
    variant=_choice("shell", ("shell", "chat", "log"), "Transcript format."),
    glow=_number(0.4, 0.0, 1.0, "Phosphor glow strength."),
)

CONCEPTS["negative_space"] = _concept(
    "negative_space",
    "One idea isolated in deliberate emptiness; the silence does the work.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("mask", "crop", "scale", "silence"),
    ("base:1", "vol2:6"),
    ("negative space", "negative", "minimal", "quiet", "one idea", "silence"),
    ("negative-space", "minimal", "museum"),
    variant=_choice("center", ("center", "corner", "edge"), "Placement of the idea."),
)

CONCEPTS["narrative_transit"] = _concept(
    "narrative_transit",
    "A route-like story with ordered stops and an optional side branch.",
    ("headline", "stops"), ("branch", "legend", "detail"),
    {"headline": "text", "stops": "stops", "branch": "branch",
     "legend": "text", "detail": "text"},
    ("route", "connect", "branch", "label"),
    ("vol2:6", "base:1"),
    ("transit", "route", "routes", "stop", "stops", "narrative", "wayfinding", "map"),
    ("route-story", "transit-map", "observatory"),
    variant=_choice("line", ("line", "loop", "spoke"), "Route topology."),
    branch=_choice("alternate", ("none", "alternate", "nested"), "Branch treatment."),
    branch_from=_integer(2, 0, 5, "Zero-based stop index for the branch."),
)

CONCEPTS["periodic_taxonomy"] = _concept(
    "periodic_taxonomy",
    "A periodic-table-style taxonomy grid of labelled category cells.",
    ("headline", "items"), ("detail", "trick", "legend"),
    {"headline": "text", "items": "items", "detail": "text",
     "trick": "text", "legend": "text"},
    ("grid", "tile", "label", "group"),
    ("vol2:6", "base:1"),
    ("taxonomy", "classification", "categories", "category", "periodic", "table"),
    ("taxonomy", "blueprint-spec", "observatory"),
    variant=_choice("grid", ("grid", "rows", "stack"), "Cell arrangement."),
    repeat=_integer(2, 1, 6, "Number of category groups."),
    columns=_integer(4, 1, 6, "Cards per row in rows/bright_row mode."),
)

CONCEPTS["extreme_index"] = _concept(
    "extreme_index",
    "A single index value blown up to extreme, cropped scale.",
    ("headline", "detail"), ("kicker",),
    {"headline": "text", "detail": "text", "kicker": "text"},
    ("scale", "crop", "contrast", "bleed"),
    ("base:1", "vol2:6"),
    ("index", "giant", "giant number", "number", "extreme", "bold", "statement"),
    ("bold-index", "neo-brutalist", "swiss-asymmetry"),
    variant=_choice("number", ("number", "letter", "word"), "Index glyph kind."),
)

CONCEPTS["maximum_confetti"] = _concept(
    "maximum_confetti",
    "Maximal confetti scatter, rotation and colour for a celebration beat.",
    ("headline",), ("detail", "items"),
    {"headline": "text", "detail": "text", "items": "items"},
    ("scatter", "rotate", "scale", "burst"),
    ("vol2:6", "base:1"),
    ("confetti", "celebration", "party", "maximal", "energetic", "festive"),
    ("maximum-confetti", "carnival", "mega"),
    variant=_choice("burst", ("burst", "rain", "cannon"), "Confetti delivery."),
    repeat=_integer(5, 1, 12, "Number of confetti bursts."),
)

CONCEPTS["warp_speed"] = _concept(
    "warp_speed",
    "A perspective tunnel of speed streaks pushing the viewer forward.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("warp", "streak", "perspective", "glow"),
    ("vol2:6", "base:1"),
    ("warp", "warp drive", "speed", "space", "acceleration", "cinematic"),
    ("warp-drive", "cinematic", "chrome-future"),
    variant=_choice("tunnel", ("tunnel", "streak", "jump"), "Speed motif."),
    glow=_number(0.7, 0.0, 1.0, "Streak glow strength."),
)

CONCEPTS["spreadsheet_noir"] = _concept(
    "spreadsheet_noir",
    "A dark ledger grid with redacted cells and hard noir contrast.",
    ("headline", "detail"), ("annotations",),
    {"headline": "text", "detail": "text", "annotations": "annotations"},
    ("grid", "redact", "shadow", "contrast"),
    ("vol2:6", "base:1"),
    ("spreadsheet", "noir", "finance", "warning", "matrix", "data", "ledger"),
    ("spreadsheet-noir", "dossier", "terminal"),
    variant=_choice("ledger", ("ledger", "warning", "redacted"), "Ledger treatment."),
)

CONCEPTS["chrome_future"] = _concept(
    "chrome_future",
    "A polished chrome and gradient treatment for premium technology stories.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("gradient", "reflect", "glow", "curve"),
    ("vol2:6", "base:1"),
    ("chrome", "future", "shiny", "orbital", "technology", "premium", "polished"),
    ("chrome-future", "cinematic", "warp-drive"),
    variant=_choice("polished", ("polished", "liquid", "orbital"), "Surface finish."),
    glow=_number(0.5, 0.0, 1.0, "Specular glow strength."),
)

CONCEPTS["system_overload"] = _concept(
    "system_overload",
    "A controlled glitch field of scanlines, RGB offsets and failure alerts.",
    ("headline",), ("detail", "annotations"),
    {"headline": "text", "detail": "text", "annotations": "annotations"},
    ("glitch", "scanline", "offset", "flicker"),
    ("vol2:6", "base:1"),
    ("overload", "glitch", "scanline", "rgb", "terminal", "chaos", "failure"),
    ("system-overload", "code-review", "cypherphunk"),
    variant=_choice("glitch", ("glitch", "scanline", "rgb"), "Failure motif."),
)

CONCEPTS["neon_fireworks"] = _concept(
    "neon_fireworks",
    "Neon fireworks and light trails for a festive, high-energy moment.",
    ("headline",), ("detail",),
    {"headline": "text", "detail": "text"},
    ("burst", "glow", "scatter", "trail"),
    ("vol2:6", "base:1"),
    ("fireworks", "firework", "neon", "celebration", "event", "night", "burst"),
    ("neon-fireworks", "carnival", "maximum-confetti"),
    variant=_choice("burst", ("burst", "willow", "strobe"), "Firework shape."),
    glow=_number(0.8, 0.0, 1.0, "Light trail glow strength."),
)

# The four Vol4 treatments: each has explicit eyebrow/detail role requirements.
CONCEPTS["theater_marquee"] = _concept(
    "theater_marquee",
    "A theater marquee with an eyebrow, headline and detail inside bulb-lit framing.",
    ("eyebrow", "headline", "detail"), (),
    {"eyebrow": "text", "headline": "text", "detail": "text"},
    ("frame", "bulbs", "curtain", "glow"),
    ("vol4:1", "base:1"),
    ("theater", "theatre", "marquee", "show", "curtain", "eyebrow", "spotlight", "bulbs"),
    ("encore", "art-deco", "maximum-confetti"),
    variant=_choice("bulbs", ("bulbs", "curtain", "arrow"), "Marquee motif."),
    curtain=_choice("open", ("open", "closed", "raised"), "Curtain state."),
    glow=_number(0.7, 0.0, 1.0, "Bulb glow strength."),
)

CONCEPTS["pixel_boss"] = _concept(
    "pixel_boss",
    "An arcade boss card with pixel sprites, an eyebrow and a challenger detail.",
    ("eyebrow", "headline", "detail"), (),
    {"eyebrow": "text", "headline": "text", "detail": "text"},
    ("pixelate", "sprite", "tile", "outline"),
    ("vol4:1", "base:1"),
    ("pixel", "pixelated", "boss", "arcade", "game", "eyebrow", "retro", "sprite"),
    ("arcade", "starburst", "neo-brutalist"),
    variant=_choice("8bit", ("8bit", "16bit", "arcade"), "Pixel resolution."),
    sprite=_choice("boss", ("player", "boss", "crowd"), "Sprite silhouette."),
    repeat=_integer(2, 1, 6, "Number of sprite repeats."),
)

CONCEPTS["underwater_world"] = _concept(
    "underwater_world",
    "An immersive underwater world with depth bands and a clear headline/detail pair.",
    ("headline", "detail"), (),
    {"headline": "text", "detail": "text"},
    ("gradient", "caustic", "mask", "layer"),
    ("vol4:1", "base:1"),
    ("underwater", "ocean", "sea", "reef", "depth", "world", "immersive", "caustic"),
    ("observatory", "cinematic", "chrome-future"),
    variant=_choice("reef", ("reef", "depth", "surface"), "Underwater scene."),
    depth=_choice("mid", ("shallow", "mid", "abyss"), "Depth band."),
)

CONCEPTS["rocket_liftoff"] = _concept(
    "rocket_liftoff",
    "A mission-style liftoff scene with a headline, detail and launch phase.",
    ("headline", "detail"), (),
    {"headline": "text", "detail": "text"},
    ("streak", "launch", "scale", "glow"),
    ("vol4:1", "base:1"),
    ("rocket", "liftoff", "launch", "space", "mission", "ascent", "pad", "flight"),
    ("flight-deck", "warp-drive", "mega"),
    variant=_choice("pad", ("pad", "ascent", "orbit"), "Scene framing."),
    launch=_choice("liftoff", ("t-minus", "ignition", "liftoff"), "Launch phase."),
    glow=_number(0.6, 0.0, 1.0, "Engine glow strength."),
)


# ---------------------------------------------------------------------------
# Public catalog helpers.
# ---------------------------------------------------------------------------

def _key(name) -> str:
    return "" if name is None else str(name).strip().lower()


def get_concept(name):
    """Return a fresh deep copy of a named concept."""
    key = _key(name)
    concept = CONCEPTS.get(key)
    if concept is None:
        valid = ", ".join(sorted(CONCEPTS))
        raise ConceptError(f"Unknown concept {name!r}. Valid concepts: {valid}.")
    return copy.deepcopy(concept)


def concept_catalog(compact: bool = False) -> list[dict]:
    """Return fresh JSON-safe concept rows; compact mode returns selection data."""
    rows = []
    for concept in CONCEPTS.values():
        row = {
            "name": concept.name,
            "description": concept.description,
            "required_roles": list(concept.required_roles),
            "optional_roles": list(concept.optional_roles),
            "tags": list(concept.tags),
        }
        if not compact:
            row.update({
                "role_types": copy.deepcopy(concept.role_types),
                "default_options": copy.deepcopy(concept.default_options),
                "option_schema": copy.deepcopy(concept.option_schema),
                "operators": list(concept.operators),
                "reference_slides": list(concept.reference_slides),
                "suggested_styles": list(concept.suggested_styles),
            })
        rows.append(row)
    return rows


# ---------------------------------------------------------------------------
# Strict, non-mutating validation and normalization.
# ---------------------------------------------------------------------------

def _string(value, path: str, limit: int = _TEXT_LIMIT) -> str:
    if type(value) is not str:
        raise ConceptError(f"{path} must be a string; got {type(value).__name__}.")
    if len(value) > limit:
        raise ConceptError(f"{path} must be at most {limit} characters.")
    return value.strip()


def _finite(value, path: str, minimum: float, maximum: float) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ConceptError(f"{path} must be a finite number between {minimum} and {maximum}.")
    try:
        number = float(value)
    except OverflowError as exc:
        raise ConceptError(
            f"{path} must be a finite number between {minimum} and {maximum}; "
            f"got {value!r}.") from exc
    if not math.isfinite(number) or not minimum <= number <= maximum:
        raise ConceptError(f"{path} must be a finite number between {minimum} and {maximum}; got {value!r}.")
    return number


def _integer(value, path: str, minimum: int, maximum: int) -> int:
    if isinstance(value, bool) or type(value) is not int:
        raise ConceptError(f"{path} must be a whole number between {minimum} and {maximum}.")
    if not minimum <= value <= maximum:
        raise ConceptError(f"{path} must be between {minimum} and {maximum}; got {value}.")
    return value


def _sequence(value, path: str, limit: int) -> list:
    if not isinstance(value, (list, tuple)):
        raise ConceptError(f"{path} must be a list of at most {limit} entries; got {type(value).__name__}.")
    if len(value) > limit:
        raise ConceptError(f"{path} must contain at most {limit} entries.")
    return list(value)


def _parse_text(value, path: str) -> str:
    return _string(value, path)


def _parse_text_list(value, path: str) -> list[str]:
    return [_string(entry, f"{path}[{index}]")
            for index, entry in enumerate(_sequence(value, path, _LIST_LIMIT))]


def _parse_annotations(value, path: str) -> list[dict]:
    out = []
    for index, entry in enumerate(_sequence(value, path, _ANNOTATION_LIMIT)):
        item_path = f"{path}[{index}]"
        if type(entry) is str:
            out.append({"text": _string(entry, item_path)})
            continue
        if not isinstance(entry, dict):
            raise ConceptError(f"{item_path} must be a string or an annotation object.")
        allowed = {"text", "label", "detail", "x", "y"}
        unknown = _sorted_keys(set(entry) - allowed)
        if unknown:
            raise ConceptError(f"Unknown annotation field(s) {unknown} at {item_path}; valid: {sorted(allowed)}.")
        item = {}
        for key in ("text", "label", "detail"):
            if key in entry:
                item[key] = _string(entry[key], f"{item_path}.{key}")
        for key in ("x", "y"):
            if key in entry:
                item[key] = _finite(entry[key], f"{item_path}.{key}", 0.0, 1.0)
        if not item:
            raise ConceptError(f"{item_path} needs at least one of text, label, detail, x or y.")
        out.append(item)
    return out


def _parse_stops(value, path: str) -> list[dict]:
    out = []
    for index, entry in enumerate(_sequence(value, path, _STOP_LIMIT)):
        item_path = f"{path}[{index}]"
        if type(entry) is str:
            label = _string(entry, item_path)
            if not label:
                raise ConceptError(f"{item_path} needs a non-empty label.")
            out.append({"label": label})
            continue
        if not isinstance(entry, dict):
            raise ConceptError(f"{item_path} must be a string or a stop object.")
        allowed = {"label", "detail", "branch"}
        unknown = _sorted_keys(set(entry) - allowed)
        if unknown:
            raise ConceptError(f"Unknown stop field(s) {unknown} at {item_path}; valid: {sorted(allowed)}.")
        label = _string(entry.get("label"), f"{item_path}.label")
        if not label:
            raise ConceptError(f"{item_path}.label is required and cannot be empty.")
        item = {"label": label}
        if "detail" in entry:
            item["detail"] = _string(entry["detail"], f"{item_path}.detail")
        if "branch" in entry:
            item["branch"] = _string(entry["branch"], f"{item_path}.branch")
        out.append(item)
    return out


def _parse_items(value, path: str) -> list[dict]:
    out = []
    for index, entry in enumerate(_sequence(value, path, _LIST_LIMIT)):
        item_path = f"{path}[{index}]"
        if type(entry) is str:
            label = _string(entry, item_path)
            if not label:
                raise ConceptError(f"{item_path} needs a non-empty label.")
            out.append({"label": label})
            continue
        if not isinstance(entry, dict):
            raise ConceptError(f"{item_path} must be a string or an item object.")
        allowed = {"label", "detail"}
        unknown = _sorted_keys(set(entry) - allowed)
        if unknown:
            raise ConceptError(f"Unknown item field(s) {unknown} at {item_path}; valid: {sorted(allowed)}.")
        label = _string(entry.get("label"), f"{item_path}.label")
        if not label:
            raise ConceptError(f"{item_path}.label is required and cannot be empty.")
        item = {"label": label}
        if "detail" in entry:
            item["detail"] = _string(entry["detail"], f"{item_path}.detail")
        out.append(item)
    return out


def _parse_branch(value, path: str) -> dict:
    if type(value) is str:
        label = _string(value, path)
        if not label:
            raise ConceptError(f"{path} needs a non-empty label.")
        return {"label": label}
    if not isinstance(value, dict):
        raise ConceptError(f"{path} must be a string or a branch object.")
    allowed = {"label", "detail", "items"}
    unknown = _sorted_keys(set(value) - allowed)
    if unknown:
        raise ConceptError(f"Unknown branch field(s) {unknown} at {path}; valid: {sorted(allowed)}.")
    label = _string(value.get("label"), f"{path}.label")
    if not label:
        raise ConceptError(f"{path}.label is required and cannot be empty.")
    item = {"label": label}
    if "detail" in value:
        item["detail"] = _string(value["detail"], f"{path}.detail")
    if "items" in value:
        item["items"] = _parse_text_list(value["items"], f"{path}.items")
    return item


def _parse_transcript(value, path: str) -> list[dict]:
    out = []
    for index, entry in enumerate(_sequence(value, path, _TRANSCRIPT_LIMIT)):
        item_path = f"{path}[{index}]"
        if not isinstance(entry, dict):
            raise ConceptError(f"{item_path} must be an object with speaker and text.")
        allowed = {"speaker", "text", "tone"}
        unknown = _sorted_keys(set(entry) - allowed)
        if unknown:
            raise ConceptError(f"Unknown transcript field(s) {unknown} at {item_path}; valid: {sorted(allowed)}.")
        speaker = _string(entry.get("speaker"), f"{item_path}.speaker", _SHORT_LIMIT)
        text = _string(entry.get("text"), f"{item_path}.text")
        if not speaker or not text:
            raise ConceptError(f"{item_path} needs non-empty speaker and text.")
        item = {"speaker": speaker, "text": text}
        if "tone" in entry:
            item["tone"] = _string(entry["tone"], f"{item_path}.tone", _SHORT_LIMIT)
        out.append(item)
    return out


def _chart_number(value, path: str) -> float:
    """Chart values share chart_validation's finite-number rule."""
    return _finite(value, path, -math.inf, math.inf)


def _chart_labels(value, path: str) -> list:
    out = []
    for index, label in enumerate(_sequence(value, path, _CHART_MAX_VALUES)):
        item_path = f"{path}[{index}]"
        if isinstance(label, str):
            out.append(_string(label, item_path, _SHORT_LIMIT))
        elif type(label) in (int, float):
            out.append(_chart_number(label, item_path))
        else:
            raise ConceptError(f"{item_path} must be a string or number.")
    return out


def _parse_chart(value, path: str) -> dict:
    """Normalize chart roles using the shared chart-data shape rules."""
    if not isinstance(value, dict):
        raise ConceptError(f"{path} must be an object with chart_type and series.")
    allowed = {"chart_type", "categories", "series", "value_suffix", "takeaways"}
    unknown = _sorted_keys(set(value) - allowed)
    if unknown:
        raise ConceptError(f"Unknown chart field(s) {unknown} at {path}; valid: {_sorted_keys(allowed)}.")
    raw_type = value.get("chart_type", "column")
    if type(raw_type) is not str:
        raise ConceptError(f"{path}.chart_type must be one of {_sorted_keys(CHART_TYPES)}.")
    chart_type = raw_type.strip().lower()
    if chart_type not in CHART_TYPES:
        raise ConceptError(f"{path}.chart_type must be one of {_sorted_keys(CHART_TYPES)}.")
    series_raw = _sequence(value.get("series"), f"{path}.series", _CHART_MAX_VALUES)
    if not series_raw:
        raise ConceptError(f"{path}.series must contain at least one series.")
    allowed_series = {"name", "values", "points", "matrix", "row_labels",
                      "col_labels", "start", "end", "unit"}
    series = []
    for index, entry in enumerate(series_raw):
        series_path = f"{path}.series[{index}]"
        if not isinstance(entry, dict):
            raise ConceptError(f"{series_path} must be an object with chart data.")
        unknown_series = _sorted_keys(set(entry) - allowed_series)
        if unknown_series:
            raise ConceptError(f"Unknown series field(s) {unknown_series} at {series_path}; valid: {_sorted_keys(allowed_series)}.")
        row = {"name": _string(entry.get("name", ""), f"{series_path}.name", _SHORT_LIMIT)}
        if "values" in entry:
            row["values"] = [_chart_number(v, f"{series_path}.values[{i}]")
                             for i, v in enumerate(_sequence(entry["values"], f"{series_path}.values", _CHART_MAX_VALUES))]
        if "points" in entry:
            points = []
            for i, point in enumerate(_sequence(entry["points"], f"{series_path}.points", _CHART_MAX_VALUES)):
                points.append([_chart_number(v, f"{series_path}.points[{i}][{j}]")
                               for j, v in enumerate(_sequence(point, f"{series_path}.points[{i}]", _CHART_MAX_CELLS))])
            row["points"] = points
        if "matrix" in entry:
            matrix = []
            for i, vector in enumerate(_sequence(entry["matrix"], f"{series_path}.matrix", _CHART_MAX_CELLS)):
                matrix.append([_chart_number(v, f"{series_path}.matrix[{i}][{j}]")
                               for j, v in enumerate(_sequence(vector, f"{series_path}.matrix[{i}]", _CHART_MAX_CELLS))])
            row["matrix"] = matrix
        for key in ("row_labels", "col_labels"):
            if key in entry:
                row[key] = _chart_labels(entry[key], f"{series_path}.{key}")
        for key in ("start", "end", "unit"):
            if key in entry:
                row[key] = _chart_number(entry[key], f"{series_path}.{key}")
        series.append(row)
    out = {"chart_type": chart_type, "series": series}
    if "categories" in value:
        out["categories"] = _chart_labels(value["categories"], f"{path}.categories")
    if "value_suffix" in value:
        out["value_suffix"] = _string(value["value_suffix"], f"{path}.value_suffix", 12)
    if "takeaways" in value:
        out["takeaways"] = _parse_text_list(value["takeaways"], f"{path}.takeaways")
    try:
        validate_chart_data(chart_type, out.get("categories"), out["series"])
    except ChartError as exc:
        detail = getattr(exc, "validation_path", None)
        where = f" at {path}.{detail}" if detail else f" at {path}"
        raise ConceptError(f"{exc}{where}") from exc
    return out


_ROLE_PARSERS = {
    "text": _parse_text,
    "text_list": _parse_text_list,
    "annotations": _parse_annotations,
    "stops": _parse_stops,
    "items": _parse_items,
    "chart": _parse_chart,
    "transcript": _parse_transcript,
    "branch": _parse_branch,
}


def _empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    if isinstance(value, (list, tuple, dict)):
        return not value
    return False


def _parse_option(key, value, spec, concept_name):
    path = f"options.{key}"
    kind = spec["type"]
    if kind == "choice":
        allowed = spec["allowed"]
        if value is None and any(item is None for item in allowed):
            return None
        if type(value) is not str or value not in allowed:
            choices = ", ".join("null" if item is None else str(item) for item in allowed)
            raise ConceptError(f"{path} must be one of {choices}; got {value!r}.")
        return value
    if kind == "boolean":
        if type(value) is not bool:
            raise ConceptError(f"{path} must be true or false; got {value!r}.")
        return value
    if kind == "number":
        return _finite(value, path, spec["min"], spec["max"])
    if kind == "integer":
        return _integer(value, path, spec["min"], spec["max"])
    raise ConceptError(f"Unsupported option schema type {kind!r} for {concept_name}.")


def validate_concept(name, roles, options) -> dict:
    """Validate and normalize roles/options without mutating either input."""
    concept = get_concept(name)
    if roles is None:
        roles = {}
    if not isinstance(roles, dict):
        raise ConceptError(f"roles must be an object; got {type(roles).__name__}.")
    if options is None:
        options = {}
    if not isinstance(options, dict):
        raise ConceptError(f"options must be an object; got {type(options).__name__}.")

    unknown_roles = _sorted_keys(set(roles) - set(concept.role_types))
    if unknown_roles:
        valid = ", ".join(_sorted_keys(concept.role_types))
        raise ConceptError(f"Unknown role(s) {unknown_roles} for {concept.name}. Valid roles: {valid}.")
    unknown_options = _sorted_keys(set(options) - set(concept.option_schema))
    if unknown_options:
        valid = ", ".join(_sorted_keys(concept.option_schema))
        seed_note = (" 'seed' belongs on the visual slide, not in options."
                     if "seed" in unknown_options else "")
        raise ConceptError(f"Unknown option(s) {unknown_options} for {concept.name}. "
                           f"Valid options: {valid}.{seed_note}")

    clean_roles = {}
    for key, value in roles.items():
        parser = _ROLE_PARSERS[concept.role_types[key]]
        try:
            clean_roles[key] = parser(value, f"roles.{key}")
        except ConceptError as exc:
            raise ConceptError(f"{concept.name}: {exc}") from exc
    missing = [role for role in concept.required_roles if _empty(clean_roles.get(role))]
    if missing:
        raise ConceptError(f"{concept.name} requires role(s) {missing}; provide non-empty content.")

    clean_options = {}
    for key, value in options.items():
        try:
            clean_options[key] = _parse_option(
                key, value, concept.option_schema[key], concept.name)
        except ConceptError as exc:
            raise ConceptError(f"{concept.name}: {exc}") from exc
    for key, spec in concept.option_schema.items():
        if key not in clean_options:
            clean_options[key] = copy.deepcopy(spec["default"])

    if concept.name == "data_spotlight" and not clean_roles.get("chart") and clean_options["chart"] is None:
        valid = ", ".join(sorted(CHART_TYPES))
        raise ConceptError("data_spotlight requires roles.chart or options.chart "
                           f"(one of {valid}).")

    return {
        "concept": concept.name,
        "description": concept.description,
        "roles": clean_roles,
        "options": clean_options,
        "required_roles": list(concept.required_roles),
        "optional_roles": list(concept.optional_roles),
        "role_types": copy.deepcopy(concept.role_types),
        "operators": list(concept.operators),
        "reference_slides": list(concept.reference_slides),
        "suggested_styles": list(concept.suggested_styles),
    }


# ---------------------------------------------------------------------------
# Deterministic advisor backed by the live catalogs.
# ---------------------------------------------------------------------------

def _text(value, limit: int = _TEXT_LIMIT) -> str:
    raw = "" if value is None else str(value)
    return " ".join(raw[: limit * 3].split())[:limit]


def _norm(value: str) -> str:
    return " ".join(re.sub(r"[-_/]+", " ", str(value).casefold()).split())


def _tokens(value: str) -> set[str]:
    out = set()
    for token in re.findall(r"[a-z0-9]+", str(value).casefold())[:60]:
        if token in _STOP_WORDS or len(token) < 2:
            continue
        if len(token) > 4 and token.endswith("ies"):
            token = token[:-3] + "y"
        elif len(token) > 3 and token.endswith("s") and not token.endswith("ss"):
            token = token[:-1]
        out.add(token)
    return out


def _hits(text: str, phrases: tuple[str, ...]) -> list[str]:
    padded = f" {_norm(text)} "
    return [phrase for phrase in phrases if phrase and f" {phrase} " in padded]


def _role_template(role_type: str):
    templates = {
        "text": "",
        "text_list": [],
        "annotations": [],
        "stops": [],
        "items": [],
        "chart": {"chart_type": "column", "series": []},
        "transcript": [],
        "branch": {"label": "", "items": []},
    }
    return copy.deepcopy(templates[role_type])


def _slide_order(concept: VisualConcept, query: str) -> list[str]:
    """Return a valid slide type sequence for the selected treatment."""
    roles = set(concept.required_roles) | set(concept.optional_roles)
    tags = " ".join(concept.tags)
    if "chart" in roles or "data" in tags or "proof" in tags:
        order = ("title", "kpi", "chart", "bullets", "end")
    elif "stops" in roles or "branch" in roles or "transit" in tags:
        order = ("title", "section", "timeline", "process", "end")
    elif "transcript" in roles:
        order = ("title", "bullets", "quote", "end")
    elif "annotations" in roles and ("before" in roles or "after" in roles):
        order = ("title", "comparison", "bullets", "end")
    elif "items" in roles and ("taxonomy" in tags or "infographic" in tags):
        order = ("title", "cards", "table", "end")
    elif "negative" in tags:
        order = ("title", "quote", "end")
    else:
        order = ("title", "section", "bullets", "end")
    valid = [name for name in order if name in SLIDE_TYPES]
    return valid or [name for name in ("title", "bullets", "end") if name in SLIDE_TYPES]


def _advisor_options(concept: VisualConcept) -> dict:
    """Fresh options that keep the advisor contract buildable.

    The advisor template carries required roles only.  ``data_spotlight``
    additionally needs a chart role *or* an explicit chart option, so seed a
    real chart type from the live option schema.  The catalog defaults stay
    untouched and every other concept keeps its plain defaults.
    """
    options = copy.deepcopy(concept.default_options)
    spec = concept.option_schema.get("chart")
    if (concept.name == "data_spotlight" and options.get("chart") is None
            and spec is not None):
        supported = [item for item in spec["allowed"]
                     if item is not None and item in CHART_TYPES]
        if supported:
            options["chart"] = ("column" if "column" in supported
                                else sorted(supported)[0])
    return options


def concept_advisor(prompt, audience="", tone="") -> dict:
    """Rank live concepts from bounded cues and return a buildable starting point."""
    prompt_text = _text(prompt)
    audience_text = _text(audience)
    tone_text = _text(tone)
    query = f"{prompt_text} {audience_text} {tone_text}"
    tokens = _tokens(query)
    ranked = []
    for index, concept in enumerate(CONCEPTS.values()):
        phrases = tuple(_norm(tag) for tag in concept.tags)
        prompt_hits = _hits(prompt_text, phrases)
        audience_hits = _hits(audience_text, phrases)
        tone_hits = _hits(tone_text, phrases)
        cue_text = " ".join((concept.name.replace("_", " "), concept.description,
                             " ".join(concept.tags)))
        overlap = tokens & _tokens(cue_text)
        score = (4 * len(prompt_hits) + 2 * len(audience_hits) +
                 2 * len(tone_hits) + len(overlap))
        if _norm(concept.name) in _norm(query):
            score += 8
        reasons = []
        if prompt_hits:
            reasons.append("Prompt cue: " + ", ".join(prompt_hits[:2]) + ".")
        elif overlap:
            reasons.append("Prompt matches catalog terms: " +
                           ", ".join(sorted(overlap)[:3]) + ".")
        if audience_hits:
            reasons.append("Audience cue: " + audience_hits[0] + ".")
        if tone_hits:
            reasons.append("Tone cue: " + tone_hits[0] + ".")
        if not reasons:
            reasons.append("No specific cue; use the first catalog concept as a neutral start.")
        ranked.append({"concept": concept, "index": index, "score": score,
                       "reasons": reasons[:2]})
    ranked.sort(key=lambda row: (-row["score"], row["index"]))
    best = ranked[0]["concept"]

    live_styles = {row["name"]: row for row in style_catalog()}
    candidates = [name for name in best.suggested_styles if name in live_styles]
    if not candidates:
        candidates = [DEFAULT_STYLE if DEFAULT_STYLE in live_styles else next(iter(live_styles))]

    def style_score(name):
        row = live_styles[name]
        overlap = len(tokens & _tokens(f"{name} {row['description']}"))
        return (overlap, -candidates.index(name))

    style_name = max(candidates, key=style_score)
    style = live_styles[style_name]

    live_themes = {row["name"]: row for row in theme_catalog()}
    recommended = [name for name in style["recommended_themes"] if name in live_themes]
    theme_order = recommended + [name for name in live_themes if name not in recommended]

    def theme_score(name):
        row = live_themes[name]
        query_overlap = len(tokens & _tokens(row["description"]))
        concept_overlap = len(_tokens(" ".join(best.tags)) & _tokens(row["description"]))
        return (3 if name in recommended else 0, query_overlap,
                concept_overlap, -theme_order.index(name))

    theme_name = max(theme_order, key=theme_score)
    theme = live_themes[theme_name]

    template = {role: _role_template(best.role_types[role])
                for role in best.required_roles}
    why = list(ranked[0]["reasons"])
    why.append(f"Suggested style {style_name} is a live Deckwright preset that suits {best.name}.")
    why.append(f"Theme {theme_name} comes from that style's catalog recommendations.")
    return {
        "prompt": prompt_text,
        "audience": audience_text,
        "tone": tone_text,
        "concept": best.name,
        "description": best.description,
        "score": ranked[0]["score"],
        "style": style_name,
        "suggested_style": style_name,
        "style_description": style["description"],
        "theme": theme_name,
        "suggested_theme": theme_name,
        "theme_description": theme["description"],
        "why": why,
        "roles": template,
        "roles_template": copy.deepcopy(template),
        "role_template": copy.deepcopy(template),
        "options": _advisor_options(best),
        "role_types": copy.deepcopy(best.role_types),
        "operators": list(best.operators),
        "reference_slides": list(best.reference_slides),
        "tags": list(best.tags),
        "alternatives": [
            {"concept": row["concept"].name,
             "description": row["concept"].description,
             "score": row["score"]}
            for row in ranked[1:4]
        ],
        "slide_order": _slide_order(best, query),
    }
