"""The JSON spec layer: the agent-facing contract.

An agent emits one JSON document describing a whole deck; this module turns
it into slides and refuses anything it does not understand with an error
that names the exact problem and the valid options — the fastest way for a
model to self-correct.

The schema below is machine-readable on purpose: the MCP server and the CLI
hand it to agents verbatim, so the contract never drifts between code and
docs.
"""

from __future__ import annotations

import json
from pathlib import Path

from .builder import BuilderError, DeckBuilder
from .charts import CHART_TYPES, ChartError
from .diagrams import LAYOUTS
from . import maps as maps_mod
from .images import ImageError
from .theme import DEFAULT_THEME, get_theme, theme_catalog
from .styles import DEFAULT_STYLE, STYLES, style_catalog, style_option_schema
from .motion import motion_catalog

class SpecError(ValueError):
    """Raised with a message an agent can act on."""


_IMAGE_SPEC_DOC = ("image spec: 'path' | 'url' | {'query', 'source': "
                   "'wikimedia'|'pexels'|'local', 'folder'?, 'pick'?, "
                   "'alt'?, 'caption'?, 'fallback': 'placeholder' (draw a "
                   "themed panel if the image can't be fetched)}")

SLIDE_TYPES: dict[str, dict] = {
    "title": {
        "description": ("Opening slide; side photo by default, or "
                        "image_style 'full' for a cinematic full-bleed with "
                        "dark scrim."),
        "required": ["title"],
        "optional": ["subtitle", "kicker", "image", "image_style", "note"],
        "fields": {"title": "str", "subtitle": "str", "kicker": "str",
                   "image": _IMAGE_SPEC_DOC,
                   "image_style": "'side' (default) | 'full'"},
        "example": {"type": "title", "title": "Q3 hardware review",
                    "subtitle": "Platform team", "kicker": "ENGINEERING",
                    "image": {"query": "circuit board", "source": "wikimedia"}},
    },
    "section": {
        "description": "Numbered part divider.",
        "required": ["title"],
        "optional": ["subtitle", "note"],
        "fields": {"title": "str", "subtitle": "str"},
        "example": {"type": "section", "title": "Findings", "subtitle": "What the data says"},
    },
    "bullets": {
        "description": "Title plus bullet list. Items may be 'str' or ['str', level].",
        "required": ["title", "bullets"],
        "optional": ["note"],
        "fields": {"bullets": "['str' | ['str', 0|1]]"},
        "example": {"type": "bullets", "title": "Three risks",
                    "bullets": [["Lead times doubled", 0], ["Check chip supply", 1]]},
    },
    "split": {
        "description": "Half text, half cover-cropped photo, with credit line.",
        "required": ["title", "body", "image"],
        "optional": ["image_side", "note", "credit"],
        "fields": {"body": "str | ['str' | ['str', level]]",
                   "image": _IMAGE_SPEC_DOC, "image_side": "'left' | 'right'",
                   "credit": "bool — draw the photo credit line (default true)"},
        "example": {"type": "split", "title": "Site inspection",
                    "body": ["Roof intact", "West wall needs repointing"],
                    "image": {"query": "brick wall", "source": "wikimedia"}},
    },
    "gallery": {
        "description": "1-4 pictures in a grid with optional captions.",
        "required": ["title", "images"],
        "optional": ["captions", "note"],
        "fields": {"images": f"[{_IMAGE_SPEC_DOC}]", "captions": "['str']"},
        "example": {"type": "gallery", "title": "Field photos",
                    "images": [{"query": "wind turbines", "caption": "Site A"},
                               {"query": "solar panels", "caption": "Site B"}]},
    },
    "kpi": {
        "description": "1-4 big-number cards with optional deltas.",
        "required": ["title", "kpis"],
        "optional": ["note"],
        "fields": {"kpis": "[{'value': '72%', 'label': '...', 'delta': '+9'}]"},
        "example": {"type": "kpi", "title": "This quarter",
                    "kpis": [{"value": "72%", "label": "on-time", "delta": "+9"}]},
    },
    "chart": {
        "description": ("22 chart types, all native PowerPoint objects. "
                        "17 real chart parts — right-click Edit Data: "
                        "column, bar, stacked_column, stacked_bar, line, "
                        "area, area_stacked, pie, doughnut, scatter, "
                        "scatter_markers, bubble, radar, radar_filled, "
                        "slope, pyramid, waterfall. 5 shape-composed — "
                        "every cell/bar/label individually editable: "
                        "heatmap, funnel, treemap, gantt, waffle."),
        "required": ["title", "chart_type", "series"],
        "optional": ["categories", "value_suffix", "takeaways", "legend", "note"],
        "fields": {
            "chart_type": f"{' | '.join(CHART_TYPES)}",
            "series": ("[{'name','values':[numbers]}] — scatter/"
                       "scatter_markers/bubble: {'name','points':[[x,y(,size)]]}; "
                       "heatmap: {'matrix':[[...]], 'row_labels', 'col_labels'}; "
                       "gantt: [{'name':task,'start':day,'end':day}]"),
            "categories": "[labels]", "value_suffix": "e.g. '%'",
            "takeaways": "['str'] (draws a right-hand column)",
        },
        "example": {"type": "chart", "title": "Uptime", "chart_type": "column",
                    "categories": ["Q1", "Q2", "Q3"],
                    "series": [{"name": "Uptime %", "values": [99.1, 99.4, 99.9]}],
                    "value_suffix": "%", "takeaways": ["Best quarter yet"]},
    },
    "cards": {
        "description": ("2-3 header-striped cards on one slide — the idiom "
                        "for contrasting facets of one thing."),
        "required": ["title", "cards"],
        "optional": ["note"],
        "fields": {"cards": "[{'title': str, 'items': ['str' | ['str', 1]]}]"},
        "example": {"type": "cards", "title": "The siege, two views",
                    "cards": [
                        {"title": "Inside the city",
                         "items": ["Rationing from January", "Radio kept hope alive"]},
                        {"title": "Outside the wall",
                         "items": ["A plane every three minutes", "Winter as the real enemy"]}]},
    },
    "comparison": {
        "description": "Two panels side by side.",
        "required": ["title", "left", "right"],
        "optional": ["note"],
        "fields": {"left/right": "{'title': str, 'items': ['str']}"},
        "example": {"type": "comparison", "title": "Build vs buy",
                    "left": {"title": "Build", "items": ["6 months", "Full control"]},
                    "right": {"title": "Buy", "items": ["2 weeks", "Vendor lock-in"]}},
    },
    "table": {
        "description": "Styled table; every row must match the header count.",
        "required": ["title", "headers", "rows"],
        "optional": ["note"],
        "fields": {"headers": "[str]", "rows": "[[str]]"},
        "example": {"type": "table", "title": "Vendors",
                    "headers": ["Name", "Price", "Notes"],
                    "rows": [["Acme", "$3", "Fast"]]},
    },
    "timeline": {
        "description": "Horizontal milestone line, 2-6 dots.",
        "required": ["title", "milestones"],
        "optional": ["note"],
        "fields": {"milestones": "[{'date': 'Q1', 'label': 'Pilot ships'}]"},
        "example": {"type": "timeline", "title": "Rollout",
                    "milestones": [{"date": "Q1", "label": "Pilot"},
                                    {"date": "Q4", "label": "GA"}]},
    },
    "quote": {
        "description": "Large quotation with attribution.",
        "required": ["text"],
        "optional": ["attribution", "note"],
        "fields": {"text": "str", "attribution": "str"},
        "example": {"type": "quote", "text": "Decks are arguments, not documents.",
                    "attribution": "A reviewer"},
    },
    "image_full": {
        "description": "Full-bleed picture with caption strip and credit.",
        "required": ["image"],
        "optional": ["caption", "note", "credit"],
        "fields": {"image": _IMAGE_SPEC_DOC, "caption": "str",
                   "credit": "bool — draw the credit line (default true)"},
        "example": {"type": "image_full", "caption": "The plant at dusk",
                    "image": {"query": "steel mill", "source": "wikimedia"}},
    },
    "process": {
        "description": "Editable process diagram: linear, sequential, parallel, converging, fan-out or stepped.",
        "required": ["title", "steps"],
        "optional": ["layout", "note"],
        "fields": {
            "steps": "[str | {'label': str, 'detail': str, 'lane': str|int}] (2-8)",
            "layout": f"defaults to the style's diagram_style; {' | '.join(LAYOUTS)}",
        },
        "example": {"type": "process", "title": "How evidence converges",
                    "layout": "converge", "steps": [
                        {"label": "Interviews", "detail": "User evidence"},
                        {"label": "Telemetry", "detail": "Product evidence"},
                        {"label": "Market scan", "detail": "External evidence"}]},
    },
    "map": {
        "description": "One input slide expands into a click-through country/region tour. Same-named full-bleed map pictures move with native Morph; labels stay editable.",
        "required": ["title"],
        "optional": ["countries", "regions", "projection", "camera", "zoom",
                     "highlight_mode", "highlight_color", "land_color", "ocean_color",
                     "border_color", "duration_ms", "advance_on_click", "show_labels",
                     "subtitle", "note"],
        "fields": {
            "countries": "[country name/ISO or {'country'|'region', 'label'?, 'detail'?, 'group'?, 'color'?}]; group is region-only",
            "regions": "[Africa, Europe, Asia, World, subregions or UN regions]; expands alphabetically",
            "projection": "'flat' (default) | 'globe'",
            "camera": "'overview' | 'pan' (default) | 'zoom' (35% tighter, capped at 6x)",
            "zoom": "finite number 1-6; default 2; overview forces 1",
            "highlight_mode": "'morph' (default; highlight moves with map) | 'fade' (overlay fades after arrival) | 'trail' (visited countries remain dim green)",
            "highlight_color": "#RRGGBB; default #22C55E; per-stop color overrides it",
            "land_color": "#RRGGBB or null; defaults to the theme tint",
            "ocean_color": "#RRGGBB or null; defaults to the theme alternate ground",
            "border_color": "#RRGGBB or null; defaults to the theme secondary ink",
            "duration_ms": "whole number 100-5000; default 1100",
            "advance_on_click": "strict boolean; default true",
            "show_labels": "strict boolean; default true",
            "subtitle": "default detail text for stops without their own detail",
        },
        "example": {"type": "map", "title": "Country tour", "projection": "globe",
                    "camera": "zoom", "highlight_mode": "morph",
                    "countries": [{"country": "Kenya", "detail": "East Africa"},
                                  {"country": "Japan", "detail": "East Asia"}]},
    },
    "visual": {
        "description": (
            "Concept-or-program-or-layout visual intent: pick a named visual "
            "concept and fill its roles/options, give an explicit program of "
            "ops, or author a semantic layout that is lowered to a program "
            "of editable Visual IR nodes. Exactly one of 'concept', "
            "'program' or 'layout' is required."),
        "required": [],
        "optional": ["concept", "roles", "options", "program", "layout",
                     "seed", "note"],
        "fields": {
            "concept": "named visual concept, e.g. 'theater_marquee', "
                       "'editorial_redline' or 'narrative_transit'; mutually "
                       "exclusive with 'program' and 'layout'",
            "roles": "{'role': 'str'} — content for the concept's or layout's "
                     "named roles",
            "options": "{'option': value} — concept options are catalog-validated "
                       "against the chosen concept; program/layout options are "
                       "bounded compiler hints (unknown hint keys and "
                       "coordinate-like top-level keys are ignored; coordinates "
                       "in operator props are rejected)",
            "program": "[{'id': str, 'op': str, 'props': {...}}] — explicit "
                       "visual program; mutually exclusive with 'concept' and "
                       "'layout'; unknown ops are rejected",
            "layout": "operator or list of operators (optionally nested under "
                      "'ops', 'layout', 'nodes', 'operators' or 'steps'); "
                      "semantic operators such as 'hierarchy', 'split', 'grid' "
                      "or 'focus' plus the primitive program ops; mutually "
                      "exclusive with 'concept' and 'program'; see "
                      "spec_contract()['visual']['layout'] for the operator "
                      "catalog and limits",
            "seed": ("bounded string (up to 64 chars) or integer within "
                     "+/-10^12; fixes deterministic visual variation; with "
                     "options.variation false the emitted program is "
                     "seed-independent"),
            "note": "speaker note",
        },
        "example": {"type": "visual", "concept": "theater_marquee",
                    "roles": {"eyebrow": "TONIGHT", "headline": "Opening night",
                              "detail": "Act I at eight"},
                    "options": {"density": "medium"}, "seed": 7,
                    "note": "Set the scene before the first claim."},
    },
    "end": {
        "description": "Closing slide.",
        "required": [],
        "optional": ["text", "detail", "note"],
        "fields": {"text": "str (default 'Thank you')", "detail": "str"},
        "example": {"type": "end", "text": "Questions?", "detail": "team@corp.example"},
    },
}

_ALIASES = {"split_image": "split", "bullets_slide": "bullets",
            "full_image": "image_full", "closing": "end", "thanks": "end"}

_COMMON_SLIDE_KEYS = ("style", "style_options", "theme", "transition", "animation")
for _schema in SLIDE_TYPES.values():
    for _key in _COMMON_SLIDE_KEYS:
        if _key not in _schema["optional"]:
            _schema["optional"].append(_key)
    _schema["fields"].update({
        "style": f"style name; inherits the deck style when omitted ({', '.join(sorted(STYLES))})",
        "style_options": "validated DeckStyle field overrides for this slide; see deck.style_options",
        "theme": "theme name for this slide only; restored after the slide",
        "transition": "native transition string/object; 'none' disables an inherited transition",
        "animation": "native entrance animation string/object; 'none' disables an inherited animation",
    })

_TOP_KEYS = {"theme", "title", "author", "footer", "widescreen", "language",
             "style", "style_options", "transition", "animation", "slides"}


def build_from_spec(spec: dict | str, output_path: str | Path) -> dict:
    """Build a deck from a spec dict (or JSON string); returns a summary."""
    if isinstance(spec, str):
        try:
            spec = json.loads(spec)
        except json.JSONDecodeError as exc:
            raise SpecError(f"spec_json is not valid JSON: {exc}") from exc
    if not isinstance(spec, dict):
        raise SpecError(f"spec must be a JSON object, got {type(spec).__name__}.")
    if "slides" not in spec:
        raise SpecError("spec needs a 'slides' list. Top-level keys: "
                        + ", ".join(sorted(_TOP_KEYS)) + ".")
    unknown = set(spec) - _TOP_KEYS
    warnings = []
    if unknown:
        warnings.append(f"Ignored unknown top-level keys: {sorted(unknown, key=str)}. "
                        f"Valid: {sorted(_TOP_KEYS)}.")
    slides = spec["slides"]
    if not isinstance(slides, list) or not slides:
        raise SpecError("'slides' must be a non-empty list of slide objects.")
    for key in ("title", "author", "footer", "language"):
        if key in spec and not isinstance(spec[key], str):
            raise SpecError(f"spec key '{key}' must be a string.")
    widescreen = spec.get("widescreen", True)
    if type(widescreen) is not bool:
        raise SpecError("spec key 'widescreen' must be true or false; "
                        "the layout engine is 16:9 only.")
    raw_theme = spec.get("theme")
    if raw_theme is not None and not isinstance(raw_theme, str):
        raise SpecError("spec key 'theme' must be a string. Valid themes: "
                        + ", ".join(t["name"] for t in theme_catalog()) + ".")

    try:
        theme = get_theme(raw_theme)
    except ValueError as exc:
        valid = ", ".join(t["name"] for t in theme_catalog())
        raise SpecError(f"{exc} (spec key 'theme')") from exc

    try:
        builder = DeckBuilder(
            theme=theme,
            footer=spec.get("footer", ""),
            widescreen=widescreen,
            deck_title=spec.get("title", ""),
            author=spec.get("author", ""),
            language=spec.get("language", "en-US"),
            style=spec.get("style"),
            style_options=spec.get("style_options"),
            transition=spec.get("transition"),
            animation=spec.get("animation"),
        )
    except (ValueError, TypeError, AttributeError) as exc:
        raise SpecError(f"{exc} (deck keys: 'style', 'style_options', "
                        "'transition' or 'animation')") from exc

    for i, slide_spec in enumerate(slides, 1):
        # resolve the label before the build: a non-dict entry must report
        # "slide must be an object", not "'str' has no attribute 'get'"
        label = (slide_spec.get("type", "?")
                 if isinstance(slide_spec, dict) else type(slide_spec).__name__)
        try:
            _build_one(builder, slide_spec)
        except (SpecError, BuilderError, ChartError, ImageError) as exc:
            raise SpecError(f"slides[{i - 1}] ({label}): {exc}") from exc
        except (ValueError, TypeError, IndexError, KeyError, OverflowError) as exc:
            raise SpecError(f"slides[{i - 1}] ({label}): {exc}") from exc

    out = Path(output_path)
    builder.save(out)
    return {
        "output": str(out.resolve()),
        "slides": builder.slide_count,
        "theme": theme.name,
        "style": builder.style.name,
        "warnings": warnings,
        "image_cache": str(Path.home() / ".deckwright"),
    }


def build_map(countries=None, regions=None, output_path: str | Path = "country_tour.pptx",
              *, title: str = "Country tour", theme: str | None = None,
              style: str | None = None, style_options: dict | None = None,
              projection: str = "flat", camera: str = "pan", zoom: float = 2.0,
              highlight_mode: str = "morph", highlight_color: str = "#22C55E",
              land_color: str | None = None, ocean_color: str | None = None,
              border_color: str | None = None, duration_ms: int = 1100,
              advance_on_click: bool = True, show_labels: bool = True,
              subtitle: str = "", note: str = "", footer: str = "",
              author: str = "", language: str = "en-US", group_regions: bool = False,
              transition=None, animation=None) -> dict:
    """Build a map tour through the same validated path as a JSON map slide."""
    if countries is not None and not isinstance(countries, (list, tuple)):
        raise SpecError("countries must be a list of country names, ISO codes or objects.")
    if regions is not None and not isinstance(regions, (list, tuple)):
        raise SpecError("regions must be a list of region names.")
    if type(group_regions) is not bool:
        raise SpecError("group_regions must be true or false.")
    if group_regions:
        combined = list(countries or [])
        combined.extend({"region": name, "group": True} for name in (regions or []))
        countries, regions = combined, None
    slide = {
        "type": "map", "title": title, "projection": projection, "camera": camera,
        "zoom": zoom, "highlight_mode": highlight_mode,
        "highlight_color": highlight_color, "land_color": land_color,
        "ocean_color": ocean_color, "border_color": border_color,
        "duration_ms": duration_ms, "advance_on_click": advance_on_click,
        "show_labels": show_labels, "subtitle": subtitle, "note": note,
    }
    if countries is not None:
        slide["countries"] = countries
    if regions is not None:
        slide["regions"] = regions
    if transition is not None:
        slide["transition"] = transition
    if animation is not None:
        slide["animation"] = animation
    spec = {"title": title, "author": author, "footer": footer,
            "language": language, "slides": [slide]}
    for key, value in (("theme", theme), ("style", style),
                       ("style_options", style_options)):
        if value is not None:
            spec[key] = value
    return build_from_spec(spec, output_path)


def _check_visual_semantics(spec: dict) -> None:
    """The visual slide needs exactly one visual intent, not two or none."""
    intents = {key: spec.get(key) not in (None, "", [], {})
               for key in ("concept", "program", "layout")}
    if sum(intents.values()) != 1:
        flags = ", ".join(f"{key}={value}" for key, value in intents.items())
        raise SpecError(
            "visual slide needs exactly one of 'concept', 'program' or "
            f"'layout'; got {flags}. Valid: 'concept' (a named concept with "
            "optional 'roles'/'options'/'seed'), 'program' (a list of IR ops) "
            "or 'layout' (semantic operators lowered to a program).")


def _build_one(builder: DeckBuilder, spec: dict) -> None:
    if not isinstance(spec, dict):
        raise SpecError(f"slide must be an object, got {type(spec).__name__}.")
    kind = str(spec.get("type", "")).strip().lower()
    kind = _ALIASES.get(kind, kind)
    if kind not in SLIDE_TYPES:
        raise SpecError(f"Unknown slide type {spec.get('type')!r}. Valid: "
                        f"{', '.join(sorted(SLIDE_TYPES))}.")
    schema = SLIDE_TYPES[kind]
    missing = [k for k in schema["required"] if k not in spec or spec[k] in (None, "")]
    if missing:
        raise SpecError(f"missing required key(s): {missing}. Required for "
                        f"'{kind}': {schema['required']}.")
    if kind == "visual":
        _check_visual_semantics(spec)

    map_slides = None
    visual_slide = None
    map_options = {}
    with builder.style_context(spec.get("style"), spec.get("style_options")), \
            builder.theme_context(spec.get("theme")):
        if kind == "title":
            builder.title_slide(spec["title"], spec.get("subtitle", ""),
                                spec.get("kicker", ""), spec.get("image"),
                                image_style=spec.get("image_style", "side"),
                                note=spec.get("note", ""))
        elif kind == "section":
            builder.section_slide(spec["title"], spec.get("subtitle", ""),
                                  note=spec.get("note", ""))
        elif kind == "bullets":
            builder.bullets_slide(spec["title"], spec["bullets"],
                                  note=spec.get("note", ""))
        elif kind == "split":
            builder.split_image_slide(spec["title"], spec["body"], spec["image"],
                                      image_side=spec.get("image_side", "right"),
                                      note=spec.get("note", ""),
                                      credit=bool(spec.get("credit", True)))
        elif kind == "gallery":
            builder.gallery_slide(spec["title"], spec["images"],
                                  captions=spec.get("captions"),
                                  note=spec.get("note", ""))
        elif kind == "kpi":
            builder.kpi_slide(spec["title"], spec["kpis"], note=spec.get("note", ""))
        elif kind == "chart":
            builder.chart_slide(spec["title"], spec["chart_type"],
                                categories=spec.get("categories"),
                                series=spec["series"],
                                value_suffix=spec.get("value_suffix", ""),
                                takeaways=spec.get("takeaways"),
                                legend=spec.get("legend"),
                                note=spec.get("note", ""))
        elif kind == "cards":
            builder.cards_slide(spec["title"], spec["cards"],
                                note=spec.get("note", ""))
        elif kind == "comparison":
            builder.comparison_slide(spec["title"], spec["left"], spec["right"],
                                     note=spec.get("note", ""))
        elif kind == "table":
            builder.table_slide(spec["title"], spec["headers"], spec["rows"],
                                note=spec.get("note", ""))
        elif kind == "timeline":
            builder.timeline_slide(spec["title"], spec["milestones"],
                                   note=spec.get("note", ""))
        elif kind == "quote":
            builder.quote_slide(spec["text"], spec.get("attribution", ""),
                                note=spec.get("note", ""))
        elif kind == "image_full":
            builder.image_full_slide(spec["image"], spec.get("caption", ""),
                                     note=spec.get("note", ""),
                                     credit=bool(spec.get("credit", True)))
        elif kind == "process":
            builder.process_slide(spec["title"], spec["steps"],
                                  layout=spec.get("layout"),
                                  note=spec.get("note", ""))
        elif kind == "map":
            keys = ("projection", "camera", "zoom", "highlight_mode",
                    "highlight_color", "land_color", "ocean_color", "border_color",
                    "duration_ms", "advance_on_click", "show_labels")
            map_options = {key: spec[key] for key in keys if key in spec}
            map_slides = builder.map_sequence(
                spec["title"], spec.get("countries"), spec.get("regions"),
                subtitle=spec.get("subtitle", ""), note=spec.get("note", ""),
                **map_options)
        elif kind == "visual":
            visual_slide = builder.visual_slide(spec)
        elif kind == "end":
            builder.end_slide(spec.get("text", "Thank you"), spec.get("detail", ""),
                              note=spec.get("note", ""))

    if kind == "map":
        opt = maps_mod.normalize_map_options(map_options)
        for index, slide in enumerate(map_slides or []):
            if "transition" in spec:
                transition = spec["transition"]
            elif index == 0:
                transition = {"type": "fade", "duration_ms": min(450, opt["duration_ms"]),
                              "advance_on_click": opt["advance_on_click"]}
            else:
                transition = {"type": "morph", "duration_ms": opt["duration_ms"],
                              "advance_on_click": opt["advance_on_click"]}
            if "animation" in spec:
                animation = spec["animation"]
            elif builder.animation is not None:
                animation = builder.animation
            elif opt["highlight_mode"] == "fade":
                animation = {"effect": "fade",
                             "target": [f"Deckwright Map Highlight {index + 1:02d}"],
                             "duration_ms": 350, "sequence": "together"}
            else:
                animation = None
            builder.apply_motion(slide, transition, animation)
        return

    slide = visual_slide if visual_slide is not None else \
        builder.prs.slides[builder.slide_count - 1]
    builder.apply_motion(slide, spec.get("transition", builder.transition),
                         spec.get("animation", builder.animation))



def playbook(compact: bool = False) -> dict:
    """The composition playbook; compact mode omits repeated prose."""
    if compact:
        return {
            "workflow": [
                "1. Pick theme/style; inspect schema.",
                "2. Emit one JSON spec with slides.",
                "3. Run the Python helper preflight_spec for offline checks.",
                "4. Override style/motion only where needed.",
                "5. Build once, then validate package/chart XML.",
                "6. Audit accessibility/fit and check content.",
                "7. Render every slide and inspect contact sheets.",
            ],
            "order": ["title", "kpi", "chart/bullets", "comparison/timeline", "end"],
            "rules": [
                "6-15 slides; one idea per slide; <=6 bullets.",
                "cards=facets; comparison=opposed options.",
                "Put claims in chart takeaways; add speaker notes.",
                "No coordinates/fonts/colors; use style_options.",
            ],
            "motion": [
                "Prefer 300-700ms fades; one transition family.",
                "Target title/content; sequential stagger 60-150ms.",
                "Use click only for presenter-controlled reveals.",
                "none disables inherited motion.",
            ],
            "theme_names": [t["name"] for t in theme_catalog()],
            "style_names": sorted(STYLES),
        }
    return {
        "workflow": [
            "1. Call themes and styles; pick one palette and one composition system for the deck.",
            "2. Call slide_types; it lists every archetype, common override keys and examples.",
            "3. Write ONE JSON spec with 'theme', optional 'style' and 'slides'.",
            "4. Use per-slide 'style' or 'style_options' only when a slide genuinely needs a different hierarchy.",
            "5. Add deck-level 'transition'/'animation' defaults, then override or disable them per slide.",
            "6. Run the Python helper preflight_spec for offline checks, then call the build_deck MCP tool once. Call the validate_deck_tool, audit_deck, audit_content_tool and render_deck_tool MCP tools before release; errors name the slide index, part or offending key.",
        ],
        "composition": [
            "Open with a 'title' slide; close with an 'end' slide.",
            "A tight deck is 6-15 slides, one idea per slide.",
            "A working order: title -> kpi -> bullets or chart -> comparison or timeline -> quote -> end.",
            "Use 'section' slides only for decks over ~12 slides.",
            "Use 'cards' for facets of one thing; 'comparison' for opposed options.",
            "Put the argument in chart 'takeaways', not more data.",
            "Pictures: 'split' when text carries the slide, 'gallery' for supporting photos, 'image_full' when the picture IS the slide.",
            "Use 'note' on every slide for presenter guidance.",
        ],
        "style_guidance": {
            "classic": "backward-compatible general presentations",
            "cypherphunk": "privacy, security and cipherpunk briefings",
            "corporate": "boardrooms, quarterly reviews and dense tables",
            "evil": "threat briefings and antagonist pitches",
            "good": "community, humanitarian and public-interest reports",
            "mega": "launch keynotes and poster-scale statements",
            "boring": "deliberately plain administrative decks",
        },
        "motion_guidance": [
            "Use one transition family across a deck; vary direction, not effect, for emphasis.",
            "Prefer short fades (300-700 ms). Reserve fly/wipe/zoom for one focal object.",
            "Default animation target 'content' excludes title, kicker and footer.",
            "Use sequence 'sequential' with stagger_ms 60-150 for a measured reveal.",
            "Use sequence 'click' only when the presenter must control each reveal.",
            "Set transition or animation to 'none' on a slide to disable an inherited default.",
        ],
        "theme_guidance": {t["name"]: t["description"] for t in theme_catalog()},
        "anti_patterns": [
            "Do not stack every archetype on every slide; one per slide.",
            "Do not put more than ~6 bullets on a slide; split it.",
            "Do not invent keys or slide types; the schema is the whole vocabulary.",
            "Do not write coordinates, fonts or colors; use style_options for deliberate exceptions.",
            "Do not animate every decorative rule; target title/content or exact shapes.",
        ],
    }


def spec_contract(compact: bool = False) -> dict:
    """The whole contract; compact mode keeps keys and omits prose/examples."""
    from .composition import (MAX_ANNOTATIONS, MAX_DEPTH, MAX_PROGRAM_OPS,
                              MAX_TEXTS, PROGRAM_OPS_ORDER, SEMANTIC_OPS_ORDER)
    from .concepts import concept_catalog
    from .visual_ir import VISUAL_OPS

    semantic = list(SEMANTIC_OPS_ORDER)
    primitive = list(PROGRAM_OPS_ORDER)
    layout = {
        "operators": semantic + [op for op in primitive if op != "chart"],
        "semantic_operators": semantic,
        "program_operators": primitive,
        "required": ["layout"],
        "optional": ["roles", "options", "seed", "note"],
    }
    if not compact:
        layout.update({
            "limits": {"program": MAX_PROGRAM_OPS, "depth": MAX_DEPTH,
                       "texts": MAX_TEXTS, "annotations": MAX_ANNOTATIONS},
            "fields": {
                "layout": "an operator object, a list of them, or an object "
                          "with an 'ops', 'layout', 'nodes', 'operators' or "
                          "'steps' list; references name declared operator "
                          "IDs or role names",
                "roles": "{'role': content}; content fills semantic text roles",
                "options": "{'option': value}; layout compiler limits and "
                           "variation hints (unknown hint keys and "
                           "coordinate-like top-level keys are ignored; "
                           "coordinates in operator props are rejected)",
                "seed": "finite string/int seed for deterministic variation; "
                        "variation false ignores the seed for emitted geometry",
            },
            "example": {
                "layout": [{"op": "hierarchy", "roles": ["eyebrow", "headline"]},
                           {"op": "ground", "fill": "tint"}],
                "roles": {"eyebrow": "TONIGHT", "headline": "Opening night"},
                "seed": 7,
            },
        })
    visual = {"concepts": concept_catalog(compact=compact),
              "operators": list(VISUAL_OPS),
              "semantic_operators": semantic,
              "composition_operators": layout["operators"],
              "layout": layout}
    if compact:
        common = {
            "style": "style name; inherits deck style",
            "style_options": "validated DeckStyle overrides",
            "theme": "theme name for this slide only",
            "transition": "transition string/object; none disables",
            "animation": "entrance string/object; none disables",
        }
        slides = {
            name: {"required": schema["required"],
                   "optional": [k for k in schema["optional"]
                                if k not in _COMMON_SLIDE_KEYS]}
            for name, schema in SLIDE_TYPES.items()
        }
        return {
            "deck": {"required": ["slides"],
                     "optional": ["theme", "title", "author", "footer", "language",
                                  "style", "style_options", "transition", "animation",
                                  "widescreen"],
                     "theme_names": [t["name"] for t in theme_catalog()],
                     "style_names": sorted(STYLES),
                     "chart_types": list(CHART_TYPES),
                     "style_option_keys": [r["key"] for r in style_option_schema()],
                     "motion": motion_catalog(compact=True)},
            "common_slide_keys": common,
            "slides": slides,
            "map": maps_mod.map_catalog(compact=True),
            "visual": visual,
            "qa": {
                "workflow": [
                    "Python helper: preflight_spec (offline check)",
                    "MCP tool: build_deck (build once)",
                    "MCP tool: validate_deck_tool (package/chart XML)",
                    "MCP tool: audit_deck (accessibility/fit)",
                    "MCP tool: audit_content_tool (content QA)",
                    "MCP tool: render_deck_tool (visual QA)",
                ],
                "helpers": ["validate_ooxml", "validate_chart_parts", "validate_deck",
                            "audit_deck", "qa_deck", "extract_deck_text",
                            "audit_content", "render_deck"],
                "cli": ["validate", "audit", "qa", "text", "content-check", "render"],
                "render_backends": ["auto", "powerpoint", "libreoffice"],
            },
        }
    return {
        "deck": {"required": ["slides"],
                 "optional": ["theme", "title", "author", "footer", "language",
                              "style", "style_options", "transition", "animation",
                              "widescreen"],
                 "theme_names": [t["name"] for t in theme_catalog()],
                 "default_theme": DEFAULT_THEME,
                 "style_names": sorted(STYLES),
                 "default_style": DEFAULT_STYLE,
                 "style_options": style_option_schema(),
                 "motion": motion_catalog(),
                 "chart_types": list(CHART_TYPES)},
        "styles": style_catalog(),
        "slides": SLIDE_TYPES,
        "map": maps_mod.map_catalog(compact=False),
        "visual": visual,
        "qa": {
            "workflow": [
                "Python helper: preflight_spec (offline check)",
                "MCP tool: build_deck (build once)",
                "MCP tool: validate_deck_tool (package/chart XML)",
                "MCP tool: audit_deck (accessibility/fit)",
                "MCP tool: audit_content_tool (content QA)",
                "MCP tool: render_deck_tool (visual QA)",
            ],
            "helpers": ["validate_ooxml", "validate_chart_parts", "validate_deck",
                        "audit_deck", "qa_deck", "extract_deck_text",
                        "audit_content", "render_deck"],
            "cli": ["validate", "audit", "qa", "text", "content-check", "render"],
            "render_backends": ["auto", "powerpoint", "libreoffice"],
            "rules": [
                "Package/chart validation is read-only and separate from build timing.",
                "Audit contrast/fit/alt text and content before rendering.",
                "PowerPoint is the motion/layout/section compatibility oracle.",
                "LibreOffice is a portable visual fallback, not slideshow proof.",
            ],
        },
    }


