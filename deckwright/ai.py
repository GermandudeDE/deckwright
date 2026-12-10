"""Deterministic, offline helpers for agents using Deckwright.

The helpers expose a small contract, compact catalogs, conservative style and
motion recommendations, buildable examples, and actionable error repairs.
They only read Deckwright's existing catalogs/schema: no network, LLM, random
state, or additional dependency is involved.  Every result is fresh,
JSON-serializable data; caller input and echoed errors are bounded.
"""

from __future__ import annotations

import copy
import re

from .charts import CHART_TYPES
from .maps import map_catalog
from .motion import motion_catalog, normalize_animation, normalize_transition
from .spec import SLIDE_TYPES, playbook, spec_contract
from .concepts import concept_catalog
from .visual_ir import SCENE_STACK_KEYS, VISUAL_OPS
from .styles import DEFAULT_STYLE, style_catalog, style_option_schema
from .theme import DEFAULT_THEME, theme_catalog
from .procedural_scenes import scene_catalog as scene_catalog_data
_TEXT_LIMIT = 240
_ERROR_LIMIT = 480
_MAX_ALTERNATIVES = 3
_MAX_FIXES = 4
_STOP_WORDS = {
    "a", "an", "and", "for", "from", "in", "into", "of", "on", "or", "the",
    "to", "with", "deck", "presentation", "slide", "slides", "talk",
}

# One compact layout recipe, shared by the grammar contract, quick contract,
# compact catalog, examples and repair guide.  It is deliberately small and
# completely offline-buildable; operators and limits are read from live source.
_LAYOUT_EXAMPLE = {
    "type": "visual",
    "layout": [
        {"op": "hierarchy", "roles": ["eyebrow", "headline"]},
        {"op": "ground", "fill": "tint"},
    ],
    "roles": {"eyebrow": "TONIGHT", "headline": "Opening night"},
    "seed": 7,
}


def _layout_example() -> dict:
    """Return a fresh copy of the shared compact layout example."""
    return copy.deepcopy(_LAYOUT_EXAMPLE)

# Advisory cues, not a second catalog. Names, descriptions, pairings and all
# emitted vocabulary are resolved from the live catalogs above.
_STYLE_CUES = {
    "classic": ("general company overview update", "all stakeholders team", "neutral conventional"),
    "minimal": ("simple clean restrained", "small focused audience", "minimal quiet understated"),
    "editorial": ("editorial report essay research story", "readers analysts", "thoughtful literary narrative"),
    "swiss": ("poster graphic manifesto", "large public audience", "bold graphic direct"),
    "terminal": ("terminal console engineering developer", "engineers developers", "technical utilitarian"),
    "frame": ("portfolio presentation plate", "reviewers clients", "elegant balanced formal"),
    "cinematic": ("cinematic keynote visual story", "conference audience", "dramatic immersive bold"),
    "cypherphunk": ("security privacy cyber cipher encryption", "security engineers technical", "technical clandestine"),
    "corporate": ("boardroom quarterly business finance enterprise review", "executives boardroom board investors clients", "formal professional concise"),
    "evil": ("threat adversary villain risk incident", "opponents security leadership", "severe threatening dramatic"),
    "good": ("community humanitarian public interest nonprofit care", "community volunteers public", "hopeful warm compassionate"),
    "mega": ("launch product keynote campaign", "conference customers investors", "bold energetic exciting"),
    "boring": ("administrative plain routine status compliance", "staff administrators", "plain neutral utilitarian"),
    "dossier": ("investigation case file evidence forensic", "investigators legal reviewers", "serious precise confidential"),
    "risograph": ("workshop zine print creative playful", "workshop artists creatives", "playful handmade energetic"),
    "newsroom": ("news live briefing update headline", "journalists public executives", "urgent direct editorial"),
    "observatory": ("science scientific field research climate data", "scientists researchers", "analytical precise technical"),
    "carnival": ("event festival community celebration party", "attendees community", "festive playful exuberant"),
    "legal": ("legal contract compliance regulation policy", "legal counsel compliance executives", "formal precise serious"),
    "classroom": ("teaching training lesson education workshop", "students learners trainees", "friendly educational encouraging"),
    "museum": ("museum exhibition art portfolio gallery", "visitors curators clients", "quiet refined minimal"),
    "civic-hearing": ("public hearing civic consultation government record", "residents community officials", "open accountable formal"),
    "industrial-safety": ("industrial safety hazard workplace incident prevention", "workers safety officers operations", "direct urgent practical"),
    "culinary-workshop": ("cooking culinary recipe tasting food workshop", "cooks learners diners", "warm sensory practical"),
    "fashion-lookbook": ("fashion lookbook collection apparel design brand", "buyers editors clients", "quiet premium editorial"),
    "field-notes": ("ecology expedition field research nature survey", "field teams researchers conservation", "observational precise rugged"),
    "arcade": ("game arcade gameplay design play interactive", "players developers creatives", "playful energetic retro"),
    "hotel-concierge": ("hotel hospitality concierge travel luxury guest", "guests travelers clients", "refined welcoming premium"),
    "repair-cafe": ("repair cafe right to repair reuse fix maintenance", "community volunteers makers", "friendly practical hopeful"),
    "transit-map": ("public transport transit map wayfinding route bus rail", "commuters passengers public", "diagrammatic direct navigational"),
    "type-specimen": ("typography type specimen lettering font design workshop", "designers typographers students", "bold graphic experimental"),
    "flight-deck": ("aviation flight deck mission operations aircraft cockpit", "pilots operators mission teams", "technical precise disciplined"),
    "seed-bank": ("seed bank agriculture conservation accession crops biodiversity", "growers researchers conservation", "patient careful catalog"),
    "flex-magazine": ("magazine masthead cover show off editorial poster", "readers audiences", "bold expressive graphic"),
    "swiss-asymmetry": ("swiss grid asymmetric circle international typography", "designers public audiences", "strict bold graphic"),
    "neo-brutalist": ("brutalist neo brutal loud neon punk protest", "creatives young audiences", "loud raw energetic"),
    "red-pen": ("editing red pen copy correction before after writing", "writers editors reviewers", "direct editorial precise"),
    "synthwave": ("synthwave neon retro future sunset grid", "gamers creatives audiences", "nostalgic electric dramatic"),
    "data-story": ("data story finding proof chart insight", "analysts executives", "clear evidence focused"),
    "broadsheet": ("newspaper broadsheet newsprint editorial columns", "readers journalists", "literary authoritative"),
    "bauhaus": ("bauhaus geometric primary color design workshop", "designers students", "playful structured bold"),
    "blueprint-spec": ("blueprint technical drawing specification diagram", "engineers architects", "technical precise drafting"),
    "encore": ("encore repeated typography maximal curtain show", "conference audiences", "exuberant theatrical"),
    "art-deco": ("art deco gold navy symmetry sunburst luxury", "guests executives", "elegant geometric premium"),
    "overprint": ("risograph overprint translucent ink off register", "artists creatives", "handmade playful experimental"),
    "starburst": ("starburst comic book cut bold yellow red", "audiences creatives", "loud playful dramatic"),
    "code-review": ("code review terminal lint developer console", "developers engineers", "technical direct precise"),
    "negative-space": ("negative space one idea minimal silence", "focused audiences", "quiet restrained minimal"),
    "route-story": ("route story transit map wayfinding narrative", "commuters teams", "diagrammatic navigational"),
    "taxonomy": ("taxonomy classification columns categories explainer", "learners analysts", "structured colorful clear"),
    "bold-index": ("giant number extreme scale index bold statement", "large audiences", "bold graphic direct"),
    "maximum-confetti": ("maximum confetti party celebration maximal", "party audiences", "exuberant energetic colorful"),
    "warp-drive": ("warp speed space drive acceleration cinematic", "conference audiences", "fast immersive dramatic"),
    "spreadsheet-noir": ("spreadsheet noir finance data warning matrix", "analysts executives", "dramatic data driven"),
    "chrome-future": ("chrome future shiny orbital gradient polished", "technology audiences", "futuristic premium polished"),
    "system-overload": ("system overload glitch rgb scanline terminal", "technical audiences", "chaotic technical experimental"),
    "neon-fireworks": ("neon fireworks celebration purple confetti", "event audiences", "festive celebratory exuberant"),
}


def _text(value, limit: int = _TEXT_LIMIT) -> str:
    """Bound work and output even when a caller supplies a huge value."""
    raw = "" if value is None else str(value)
    return " ".join(raw[: limit * 3].split())[:limit]


def _tokens(value: str) -> set[str]:
    out = set()
    for token in re.findall(r"[a-z0-9]+", value.casefold())[:60]:
        if token in _STOP_WORDS:
            continue
        if len(token) > 4 and token.endswith("ies"):
            token = token[:-3] + "y"
        elif len(token) > 3 and token.endswith("s") and not token.endswith("ss"):
            token = token[:-1]
        out.add(token)
    return out


def _phrases(value: str) -> tuple[str, ...]:
    """Split the space/comma-separated advisory cue groups into keywords."""
    return tuple(value.replace(",", " ").split())


def _hits(text: str, phrases: tuple[str, ...]) -> list[str]:
    padded = f" {_text(text).casefold()} "
    return [phrase for phrase in phrases if f" {phrase} " in padded]


def _catalog() -> dict:
    """Compact, lossless-for-selection catalog data with fresh containers."""
    themes = [
        {"name": row["name"], "description": row["description"],
         "default_style": row["default_style"]}
        for row in theme_catalog()
    ]
    styles = [
        {"name": row["name"], "description": row["description"],
         "recommended_themes": list(row["recommended_themes"])}
        for row in style_catalog()
    ]
    map_info = map_catalog(compact=True)
    return {
        "defaults": {"theme": DEFAULT_THEME, "style": DEFAULT_STYLE},
        "themes": themes,
        "styles": styles,
        "slide_types": [
            {"type": name, "required": list(schema["required"]),
             "optional": list(schema["optional"])}
            for name, schema in SLIDE_TYPES.items()
        ],
        "chart_types": list(CHART_TYPES),
        "style_option_keys": [row["key"] for row in style_option_schema()],
        "motion": {k: v for k, v in motion_catalog(compact=True).items()
                   if k != "limits"},
        "map": {
            "projections": map_info["projections"],
            "camera_modes": map_info["camera_modes"],
            "highlight_modes": map_info["highlight_modes"],
            "defaults": map_info["defaults"],
            "regions": [row["name"] for row in map_info["regions"]],
            "country_count": map_info["country_count"],
        },
        "concepts": concept_catalog(compact=True),
        "visual_operators": list(VISUAL_OPS),
        "layout": {"example": _layout_example()},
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


def quick_contract() -> dict:
    """Return the smallest useful schema/workflow summary for an agent.

    Use ``compact_catalog()`` for descriptions, ``spec_examples()`` for whole
    documents, and ``repair_guide(error)`` after a failed build.
    """
    contract = spec_contract(compact=True)
    deck = contract["deck"]
    guide = playbook(compact=True)
    return {
        "workflow": list(guide["workflow"]),
        "rules": list(guide["rules"]),
        "defaults": {"theme": DEFAULT_THEME, "style": DEFAULT_STYLE},
        "deck": {
            "required": list(deck["required"]),
            "optional": list(deck["optional"]),
            "theme_names": list(deck["theme_names"]),
            "style_names": list(deck["style_names"]),
            "chart_types": list(deck["chart_types"]),
            "style_option_keys": list(deck["style_option_keys"]),
        },
        "common_slide_keys": dict(contract["common_slide_keys"]),
        "slides": {
            name: {"required": list(schema["required"]),
                   "optional": list(schema["optional"])}
            for name, schema in contract["slides"].items()
        },
        "motion": {k: v for k, v in motion_catalog(compact=True).items()
                   if k != "limits"},
        "map": contract["map"],
        "motion_rules": list(guide["motion"]),
        "qa": dict(contract["qa"]),
        "concepts": [{"name": row["name"], "required_roles": list(row["required_roles"])}
                     for row in concept_catalog(compact=True)],
        "visual_operators": list(VISUAL_OPS),
        "layout": {"example": _layout_example()},
        "helpers": ["preflight_spec", "compact_catalog", "style_advisor", "motion_advisor",
                    "map_catalog", "build_map", "spec_examples", "repair_guide",
                    "validate_deck", "audit_deck", "qa_deck", "audit_content",
                    "extract_deck_text", "render_deck", "concept_catalog",
                    "concept_advisor", "normalize_visual_spec", "validate_visual_spec",
                    "build_visual_slide", "visual_contract", "scene_catalog"],
    }


def compact_catalog() -> dict:
    """Return bounded names/descriptions and valid values from live catalogs."""
    return _catalog()


def visual_contract(compact: bool = True) -> dict:
    """Return the bounded semantic-layout grammar used by visual slides.

    Compact mode publishes the exact operator names, compiler limits, the
    exclusive visual intents and one small buildable layout recipe.  Full mode
    adds field prose and the procedural scene names; every value is derived
    from live source and returned in fresh, JSON-safe containers.
    """
    from .composition import (MAX_ANNOTATIONS, MAX_DEPTH, MAX_PROGRAM_OPS, MAX_TEXTS,
                              PROGRAM_OPS_ORDER, SEMANTIC_OPS_ORDER)
    semantic = list(SEMANTIC_OPS_ORDER)
    program = list(PROGRAM_OPS_ORDER)
    contract = {
        "exactly_one": ["concept", "program", "layout"],
        "workflow": [
            "Python helper: visual_contract (layout grammar)",
            "Python helper: preflight_spec (offline layout validation)",
            "CLI: visual-contract, check, build",
            "MCP tool: visual_contract_tool, preflight_spec_tool, build_deck",
        ],
        "semantic_operators": semantic,
        "program_operators": program,
        "composition_operators": semantic + [op for op in program if op != "chart"],
        "limits": {
            "program": MAX_PROGRAM_OPS, "depth": MAX_DEPTH,
            "texts": MAX_TEXTS, "annotations": MAX_ANNOTATIONS,
        },
        "fields": {"required": ["layout"],
                   "optional": ["roles", "options", "seed", "note"]},
        "example": _layout_example(),
        "rules": [
            "Use exactly one of concept, program or layout on a visual slide.",
            "Concepts are accelerated recipes; a layout composes the same IR.",
            "Concept options are catalog-validated; program/layout options are bounded compiler hints.",
            "Describe intent with anchors, scales, priorities and named roles.",
            "Shape ops use rotation; illustration ops keep transform rotation, flips and clips.",
            "At most 32 semantic operators are allowed, including nested children.",
            "Arbitrary coordinates, unknown operators and unbounded values are rejected.",
        ],
        "effects": ["runs", "gradient", "shadow", "pattern", "transform",
                    "scene_stack", "full_bleed"],
        "scene_stack": {"keys": sorted(SCENE_STACK_KEYS), "layers": [1, 4]},
        "helpers": ["visual_contract", "scene_catalog", "compile_layout",
                    "normalize_visual_spec", "validate_visual_spec", "preflight_spec"],
    }
    if not compact:
        contract["fields"]["descriptions"] = {
            "layout": "an operator object, a list of them, or an object with an 'ops' list",
            "roles": "{'role': content}; content fills semantic text roles",
            "options": "concept options are catalog-validated; program/layout options are bounded compiler hints (unknown hint keys are ignored)",
            "seed": "a bounded string or integer for deterministic variation",
        }
        contract["scene_names"] = [row["name"]
                                   for row in scene_catalog_data(compact=True)["scenes"]]
    return contract


def _slide_order(query: str) -> list[str]:
    if any(word in query for word in ("comparison", " versus ", " vs ", "build vs buy")):
        return ["title", "comparison", "table", "end"]
    if any(word in query for word in ("timeline", "roadmap", "rollout", "milestone")):
        return ["title", "kpi", "timeline", "bullets", "end"]
    if any(word in query for word in ("teach", "training", "lesson", "workshop", "education")):
        return ["title", "section", "bullets", "cards", "quote", "end"]
    if any(word in query for word in ("security", "threat", "risk", "incident", "privacy")):
        return ["title", "kpi", "bullets", "cards", "timeline", "end"]
    if any(word in query for word in ("launch", "keynote", "pitch", "campaign")):
        return ["title", "kpi", "chart", "cards", "end"]
    return ["title", "kpi", "chart", "bullets", "end"]


def style_advisor(task, audience=None, tone=None) -> dict:
    """Rank existing styles/themes using bounded, deterministic keyword cues.

    The returned ``style`` and ``theme`` are catalog names and ``slide_order``
    contains only valid slide types. Ties prefer the default style, then the
    catalog order; alternatives never contain invented presets.
    """
    task_text, audience_text, tone_text = map(_text, (task, audience, tone))
    query = f"{task_text} {audience_text} {tone_text}".casefold()
    styles = _catalog()["styles"]
    themes = _catalog()["themes"]
    ranked = []
    for index, style in enumerate(styles):
        name = style["name"]
        groups = _STYLE_CUES.get(name, ("", "", ""))
        task_hits = _hits(task_text, _phrases(groups[0]))
        audience_hits = _hits(audience_text, _phrases(groups[1]))
        tone_hits = _hits(tone_text, _phrases(groups[2]))
        description_tokens = _tokens(f"{name} {style['description']}")
        overlap = _tokens(task_text) & description_tokens
        score = (2 * len(overlap) + 4 * len(task_hits) +
                 5 * len(audience_hits) + 5 * len(tone_hits))
        if name == DEFAULT_STYLE and not score:
            score = 1
        reasons = []
        if overlap:
            reasons.append("Task matches catalog terms: " + ", ".join(sorted(overlap)[:4]) + ".")
        for label, hits in (("Task", task_hits), ("Audience", audience_hits),
                            ("Tone", tone_hits)):
            if hits:
                reasons.append(f"{label} cue: {hits[0]}.")
        if not reasons:
            reasons.append("No specific cue; use Deckwright's default style.")
        ranked.append({"row": style, "index": index, "score": score,
                       "reasons": reasons[:2]})
    ranked.sort(key=lambda item: (-item["score"],
                                  item["row"]["name"] != DEFAULT_STYLE,
                                  item["index"]))
    best = ranked[0]
    style = best["row"]
    theme_by_name = {row["name"]: row for row in themes}
    pairings = list(style["recommended_themes"])
    pairings.extend(row["name"] for row in themes if row["name"] not in pairings)
    query_tokens = _tokens(query)
    theme_scores = []
    for index, name in enumerate(pairings):
        row = theme_by_name.get(name)
        if row is None:
            continue
        score = (3 if name in style["recommended_themes"] else 0)
        score += 2 * len(query_tokens & _tokens(row["description"]))
        theme_scores.append((score, index, row))
    theme_scores.sort(key=lambda item: (-item[0], item[1]))
    theme = theme_scores[0][2]
    theme_reason = ("Recommended pairing for this style in the style catalog."
                    if theme_scores[0][0] == 3 else
                    "Best catalog-description match for the task and audience.")
    return {
        "task": task_text,
        "audience": audience_text,
        "tone": tone_text,
        "style": style["name"],
        "theme": theme["name"],
        "style_description": style["description"],
        "theme_description": theme["description"],
        "why": best["reasons"],
        "theme_reason": theme_reason,
        "recommended_themes": list(style["recommended_themes"]),
        "alternatives": [
            {"style": item["row"]["name"],
             "description": item["row"]["description"]}
            for item in ranked[1:1 + _MAX_ALTERNATIVES]
        ],
        "slide_order": _slide_order(query),
    }


_MOTION_PROFILES = (
    (("none", "no motion", "no animation", "disable motion", "static",
      "reduced motion", "motion sensitive", "accessible"),
     "still", {"type": "none"}, {"effect": "none"},
     "No motion is the safest choice for motion-sensitive viewers or static delivery."),
    (("map", "morph", "country tour", "countries", "globe", "pan across"),
     "map-tour", {"type": "morph", "duration_ms": 1100}, {"effect": "none"},
     "Morph moves one same-named map picture between country-focused frames."),
    (("click", "presenter controlled", "reveal on click", "step by step"),
     "controlled-reveal",
     {"type": "fade", "duration_ms": 450},
     {"effect": "fade", "target": "content", "duration_ms": 400,
      "sequence": "click", "stagger_ms": 120},
     "Click sequencing lets the presenter control each evidence reveal."),
    (("emphasis", "emphasize", "highlight", "focus", "dramatic"),
     "emphasis",
     {"type": "fade", "duration_ms": 350},
     {"effect": "zoom", "target": "title", "duration_ms": 350,
      "sequence": "together"},
     "A restrained fade plus one title zoom creates emphasis without animating furniture."),
    (("energetic", "exciting", "playful", "launch", "celebration"),
     "energetic",
     {"type": "push", "direction": "left", "duration_ms": 550},
     {"effect": "fly", "target": "content", "duration_ms": 400,
      "sequence": "sequential", "stagger_ms": 100, "direction": "up"},
     "Short directional motion supports an energetic launch while keeping one transition family."),
    (("directional", "progress", "process", "wipe"),
     "directional",
     {"type": "wipe", "direction": "left", "duration_ms": 650},
     {"effect": "wipe", "target": "content", "duration_ms": 500,
      "sequence": "sequential", "stagger_ms": 120, "direction": "left"},
     "One wipe direction reinforces process and progression."),
    (("reveal", "sequential", "list", "build", "storytelling"),
     "sequential-reveal",
     {"type": "fade", "duration_ms": 550},
     {"effect": "fade", "target": "content", "duration_ms": 450,
      "sequence": "sequential", "stagger_ms": 120},
     "Sequential fades reveal evidence at a measured reading pace."),
    (("minimal", "quiet", "appear", "instant"),
     "minimal",
     {"type": "cut", "duration_ms": 300},
     {"effect": "appear", "target": "content", "duration_ms": 100,
      "sequence": "together"},
     "Cuts and instant appearances add structure without visual travel."),
)


def motion_advisor(goal) -> dict:
    """Return valid transition/animation objects for a bounded natural-language goal."""
    goal_text = _text(goal)
    lowered = f" {goal_text.casefold()} "
    selected = None
    for phrases, label, transition, animation, reason in _MOTION_PROFILES:
        if any(f" {phrase} " in lowered for phrase in phrases):
            selected = (label, transition, animation, reason)
            break
    if selected is None:
        selected = (
            "calm-default",
            {"type": "fade", "duration_ms": 600},
            {"effect": "fade", "target": "content", "duration_ms": 450,
             "sequence": "together", "stagger_ms": 90},
            "A short fade is the conservative default for professional presentations.",
        )
    label, transition, animation, reason = selected
    normalized_transition = normalize_transition(transition) or {"type": "none"}
    normalized_animation = normalize_animation(animation) or {
        "effect": "none", "sequence": "together"}
    return {
        "goal": goal_text,
        "profile": label,
        "transition": normalized_transition,
        "animation": normalized_animation,
        "spec": {"transition": normalized_transition,
                 "animation": normalized_animation},
        "why": reason,
        "guidance": [
            "Keep one transition family across the deck.",
            "Prefer title/content targets; use kicker/footer only for deliberate furniture motion.",
            "Use 'none' per slide to disable inherited motion.",
        ],
    }


def spec_examples() -> dict:
    """Return five complete, offline-buildable specs keyed by use case."""
    return {
        "general": {
            "theme": "blueprint", "style": "classic", "title": "Quarterly review",
            "slides": [
                {"type": "title", "title": "Quarterly review", "subtitle": "Platform team",
                 "note": "Open with the decision this review supports."},
                {"type": "kpi", "title": "At a glance", "kpis": [
                    {"value": "99.9%", "label": "uptime", "delta": "+0.2"}]},
                {"type": "chart", "title": "Traffic", "chart_type": "line",
                 "categories": ["Q1", "Q2", "Q3"],
                 "series": [{"name": "Requests (M)", "values": [42, 51, 63]}],
                 "takeaways": ["Growth accelerated in Q3"]},
                {"type": "bullets", "title": "Decision", "bullets": [
                    "Approve the capacity plan", ["Review again next quarter", 1]]},
                {"type": "end", "text": "Questions?", "detail": "platform@example.com"},
            ],
        },
        "comparison": {
            "theme": "graphite", "style": "corporate", "title": "Build vs buy",
            "slides": [
                {"type": "title", "title": "Build vs buy", "subtitle": "Decision brief"},
                {"type": "comparison", "title": "Two viable paths",
                 "left": {"title": "Build", "items": ["Full control", "Six months"]},
                 "right": {"title": "Buy", "items": ["Fast start", "Vendor dependency"]}},
                {"type": "table", "title": "Decision criteria",
                 "headers": ["Criterion", "Build", "Buy"],
                 "rows": [["Time to value", "6 months", "2 weeks"],
                          ["Control", "High", "Medium"]]},
                {"type": "end", "text": "Recommendation", "detail": "Buy for the pilot"},
            ],
        },
        "technical": {
            "theme": "signal", "style": "cypherphunk", "title": "Security review",
            "style_options": {"title_max_pt": 34},
            "slides": [
                {"type": "title", "title": "Security review", "kicker": "Q3 / PLATFORM"},
                {"type": "kpi", "title": "Exposure", "kpis": [
                    {"value": "2", "label": "critical findings", "delta": "-3"}]},
                {"type": "bullets", "title": "Priority risks", "bullets": [
                    "Rotate legacy service keys", "Restrict administrative access"]},
                {"type": "timeline", "title": "Remediation", "milestones": [
                    {"date": "Week 1", "label": "Contain"},
                    {"date": "Week 3", "label": "Verify"}]},
                {"type": "end", "text": "Decision", "detail": "Approve remediation plan"},
            ],
        },
        "teaching": {
            "theme": "orchard", "style": "classroom", "title": "Soil and water",
            "transition": "fade", "animation": "fade",
            "slides": [
                {"type": "title", "title": "Soil and water", "subtitle": "A field lesson"},
                {"type": "section", "title": "Observe", "subtitle": "Start with evidence"},
                {"type": "cards", "title": "Three soil properties", "cards": [
                    {"title": "Texture", "items": ["Sand, silt and clay"]},
                    {"title": "Structure", "items": ["How particles bind"]},
                    {"title": "Moisture", "items": ["Water held for roots"]}]},
                {"type": "quote", "text": "Look closely before drawing a conclusion.",
                 "attribution": "Field notebook"},
                {"type": "end", "text": "Discuss", "detail": "Which plot retained more water?",
                 "animation": "none"},
            ],
        },
        "layout": {
            "theme": "blueprint", "style": "classic", "title": "Composition study",
            "slides": [
                {"type": "title", "title": "Composition study",
                 "subtitle": "A semantic layout"},
                _layout_example(),
                {"type": "end", "text": "Questions?"},
            ],
        },
    }


def _valid_options(category: str, key: str | None) -> dict:
    catalog = _catalog()
    if category == "slide_type":
        return {"slide_types": [row["type"] for row in catalog["slide_types"]]}
    if category == "visual":
        from .composition import PROGRAM_OPS_ORDER, SEMANTIC_OPS_ORDER
        return {
            "concepts": [row["name"] for row in catalog["concepts"]],
            "visual_operators": catalog["visual_operators"],
            "semantic_operators": list(SEMANTIC_OPS_ORDER),
            "program_operators": list(PROGRAM_OPS_ORDER),
            "layout": _layout_example(),
        }
    if category == "map":
        return {"projections": catalog["map"]["projections"],
                "camera_modes": catalog["map"]["camera_modes"],
                "highlight_modes": catalog["map"]["highlight_modes"],
                "regions": catalog["map"]["regions"]}
    if category == "theme":
        return {"themes": [row["name"] for row in catalog["themes"]]}
    if category == "style":
        out = {"styles": [row["name"] for row in catalog["styles"]],
               "style_option_keys": catalog["style_option_keys"]}
        if key:
            row = next((row for row in style_option_schema() if row["key"] == key), None)
            if row and "allowed" in row:
                out[key] = row["allowed"]
        return out
    if category == "transition":
        return {"transitions": catalog["motion"]["transitions"],
                "directions": catalog["motion"]["directions"]}
    if category == "animation":
        return {"animations": catalog["motion"]["animations"],
                "directions": catalog["motion"]["directions"],
                "targets": catalog["motion"]["targets"],
                "sequences": catalog["motion"]["sequences"]}
    if category == "chart":
        return {"chart_types": catalog["chart_types"]}
    return {}


def repair_guide(error) -> dict:
    """Translate a build/validation/audit error into bounded repair actions.

    ``error`` may be an exception or a string. Slide indexes from Deckwright
    errors remain zero-based; ``slide_number`` is the corresponding human
    one-based number. Unknown errors receive a safe diagnostic fallback.
    """
    message = _text(error, _ERROR_LIMIT)
    lower = message.casefold()
    category = "unknown"
    fixes = ["Read the named location and compare it with quick_contract().",
             "Use a matching example from spec_examples(), then rebuild once."]
    key = None

    required = re.search(r"missing required key\(s\):\s*\[([^\]]+)\]", message, re.I)
    if required:
        keys = re.findall(r"['\"]([^'\"]+)['\"]", required.group(1))
        key = keys[0] if keys else None
    else:
        named = re.search(r"(?:unknown (?:style_option|transition key|animation key)\(s\)|spec key)\s*:?\s*\[?['\"]([^'\"]+)", message, re.I)
        if named:
            key = named.group(1)
        else:
            named = re.search(r"\b(?:style_options|transition|animation)\.([a-z_]+)", message, re.I)
            key = named.group(1) if named else None

    if any(term in lower for term in ("not valid json", "jsondecodeerror")):
        category = "json"
        fixes = ["Remove comments and trailing commas; use strict JSON.",
                 "Pass one JSON object, not a JSON array or scalar."]
    elif "widescreen" in lower and ("16:9" in lower or "4:3" in lower):
        category = "layout"
        fixes = ["Remove 'widescreen' or set it to true; the layout engine is 16:9 only."]
    elif any(term in lower for term in ("contrast", "alt text", "overflow", "readable floor", "audit")):
        category = "audit"
        if "contrast" in lower:
            fixes = ["Use a catalog theme and remove low-contrast custom colors.",
                     "Keep normal text at 4.5:1 and large text at 3:1 contrast.",
                     "Re-run audit_deck after rebuilding."]
        elif "overflow" in lower or "floor" in lower:
            fixes = ["Shorten or split the content; keep at most about six bullets.",
                     "Use style_options to adjust type scale only within catalog limits.",
                     "Re-run audit_deck after rebuilding."]
        else:
            fixes = ["Use valid picture/chart/table specs so Deckwright can add descriptions.",
                     "Add meaningful titles, captions, takeaways or notes.",
                     "Re-run audit_deck after rebuilding."]
    elif "animation.target" in lower or ("animation" in lower and "shape" in lower):
        category = "animation"
        fixes = ["Use target 'title', 'content', 'all', 'kicker', 'footer', or exact shape names.",
                 "Shape indexes are 1-based and must not exceed the final slide shape count.",
                 "Prefer role targets when slide geometry may change."]
    elif "transition" in lower:
        category = "transition"
        fixes = ["Use a transition string or object with a catalog type.",
                 "Keep duration_ms within 100-5000 and direction left/right/up/down.",
                 "Use 'none' to disable an inherited transition."]
    elif "animation" in lower:
        category = "animation"
        fixes = ["Use an animation string or object with a catalog effect.",
                 "Keep duration_ms within 100-5000 and stagger_ms within 0-2000.",
                 "Use sequence together, sequential, or click; 'none' disables inheritance."]
    elif "unknown theme" in lower:
        category = "theme"
        fixes = ["Replace the theme with a name from the theme catalog.",
                 "Theme names are case-insensitive; do not invent a palette name."]
    elif "unknown style" in lower or "style_option" in lower:
        category = "style"
        fixes = ["Choose an existing style name from the style catalog.",
                 "Put validated overrides in style_options, not in the style name.",
                 "Use the listed option keys and their allowed values/ranges."]
    elif "unknown slide type" in lower:
        category = "slide_type"
        fixes = ["Replace 'type' with an archetype from the slide catalog.",
                 "Use one slide archetype per slide."]
    elif "slide must be an object" in lower:
        category = "slide_schema"
        fixes = ["Replace the non-object slide with a JSON object containing 'type'."]
    elif "needs a 'slides' list" in lower or "'slides' must be" in lower:
        category = "schema"
        fixes = ["Add a non-empty 'slides' list of slide objects.",
                 "Open with 'title' and close with 'end'."]
    elif "unknown top-level" in lower or "ignored unknown" in lower:
        category = "schema"
        fixes = ["Remove or rename unknown top-level keys.",
                 "Keep theme/style/motion defaults at the deck level."]
    elif "spec must be a json object" in lower:
        category = "schema"
        fixes = ["Pass a JSON object with a non-empty 'slides' list."]
    elif required:
        category = "required"
        fixes = [f"Add required key {key!r} to the named slide.",
                 "Copy the matching catalog example and replace its placeholder content."]
    elif any(term in lower for term in ("image file", "image folder", "image spec", "download image", "image source", "pexels")):
        category = "image"
        fixes = ["Use a local path, URL, or query object with a supported source.",
                 "For query objects use source wikimedia/pexels/local and a valid folder when local.",
                 "Add 'fallback': 'placeholder' when a failed fetch should not stop the build."]
    elif "table" in lower and any(term in lower for term in ("row", "header", "fit")):
        category = "table"
        fixes = ["Give every row exactly as many cells as there are headers.",
                 "Split tables longer than about 24 data rows across slides."]
    elif any(term in lower for term in ("cards needs", "gallery needs", "kpi needs", "timeline needs")):
        category = "cardinality"
        fixes = ["Use 2-3 cards, 1-4 gallery images, 1-4 KPIs, or 2-6 milestones as named.",
                 "Split excess content across multiple slides."]
    elif "(map)" in lower or any(term in lower for term in (
            "unknown country or region", "map option", "selection expands", "max_stops",
            "projection must be", "camera must be", "highlight_mode must be",
            "highlight_color must be", "land_color must be", "ocean_color must be",
            "border_color must be", "zoom must be", "duration_ms must be",
            "advance_on_click must be", "show_labels must be", "only valid with 'region'")):
        category = "map"
        fixes = ["Use a country name, ISO code or region from map_catalog().",
                 "Choose projection flat/globe, camera overview/pan/zoom and highlight_mode morph/fade/trail.",
                 "Use group=true on a region object for one grouped stop; keep zoom 1-6 and duration_ms 100-5000."]
    elif any(term in lower for term in (
            "unknown concept", "unknown role", "unknown option", "visual spec",
            "visual program", "unknown op", "exactly one of 'concept'",
            "neither was given", "layout", "semantic operator",
            "arbitrary coordinates", "scene_stack", "full_bleed", "composition")):
        category = "visual"
        fixes = ["Use a concept from concept_catalog(), a program, or layout operators from visual_contract().",
                 "Use exactly one of concept/program/layout; concept options are catalog-validated while program/layout options are compiler hints.",
                 "For layouts use symbolic anchor/scale; arbitrary coordinates are rejected.",
                 "Check runs, effects, scene_stack and full_bleed with visual_contract(compact=False)."]
    elif "chart" in lower:
        category = "chart"
        fixes = ["Choose a chart_type from the chart catalog and supply non-empty series.",
                 "Align ordinary series values with categories; use points/matrix/tasks for special charts.",
                 "Check the chart example for heatmap, funnel, treemap, gantt, or waffle data shapes."]

    match = re.search(r"slides\[(\d+)\]", message)
    slide_index = int(match.group(1)) if match else None
    example = None
    if category == "required":
        kind_match = re.search(r"\(([a-z_]+)\):", message, re.I)
        kind = kind_match.group(1) if kind_match else None
        schema = SLIDE_TYPES.get(kind or "")
        if schema:
            example = copy.deepcopy(schema["example"])
            example["type"] = kind
    elif category == "slide_type" and SLIDE_TYPES:
        name, schema = next(iter(SLIDE_TYPES.items()))
        example = copy.deepcopy(schema["example"])
        example["type"] = name
    elif category == "chart" and SLIDE_TYPES.get("chart"):
        example = copy.deepcopy(SLIDE_TYPES["chart"]["example"])
    elif category == "map" and SLIDE_TYPES.get("map"):
        example = copy.deepcopy(SLIDE_TYPES["map"]["example"])
    elif category == "visual":
        example = _layout_example() if any(
            term in lower for term in ("layout", "semantic", "coordinate", "scene_stack")
        ) else {"type": "visual", "concept": "theater_marquee",
                "roles": {"eyebrow": "Tonight only", "headline": "The budget review",
                          "detail": "One show · no encores"}}
    elif category in {"transition", "animation"}:
        example = copy.deepcopy(motion_catalog()["example"])
    elif category == "theme":
        example = {"theme": DEFAULT_THEME, "slides": [{"type": "end"}]}
    elif category == "style":
        example = {"style": DEFAULT_STYLE, "style_options": {}}
    elif category == "schema":
        example = {"slides": [{"type": "title", "title": "Deck title"},
                              {"type": "end"}]}

    return {
        "error": message,
        "error_type": type(error).__name__ if isinstance(error, BaseException) else "str",
        "category": category,
        "slide_index": slide_index,
        "slide_number": slide_index + 1 if slide_index is not None else None,
        "key": key,
        "fixes": fixes[:_MAX_FIXES],
        "valid_options": _valid_options(category, key),
        "example": example,
    }


__all__ = ["quick_contract", "compact_catalog", "visual_contract", "style_advisor",
           "motion_advisor", "spec_examples", "repair_guide"]
