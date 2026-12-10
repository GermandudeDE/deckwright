"""MCP server: the low-token agent surface of Deckwright.

Run with ``python -m deckwright serve`` (stdio transport) and register it
with any MCP client, e.g. Claude Desktop::

    "deckwright": {
        "command": "python",
        "args": ["-m", "deckwright", "serve"]
    }

Catalog/schema tools default to compact payloads. Pass ``compact=false`` for
full colors, fonts, style geometry, field prose and examples.
"""

from __future__ import annotations

import json

try:  # mcp 2.x
    from mcp.server import MCPServer as _MCPBase
except ImportError:  # pragma: no cover - mcp 1.x
    from mcp.server.fastmcp import FastMCP as _MCPBase

from .ai import (compact_catalog, motion_advisor,
                 quick_contract as ai_quick_contract, repair_guide,
                 spec_examples, style_advisor, visual_contract as ai_visual_contract)
from .images import (ImageError, search_local, search_pexels,
                     search_wikimedia)
from .preflight import preflight_spec
from .spec import SpecError, build_from_spec, build_map as build_map_deck, playbook, spec_contract
from .theme import theme_catalog
from .styles import style_catalog
from .motion import motion_catalog
from .maps import MapError, map_catalog as map_catalog_data
from .procedural_scenes import scene_catalog as scene_catalog_data
from .builder import BuilderError

mcp = _MCPBase("deckwright")


def _dumps(payload, compact: bool = True) -> str:
    if compact:
        return json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    return json.dumps(payload, indent=2, ensure_ascii=False)


@mcp.tool()
def quick_contract() -> str:
    """Smallest useful deck/slide contract, defaults, workflow and motion rules."""
    return _dumps(ai_quick_contract())


@mcp.tool()
def compact_catalog_tool() -> str:
    """Bounded names/descriptions and valid values derived from live catalogs."""
    return _dumps(compact_catalog())


@mcp.tool()
def style_advisor_tool(task: str, audience: str = "", tone: str = "") -> str:
    """Rank existing theme/style pairings for a task, audience and tone."""
    return _dumps(style_advisor(task, audience, tone))


@mcp.tool()
def motion_advisor_tool(goal: str) -> str:
    """Return valid native transition/animation objects for a motion goal."""
    return _dumps(motion_advisor(goal))



@mcp.tool()
def concepts(compact: bool = True) -> str:
    """List visual concepts.

    compact=true (default) returns names, descriptions, required/optional
    roles and tags. compact=false also returns role types, default options,
    option schemas, operators, reference slides and suggested styles.
    """
    from .concepts import concept_catalog

    return _dumps(concept_catalog(compact=compact), compact)



@mcp.tool()
def visual_contract_tool(compact: bool = True) -> str:
    """Semantic layout grammar: operators, limits, exclusivity and one example.

    compact=true (default) is the small agent surface; compact=false adds
    field prose and live procedural scene names.
    """
    return _dumps(ai_visual_contract(compact), compact)


@mcp.tool()
def scene_catalog(compact: bool = True) -> str:
    """List procedural scenes, densities and bounded shape budgets."""
    return _dumps(scene_catalog_data(compact=compact), compact)

@mcp.tool()
def concept_advisor_tool(task: str, audience: str = "", tone: str = "") -> str:
    """Recommend a live visual concept and semantic role template for a task."""
    from .concepts import concept_advisor

    return _dumps(concept_advisor(task, audience, tone))

@mcp.tool()
def spec_examples_tool() -> str:
    """Five complete deterministic specs that build without network access."""
    return _dumps(spec_examples())


@mcp.tool()
def repair_guide_tool(error: str) -> str:
    """Turn a Deckwright error into bounded fixes, valid options and an example."""
    return _dumps(repair_guide(error))

@mcp.tool()
def preflight_spec_tool(spec_json: str) -> str:
    """Validate a spec offline; no PPTX, network, image fetch or file write."""
    return _dumps(preflight_spec(spec_json))


@mcp.tool()
def themes(compact: bool = True) -> str:
    """List themes; compact returns names, descriptions and default styles."""
    rows = theme_catalog()
    if compact:
        rows = [{"name": t["name"], "description": t["description"],
                 "default_style": t["default_style"]} for t in rows]
    return _dumps(rows, compact)


@mcp.tool()
def styles(compact: bool = True) -> str:
    """List styles; compact returns names, descriptions and theme pairings."""
    rows = style_catalog()
    if compact:
        rows = [{"name": s["name"], "description": s["description"],
                 "themes": s["recommended_themes"]} for s in rows]
    return _dumps(rows, compact)


@mcp.tool()
def motions(compact: bool = True) -> str:
    """List native transitions, entrance animations, targets and timing options."""
    return _dumps(motion_catalog(compact=compact), compact)


@mcp.tool()
def map_catalog(compact: bool = True) -> str:
    """List offline countries, regions, projections, cameras and highlight modes."""
    return _dumps(map_catalog_data(compact=compact), compact)


@mcp.tool()
def build_map(countries: list = None, regions: list = None,
              output_path: str = "country_tour.pptx", title: str = "Country tour",
              theme: str = "", style: str = "", style_options: dict = None,
              projection: str = "flat", camera: str = "pan", zoom: float = 2.0,
              highlight_mode: str = "morph", highlight_color: str = "#22C55E",
              land_color: str = None, ocean_color: str = None,
              border_color: str = None, duration_ms: int = 1100,
              advance_on_click: bool = True, show_labels: bool = True,
              subtitle: str = "", note: str = "", footer: str = "",
              author: str = "", language: str = "en-US",
              group_regions: bool = False) -> str:
    """Build an offline click-through map tour with native PowerPoint Morph.

    Countries accept names, ISO codes or stop objects. Regions expand
    alphabetically; set group_regions=true for one highlighted stop per region.
    """
    try:
        result = build_map_deck(
            countries=countries, regions=regions, output_path=output_path,
            title=title, theme=theme or None, style=style or None,
            style_options=style_options, projection=projection, camera=camera,
            zoom=zoom, highlight_mode=highlight_mode,
            highlight_color=highlight_color, land_color=land_color,
            ocean_color=ocean_color, border_color=border_color,
            duration_ms=duration_ms, advance_on_click=advance_on_click,
            show_labels=show_labels, subtitle=subtitle, note=note,
            footer=footer, author=author, language=language,
            group_regions=group_regions)
    except SpecError as exc:
        return f"SPEC ERROR: {exc}"
    except (MapError, BuilderError) as exc:
        return f"MAP ERROR: {exc}"
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"BUILD ERROR: {exc}"
    return json.dumps(result, indent=2)



@mcp.tool()
def deck_guide(compact: bool = True) -> str:
    """Workflow and composition guidance; compact omits repeated prose."""
    return _dumps(playbook(compact=compact), compact)


@mcp.tool()
def slide_types(compact: bool = True) -> str:
    """Slide schema; compact keeps required/optional keys and omits examples."""
    return _dumps(spec_contract(compact=compact), compact)


@mcp.tool()
def search_images(query: str, source: str = "wikimedia", count: int = 6,
                  folder: str = "") -> str:
    """Preview image hits without building anything.

    Returns title, artist, license and a ``pick`` index for each hit; put
    that index in an image spec (``{"query": ..., "pick": N}``) to use it on
    a slide. Sources: 'wikimedia' (no key), 'pexels' (needs
    PEXELS_API_KEY), 'local' (keyword scan of a folder)."""
    try:
        if source == "wikimedia":
            hits = search_wikimedia(query, limit=count)
        elif source == "pexels":
            hits = search_pexels(query, limit=count)
        elif source == "local":
            hits = search_local(query, folder or ".")
        else:
            return (f"Unknown source {source!r}. Use 'wikimedia', "
                    "'pexels' or 'local'.")
    except ImageError as exc:
        return f"Image search failed: {exc}"
    out = [
        {"pick": i, "title": h["title"], "artist": h.get("artist", ""),
         "license": h.get("license", ""), "url": h["url"][:160]}
        for i, h in enumerate(hits[:count])
    ]
    return json.dumps(out, indent=2, ensure_ascii=False)


@mcp.tool()
def build_deck(spec_json: str, output_path: str) -> str:
    """Build a PowerPoint file from one JSON deck spec.

    Start with quick_contract or the compact deck_guide/slide_types tools.
    Deck keys may include style/style_options/transition/animation; every
    slide may override them or set motion to 'none'. On failure the message
    starts with SPEC ERROR and names the slide index, key and valid options.
    """
    try:
        result = build_from_spec(spec_json, output_path)
    except SpecError as exc:
        return f"SPEC ERROR: {exc}"
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"BUILD ERROR: {exc}"
    return json.dumps(result, indent=2)


@mcp.tool()
def audit_deck(path: str) -> str:
    """Check contrast, alt text, fit, type sizes and native-chart coverage."""
    from .audit import audit_deck as _audit

    try:
        return json.dumps(_audit(path), indent=2)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"AUDIT ERROR: {exc}"


@mcp.tool()
def validate_deck_tool(path: str, original: str = "") -> str:
    """Validate OOXML package structure and saved native-chart XML."""
    from .qa import validate_deck

    try:
        return json.dumps(validate_deck(path, original=original or None), indent=2)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"VALIDATION ERROR: {exc}"


@mcp.tool()
def qa_deck_tool(path: str, original: str = "", require_notes: bool = False) -> str:
    """Run structural, chart, accessibility, fit and content QA on a saved deck."""
    from .qa import qa_deck

    try:
        return json.dumps(qa_deck(path, original=original or None,
                                  require_notes=require_notes), indent=2)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"VALIDATION ERROR: {exc}"


@mcp.tool()
def extract_deck_text_tool(path: str) -> str:
    """Extract slide text, tables, chart data, picture alt text and speaker notes."""
    from .content import extract_deck_text

    try:
        return extract_deck_text(path)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"CONTENT ERROR: {exc}"


@mcp.tool()
def audit_content_tool(path: str, require_notes: bool = False) -> str:
    """Check placeholder text, literal bullets, title punctuation and empty slides."""
    from .content import audit_content

    try:
        return json.dumps(audit_content(path, require_notes=require_notes), indent=2)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"CONTENT ERROR: {exc}"


@mcp.tool()
def render_deck_tool(path: str, output_dir: str = "renders", backend: str = "auto",
                     width: int = 1600, contact_sheet: bool = True) -> str:
    """Render every slide and create contact sheets plus a visual-QA manifest."""
    from .render import render_deck

    try:
        return json.dumps(render_deck(path, output_dir, backend=backend, width=width,
                                      contact_sheet=contact_sheet), indent=2)
    except Exception as exc:  # noqa: BLE001 - surface to the model
        return f"RENDER ERROR: {exc}"


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
