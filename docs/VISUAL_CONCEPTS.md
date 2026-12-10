# Visual Concepts and Creative Slide Programs

Deckwright styles control palette, typography, motifs and visual behavior. Visual concepts control **what the slide means and how its content becomes a visual idea**. Use a concept when the slide should be a redline transformation, transit narrative, newspaper, terminal transcript, theater marquee, pixel game, underwater scene or rocket launch—not merely a styled bullet list.

## Three ways to create a visual slide

### 1. High-level concept (accelerated recipe)
Deckwright’s **Visual Concept Compiler** turns semantic intent into native, editable slide compositions. Styles control palette, typography, motifs and visual behavior; visual concepts control **what the slide means and how its content becomes a visual idea**. A concept is an accelerated recipe: it names a cataloged rhetorical idea and supplies validated roles, options and reference slides that lower to the same Visual IR. Use a concept when the slide should be a redline transformation, transit narrative, newspaper, terminal transcript, theater marquee, pixel game, underwater scene or rocket launch—not merely a styled bullet list.
```json
{
  "type": "visual",
  "concept": "theater_marquee",
  "roles": {
    "eyebrow": "Tonight only",
    "headline": "The budget review",
    "detail": "One show · no encores"
  },
  "options": {
    "density": "medium",
    "intensity": 0.8
  },
  "style": "art-deco",
  "theme": "art-deco",
  "note": "Open with the decision, not the process."
}
```

The concept catalog defines required roles, role types, valid options, suggested styles and reference slides. Deckwright solves coordinates, text fitting, contrast, clipping, z-order and shape budgets.

### 2. Bounded visual program

```json
{
  "type": "visual",
  "program": [
    {"op": "environment", "props": {"scene": "starfield", "density": "medium"}},
    {"op": "illustration", "props": {"scene": "rocket", "anchor": "right", "scale": 1.1}},
    {"op": "text", "props": {"role": "eyebrow", "content": "Approved", "anchor": "left"}},
    {"op": "text", "props": {"role": "headline", "content": "We have liftoff", "anchor": "left"}},
    {"op": "annotation", "props": {"role": "proof", "content": "The deck finally got approved", "target": "headline"}}
  ],
  "seed": "launch-2026",
  "style": "warp-drive",
  "theme": "nightwatch"
}
```

Programs compose live IR operators and procedural primitives. They are intentionally bounded: no arbitrary coordinates, unknown operators, nonfinite numbers, oversized containers or unbounded random state.

### 3. Semantic layout

```json
{
  "type": "visual",
  "layout": [
    {"op": "hierarchy", "roles": ["eyebrow", "headline"]},
    {"op": "ground", "fill": "tint"}
  ],
  "roles": {"eyebrow": "TONIGHT", "headline": "Opening night"},
  "seed": 7
}
```

The layout is a list of semantic operators lowered to the same bounded Visual IR program. `roles` fills semantic roles; `options` holds layout compiler limits/variation hints, not concept options (unknown hint keys are ignored); and `seed` fixes deterministic variation. When a program or layout emits a text node for a role, that node owns its content, anchor, scale and priority; the role map supplies fallback content or hints only, so compiled intent is never shadowed or duplicated. `visual_contract()` publishes the live operator names, limits and this compact example; `examples layout` prints a full offline-buildable deck.

**Exactly one of `concept`, `program` or `layout` is required.** Supplying two or none is a validation error. Concepts are accelerated recipes for common rhetoric; programs and layouts construct new structure from the same IR. `seed` is a bounded string (up to 64 characters) or integer (within ±1,000,000,000,000); booleans are rejected.

## Concept families

### Graphic and poster concepts
`layered_masthead`, `asymmetric_bleed`, `hard_shadow_statement`, `synthwave_environment`, `geometric_playground`, `typographic_echo`, `art_deco_frame`, `risograph_overlap`, `comic_callout`, `extreme_index`, `maximum_confetti`, `warp_speed`, `spreadsheet_noir`, `chrome_future`, `system_overload`, `neon_fireworks`.

### Editorial, narrative and data concepts
`editorial_redline`, `data_spotlight`, `newspaper_pastiche`, `meta_infographic`, `terminal_transcript`, `negative_space`, `narrative_transit`, `periodic_taxonomy`.

### Procedural scene concepts
`theater_marquee`, `pixel_boss`, `underwater_world`, `rocket_liftoff`.

The catalog is authoritative. Query it instead of memorizing names:

```powershell
python -m deckwright concepts --compact
python -m deckwright advise-concept "turn the appendix into an underwater deep dive" --pretty
```

## Roles are semantic, not coordinates

Common text roles include `eyebrow`, `headline`, `subhead`, `body`, `proof`, `annotation`, `label`, `cta` and `detail`. Concept-specific roles include:

- redline: `before`, `after`, `annotations`;
- transit: `stops`, optional `branch`;
- taxonomy: `items`;
- terminal: `transcript`;
- data spotlight: `headline`, `proof`, plus chart data;
- marquee/pixel: `eyebrow`, `headline`, `detail`;
- underwater/rocket: `headline`, `detail`.

The compiler maps roles to editable PowerPoint text and shapes. It does not ask the LLM for inches, font sizes or color hex values.

## Semantic composition grammar

`python -m deckwright visual-contract` (or MCP `visual_contract_tool`, Python `visual_contract()`) publishes the live grammar. The 20 semantic operators are `hierarchy`, `split`, `grid`, `sequence`, `focus`, `silence`, `compare`, `place`, `repeat`, `annotate`, `connect`, `chart`, `scene`, `frame`, `ground`, `bleed`, `echo`, `shadow`, `overprint` and `reflow`. They may be nested and may reference declared operator IDs or role names. The eight Visual IR program types (`environment`, `illustration`, `text`, `annotation`, `shape`, `connector`, `chart`, `picture`) can also be used directly in a layout.

Budgets are part of the contract: at most 32 semantic operators per layout, including nested children, 12 nodes in the lowered program, reference depth 6, 16 text nodes and 10 annotations. Concept options are catalog-validated; program and layout `options` are bounded compiler hints (unknown hint keys are ignored). `options` may lower the program limits and set deterministic variation; `seed` fixes the variation. `visual_contract(compact=False)` adds field prose and live scene names.

**No arbitrary coordinates.** Layouts describe intent with symbolic anchors (`left`, `right`, `center`, `top`, `bottom`, `full`, `full_bleed`), scales, densities, priorities and named references. Keys such as `x`, `y`, `w`, `h`, `rect`, `bbox` or `inches` are rejected with a `validation_path` pointing at the offending field. Deckwright—not the agent—owns inches, font sizes, color values, fitting and z-order.

## Rich runs, effects and scene stacks

Beyond roles and operators, the bounded IR accepts rich text `runs` (1-64 spans with `text`, `color`, `bold`, `italic`, `size`, `font`, `break`), `gradient` (2-4 stops, linear/radial), `shadow` (nested `blur`/`distance`/`angle`/`opacity`/`color`; the `shadow` operator also accepts those five as direct hints, e.g. `{"op": "shadow", "target": "headline", "blur": 6}`), `pattern` (`halftone`, `grid`, `stripes`) and `palette` tokens. Shape rotation uses the IR's `rotation` prop (directly or from `transform.rotation`); illustration nodes keep `transform` for rotation, flips and named clips (or a top-level `clip`). A `scene_stack` is a flat list of 1-4 full-bleed scene layers with `scene`, optional `variant`, `density`, `opacity`, `palette`, `seed` and `foreground`; full-bleed scenes use anchor `full` or `full_bleed` and stay inside the shape budget. Query MCP `scene_catalog(compact=true)` or CLI `scenes` for the live scene names, densities and budgets.

## Offline validation

The public validator wrapper is `preflight_spec(spec)` (CLI `check`, MCP `preflight_spec_tool`). It compiles a `layout` with `compile_layout`, validates the resulting Visual IR, and reports zero-based paths such as `slides[1].layout[0].props.x` with valid options—without writing a PPTX or fetching images. For direct IR checks use the exported `normalize_visual_spec()` and `validate_visual_spec()` helpers. `repair_guide(error)` turns layout/visual errors into bounded fixes and a matching example. Always preflight before building; rendered fit and contrast still require build and audit.

## Procedural scene library

Scenes are native and editable:

- `starfield`, `rocket`, `smoke`
- `marquee`, `curtains`, `bulbs`
- `pixel_world`, `sprite`, `bricks`
- `underwater`, `bubbles`, `coral`, `light_shafts`
- `confetti`, `speedlines`, `fireworks`, `sunburst`
- `grid`, `risograph`, `glitch`

Dense stars, bulbs, bubbles, confetti and scanlines use compound DrawingML paths. A scene can contain hundreds of visual marks while remaining a small number of selectable PowerPoint objects.

## Creative composition
Dense stars, bulbs, bubbles, confetti and scanlines use compound geometry. A scene can contain hundreds of visual marks while remaining a small number of selectable PowerPoint objects.
Concepts are not locked templates. The LLM can combine a semantic concept, a style and bounded operators:

- transit narrative + pixel-world branch;
- editorial redline + newspaper layout;
- data spotlight + theater-marquee emphasis;
- underwater environment + root-cause annotations;
- rocket liftoff + approval proof;
- periodic taxonomy + extreme-index headline.

The style supplies visual constraints. The concept supplies visual rhetoric. The program supplies new structure.

## Python API

```python
from deckwright import (
    CONCEPTS,
    concept_advisor,
    concept_catalog,
    get_concept,
    validate_concept,
    normalize_visual_spec,
    validate_visual_spec,
    build_visual_slide,
    render_scene,
    scene_catalog,
    visual_contract,
    preflight_spec,
)

concept = get_concept("theater_marquee")
advice = concept_advisor("make the budget review feel like opening night")
ir = normalize_visual_spec(
    concept="rocket_liftoff",
    roles={"headline": "We have liftoff", "detail": "Approved"},
    options={"density": "medium"},
    seed="approval",
)

grammar = visual_contract(compact=True)
scenes = scene_catalog(compact=True)
report = preflight_spec('{"slides": [{"type": "end"}]}')
```

`qa_deck` validates the saved PowerPoint package, chart XML, accessibility, fit and content. Rendering remains a separate PowerPoint/LibreOffice step.

## MCP
- `visual_contract_tool(compact=true)` (default) returns all semantic/program operators, limits, exclusivity and one compact layout example; `compact=false` adds field prose and live scene names.
- `scene_catalog(compact=true)` (default) lists scene names, descriptions, densities, tags and shape budgets; `compact=false` adds variants, option schema and limits. CLI equivalents are `visual-contract` and `scenes`.

- `concepts(compact=true)` (default) returns names, descriptions, required and optional roles, and tags.
- `concepts(compact=false)` also returns `role_types`, `default_options`, `option_schema`, `operators`, `reference_slides` and `suggested_styles`.
- `concept_advisor_tool(task, audience="", tone="")`

Build visual slides through the existing `build_deck` tool by emitting a `visual` slide in the JSON spec.

## Design rules

- Keep one message per slide.
- Use the concept to clarify the message, not to hide missing content.
- Prefer one strong proof over many decorative labels.
- Keep text grounds and contrast safe over procedural artwork.
- Keep all charts native and all illustrations editable.
- Treat `density` and `intensity` as composition controls, not permission to fill every inch.
- Use deterministic seeds for reproducible showcases.
