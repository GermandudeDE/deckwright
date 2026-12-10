# Deckwright

A JSON spec goes in, an editable 16:9 `.pptx` comes out — geometry, typography, palette, charts and native PowerPoint motion included. I built it because I kept placing shapes by hand and then redoing the whole deck when one paragraph changed. There are 57 themes, 57 composition styles, 17 slide types and 22 chart types (17 native chart parts plus 5 built from shapes and text, so they stay editable).

## Screenshots

Rendered from [`concept_showcase.pptx`](docs/concept_showcase.pptx), a 41-slide gallery of the concept vocabulary. PowerPoint opened the file only to export the images.

![Cover](docs/screenshots/concept-01.jpg)
![Order is a flex — editorial_redline](docs/screenshots/concept-06.jpg)
![After dark — synthwave_environment](docs/screenshots/concept-09.jpg)

## Install and build

Requires Python 3.10+. PowerPoint is not required to build a deck.

```powershell
python -m pip install -e ".[dev,mcp]"
```

Use `.[mcp]` for the stdio MCP server or `.[dev]` for tests; `pip install -e .` is enough for CLI/library builds.

The absolute minimum valid `spec.json` is:

```json
{"slides": [{"type": "end"}]}
```

`end` has no required fields and defaults to “Thank you”. A practical deck should open with `title` and close with `end`:

```json
{
  "theme": "signal",
  "style": "cypherphunk",
  "slides": [
    {"type": "title", "title": "Security review", "subtitle": "Q3 platform risks"},
    {"type": "bullets", "title": "Decision", "bullets": ["Rotate legacy service keys"],
     "note": "Ask the review group to approve the rotation window."},
    {"type": "end", "text": "Questions?"}
  ]
}
```

```powershell
python -m deckwright check spec.json
python -m deckwright build spec.json -o deck.pptx
python -m deckwright validate deck.pptx
python -m deckwright audit deck.pptx
python -m deckwright content-check deck.pptx
python -m deckwright render deck.pptx -o renders
python -m deckwright text deck.pptx
python -m deckwright concepts --compact
python -m deckwright advise-concept "make the appendix an underwater deep dive"
python -m deckwright demo -o demo.pptx
```

JSON must be an object with a non-empty `slides` list. Omit `widescreen` or set it to `true`; `false` is rejected rather than producing 4:3 geometry.

## Theme versus style

- A **theme** owns colors and fonts, and carries a `default_style`.
- A **style** owns composition and visual behavior: cover layout, gradient, geometric motif, cards, sections, footers, tables, image finish and process-diagram layout.
- They are independent. The effective deck style is an explicit deck `style`, otherwise the selected theme’s `default_style`. The absolute defaults are theme `blueprint` and style `classic`; legacy themes retain `classic` for backward compatibility.

```powershell
python -m deckwright themes --compact
python -m deckwright styles --compact
python -m deckwright themes          # full palettes, fonts and measured contrast
python -m deckwright styles          # full per-style geometry
```

Deck `style_options` refine the chosen deck style. On a slide, `style` starts from that named preset and optional `style_options` refine it; `style_options` without `style` refines the current deck style. A per-slide `theme` changes only that slide’s palette/fonts. Both contexts restore prior state even if the slide fails. See [docs/STYLES.md](docs/STYLES.md) for the complete catalog and 51 validated controls, including native gradients, 23 geometric motifs, 32 cover layouts, five image treatments and six process layouts. Dense Style Flex motifs use compound editable geometry rather than hundreds of separate shapes.

## Visual concepts, programs and layouts

Styles choose the visual personality. A `visual` slide uses **exactly one of `concept`, `program` or `layout`**. A concept is an accelerated recipe: a cataloged visual idea with catalog-validated roles and options that lowers to the same Visual IR. A `program` lists bounded IR nodes directly, and its `options` are bounded compiler hints. A `layout` composes semantic operators such as `hierarchy`, `split`, `grid`, `sequence`, `focus`, `silence`, `compare`, `place`, `scene`, `ground`, `bleed`, `echo`, `shadow`, `overprint` and `reflow`; its `options` are compiler hints too (unknown hint keys are ignored). `visual_contract()` publishes the live operator names, compiler limits and one compact example.

```json
{
  "type": "visual",
  "concept": "theater_marquee",
  "roles": {
    "eyebrow": "Tonight only",
    "headline": "The budget review",
    "detail": "One show · no encores"
  },
  "options": {"density": "medium", "intensity": 0.8},
  "style": "art-deco",
  "theme": "art-deco"
}
```

The same composition can be authored as a semantic layout:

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

Describe intent with semantic roles, symbolic anchors, scales, priorities and named references—never arbitrary coordinates. Rich `runs` (bounded styled text spans), `gradient`, `shadow`, `pattern`, shape rotation (`rotation`), illustration `transform` (rotation, flips and named clips), layered `scene_stack` (layers may carry `palette`) and `full_bleed` are supported inside the IR/compiler budgets. Concept options are catalog-validated; program/layout options are bounded compiler hints. The public validator wrapper is `preflight_spec(spec)` (CLI `check`, MCP `preflight_spec_tool`); it compiles layouts offline, and `normalize_visual_spec()`/`validate_visual_spec()` validate the resulting canonical IR. Deckwright still owns geometry, fitting, contrast, clipping and shape budgets. See [docs/VISUAL_CONCEPTS.md](docs/VISUAL_CONCEPTS.md).

## Live catalogs and AI helpers

Start from the generated contract, not a copied list of names. The helpers are deterministic, offline and derived from the same catalogs as the builder.

| Need | CLI | MCP tool | Python helper |
| --- | --- | --- | --- |
| Smallest contract | `python -m deckwright contract` | `quick_contract` | `quick_contract()` |
| Compact selection catalog | `python -m deckwright catalog` | `compact_catalog_tool` | `compact_catalog()` |
| Full slide schema | `python -m deckwright schema` | `slide_types(compact=false)` | `spec_contract()` |
| Offline map catalog / tour | `maps`; `map COUNTRIES...` | `map_catalog`, `build_map` | `map_catalog()`, `build_map()` |
| Semantic layout grammar | `visual-contract [--compact] [--pretty]` | `visual_contract_tool(compact=true)` | `visual_contract(compact=True)` |
| Procedural scene catalog | `scenes [--compact] [--pretty]` | `scene_catalog(compact=true)` | `scene_catalog()` |
| Offline spec check | `check SPEC.json` (`-` reads stdin) | `preflight_spec_tool` | `preflight_spec(spec)` |
| Theme/style recommendation | `advise-style TASK --audience ... --tone ...` | `style_advisor_tool` | `style_advisor(task, audience, tone)` |
| Motion recommendation | `advise-motion GOAL` | `motion_advisor_tool` | `motion_advisor(goal)` |
| Visual concept catalog | `concepts [--compact] [--pretty]` | `concepts(compact=true)` | `concept_catalog()` |
| Visual concept recommendation | `advise-concept TASK --audience ... --tone ...` | `concept_advisor_tool` | `concept_advisor(task, audience, tone)` |
| Buildable examples | `examples [general\|comparison\|technical\|teaching\|layout]` | `spec_examples_tool` | `spec_examples()` |
| Repair an error | `repair "ERROR TEXT"` | `repair_guide_tool` | `repair_guide(error)` |
| Package/chart validation | `validate DECK.pptx` | `validate_deck_tool` | `validate_deck(path)` |
| Complete saved-file QA | `qa DECK.pptx` | `qa_deck_tool` | `qa_deck(path)` |
| Saved-file accessibility/fit audit | `audit DECK.pptx` | `audit_deck(path)` | `audit_deck(path)` |
| Content extraction | `text DECK.pptx` | `extract_deck_text_tool` | `extract_deck_text(path)` |
| Content QA | `content-check DECK.pptx` | `audit_content_tool` | `audit_content(path)` |
| Visual QA render | `render DECK.pptx -o renders` | `render_deck_tool` | `render_deck(path, out_dir)` |
| Bundled example deck | `demo [-o OUT.pptx]` | — | — |

The MCP tools `themes`, `styles`, `motions`, `deck_guide`, `slide_types`, `concepts`, `visual_contract_tool` and `scene_catalog` default to `compact=true`; request `compact=false` for colors, fonts, full style geometry, field prose, examples, full concept schemas/operators, scene options and the extended layout grammar. CLI `themes`, `styles`, `motions` and `schema` accept `--compact`; CLI `visual-contract` and `scenes` emit compact JSON by default and accept `--compact`/`--pretty`; CLI `concepts` defaults to the full catalog and accepts both flags; `check`, advisors, `examples` and `repair` emit compact JSON by default and accept `--pretty`. Advisors recommend existing catalog entries; they do not add vocabulary or replace validation. `examples layout` prints a complete offline-buildable semantic-layout spec—save the selected result as UTF-8 JSON.

CLI entries after the first two rows are subcommands of `python -m deckwright`.

Run the MCP server over stdio with:

```powershell
python -m deckwright serve
```

It also exposes `preflight_spec_tool(spec_json)` for static validation, `visual_contract_tool(compact=true)` for the semantic layout grammar, `scene_catalog(compact=true)` for procedural scenes, `search_images` for licensed image previews, `build_deck(spec_json, output_path)`, `map_catalog(compact=true)`, `build_map(...)`, `audit_deck(path)`, `validate_deck_tool`, `qa_deck_tool`, `extract_deck_text_tool`, `audit_content_tool`, `render_deck_tool`, `concepts(compact=true)` and `concept_advisor_tool`. Pexels search requires `PEXELS_API_KEY`; Wikimedia and local-folder search do not.

## Native transitions and entrances

```json
{
  "transition": {"type": "wipe", "direction": "left", "duration_ms": 650,
                 "advance_on_click": true},
  "animation": {"effect": "fly", "target": "content", "duration_ms": 500,
                "sequence": "sequential", "stagger_ms": 90}
}
```

String shorthands such as `"transition": "fade"` and `"animation": "fade"` are valid. Deck-level motion is the default only when the whole slide key is omitted; a slide object uses normalizer defaults for fields it omits rather than merging field-by-field with the deck object. `"none"` explicitly disables inherited motion.

Targets are `title`, `content`, `all`, `kicker`, `footer`, or a non-empty list of 1-based final-slide shape indexes and/or exact shape names. `kicker` selects `Deckwright Kicker*`; `footer` selects `Deckwright Footer*` including footer text. `content` excludes title/kicker/footer furniture, decorative backgrounds, shapes starting at or below 6.6 inches, and shapes at most 0.12 inch wide or high. Sequences are `together`, `sequential` and `click`. Exact targeting, timing, direction mapping and defaults are in [docs/MOTION.md](docs/MOTION.md).

Motion is native PresentationML: `p:transition` plus `p:timing`, with exact millisecond transitions in PowerPoint’s modern `p14:dur` form and a legacy fallback. `morph` uses native `p159:morph option="byObject"` plus a fade fallback. No duplicate shapes or video are used; country-map frames are cached raster derivatives while labels and motion stay native.

## Country tours with Morph

```powershell
python -m deckwright map Kenya Japan --projection globe --camera zoom -o tour.pptx
python -m deckwright map --region Africa -o africa.pptx
python -m deckwright map --region Africa --group -o africa_overview.pptx
```

One JSON `map` slide expands into a click-through sequence. Every stop uses the same full-bleed picture name and geometry so PowerPoint Morph can move one map object. `highlight_mode` supports `morph`, `fade` and `trail`; cameras support `overview`, `pan` and `zoom`; projections support `flat` and `globe`. Geometry for 177 countries is bundled offline from public-domain Natural Earth data. See [docs/MAPS.md](docs/MAPS.md) for JSON, CLI, Python and MCP examples.


## Contract, validation and accessibility

Top-level keys are `slides` plus optional `title`, `author`, `footer`, `language`, `theme`, `style`, `style_options`, `transition` and `animation` (`widescreen: true` is also accepted). Every slide accepts `style`, `style_options`, `theme`, `transition` and `animation` alongside its archetype fields.

- Use one archetype per input slide. The 17 types are `title`, `section`, `bullets`, `split`, `gallery`, `kpi`, `chart`, `cards`, `comparison`, `table`, `timeline`, `quote`, `image_full`, `process`, `map`, `visual` and `end`. `process` draws editable nodes/connectors; `map` expands into multiple country-tour slides; `visual` compiles exactly one validated concept, bounded program or semantic layout.
- Keep charts editable. The five shape-composed types are `heatmap`, `funnel`, `treemap`, `gantt` and `waffle`; the other 17 are native chart parts. Never substitute screenshots or matplotlib images.
- Describe intent, not coordinates, colors or fonts. Use validated `style_options` for deliberate exceptions. Aim for one idea per slide and no more than about six bullets; use `note` for presenter guidance.
- Build and preflight share one chart-data validator, so malformed values, point tuples, matrices, category counts and tasks fail before raw conversion/index errors. Validation errors identify a zero-based location such as `slides[0]` and the offending key/options. Unknown top-level keys produce warnings; unknown per-slide keys are currently tolerated for backward compatibility, so prefer the live schema.
- Run `check` before building to catch schema, catalog, motion and all 22 chart-data forms without network or file writes. It reports zero-based paths and valid options; image availability, exact animation targets, rendered fit and contrast still require build/audit.
- Builds stamp text runs with the deck language and write picture, native-chart and table descriptions. Shape-composed charts are editable shapes/text, not native chart objects, so the chart-alt audit does not cover them; keep their labels and takeaways meaningful. Supply meaningful image `alt` text when the automatic subject/credit description is insufficient.

`audit` reads the saved file back and checks WCAG 2.1 contrast against the painted backdrop and solid table-cell fills (4.5:1 normal text, 3:1 large text), estimated text-box overflow, type below the 9 pt floor, picture alt text, native chart/table descriptions and native-chart statistics. Text over a photo or a table cell without a determinable solid fill is reported as unverifiable rather than given an invented contrast result. The CLI exits non-zero when the report contains errors; warnings and informational notes do not fail it.

`validate` checks ZIP/OPC integrity, XML, relationships, content types, slide IDs, presentation order, 16:9 size and saved native-chart XML. `qa` combines those checks with the existing accessibility audit and content QA. `content-check` detects leftover placeholder text, literal bullet glyphs, title punctuation, empty slides and duplicate titles; `--require-notes` adds missing-note diagnostics. `text` extracts slide text, tables, chart data, picture alt text and notes from `.pptx`/`.potx`. See [docs/PPTX_QA.md](docs/PPTX_QA.md) for Python, CLI, MCP and rendering details.

Decks use named PowerPoint layouts for title, section, content, chart, table and image frames. Section dividers create native `p14:sectionLst` entries with an implicit `Opening` section; decks without dividers do not gain an empty section list. Cloned stock placeholders are removed before Deckwright writes its editable geometry, preserving the visible output.

## Tests and PowerPoint verification
For a normal code change:

```powershell
python -m compileall -q deckwright
python -m pytest tests -q
```

For palette/style or motion changes, also build and inspect the deterministic showcases:

```powershell
python tools/build_all_styles_showcase.py
python -m deckwright validate showcase/all_styles_showcase.pptx
python tools/build_concept_showcase.py
python -m deckwright validate showcase/concept_showcase.pptx
python -m deckwright qa showcase/all_styles_showcase.pptx
python -m deckwright audit showcase/all_styles_showcase.pptx
python -m deckwright render showcase/all_styles_showcase.pptx -o renders/all_styles --backend powerpoint
python tools/build_showcase.py
python -m deckwright validate showcase/styles_showcase.pptx
python -m deckwright audit showcase/styles_showcase.pptx
python -m deckwright audit showcase/motion_showcase.pptx
python tools/verify_motion.py showcase/motion_showcase.pptx
python -m deckwright audit showcase/map_showcase.pptx
python tools/build_map_showcase.py
python tools/verify_motion.py showcase/map_flat_morph.pptx --json
python -m deckwright render showcase/map_flat_morph.pptx -o renders/map_flat --backend powerpoint
python -m deckwright render showcase/styles_showcase.pptx -o renders/styles --backend powerpoint
python tools/check_docs.py
python tools/benchmark.py --runs 5 --profile
```

`verify_motion.py` opens the deck read-only and reports PowerPoint’s transition and `MainSequence` interpretation. **Static PNG rendering proves opening/export and visual geometry, not slideshow motion.** If PowerPoint is unavailable, report host rendering and motion as unverified—not passed. Unit tests inspect OOXML but are not a substitute for the host check.

## Operations and limits

Image search metadata (validated, 24-hour TTL, bounded to 512 JSON files), downloaded bytes, EXIF-safe crops and treatment derivatives are cached under `~/.deckwright/`; cache failure is non-fatal. Offline map PNGs use a separate atomic cache bounded to 256 files, with temporary and final in-memory fallbacks if disk storage is unavailable. Rounded, feathered, duotone and gradient-map finishes apply only to pictures, never charts. Audits precompute shape geometry/fill/alpha records once per slide, composite translucent paint, and cache repeated contrast calculations. Repeated shape-chart cells clone styled editable prototypes. Benchmarks write PPTX output only to the session scratch directory; distinguish cold network/cache behavior from warm layout time. See [docs/PERFORMANCE.md](docs/PERFORMANCE.md).

Fonts are common Microsoft-bundled families and may substitute on other systems. The layout engine is 16:9-only. SmartArt, embedded video, exit/emphasis animation, custom motion paths and interaction triggers are not generated. Country-map frames are raster derivatives; their labels and Morph/fade motion remain native. Image providers can rate-limit requests; use `\"fallback\": \"placeholder\"` when a failed fetch should not stop a build.

## More examples

Click a thumbnail for the full-size render. First row: more concepts from the showcase. Second row: slides from an actual project deck built with it.

| | | | |
|---|---|---|---|
| [![slide 17](docs/screenshots/thumb-17.jpg)](docs/screenshots/concept-17.jpg) | [![slide 22](docs/screenshots/thumb-22.jpg)](docs/screenshots/concept-22.jpg) | [![slide 27](docs/screenshots/thumb-27.jpg)](docs/screenshots/concept-27.jpg) | [![slide 32](docs/screenshots/thumb-32.jpg)](docs/screenshots/concept-32.jpg) |
| [![slide 36](docs/screenshots/thumb-36.jpg)](docs/screenshots/concept-36.jpg) | [![project deck, slide 1](docs/screenshots/thumb-cw01.jpg)](docs/screenshots/slide01.jpg) | [![project deck, slide 8](docs/screenshots/thumb-cw08.jpg)](docs/screenshots/slide08.jpg) | [![project deck, slide 10](docs/screenshots/thumb-cw10.jpg)](docs/screenshots/slide10.jpg) |
