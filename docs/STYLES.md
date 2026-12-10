# Styles and visual identities

Themes own color and fonts; styles own composition and visual behavior. Presets are frozen `DeckStyle` values. `style_options` creates a validated derivative without mutating the preset, caller dictionary or spec.

The source of truth is `deckwright/styles.py` (`STYLES`, `style_catalog()` and `style_option_schema()`). For live data:

```powershell
python -m deckwright styles --compact
python -m deckwright styles
python -m deckwright schema
```

## Registered presets

Every style has a different first recommended theme. The visual signature is `cover / motif / gradient colors and angle / image treatment / process layout`. Gradients, blobs, frames, chevrons, hexagons, triangles, circles, waves, blocks, grids and half-dots are native editable PowerPoint geometry. The 24 Style Flex reference presets add compound custom geometry for dense confetti, speed lines, dot matrices, glitch and fireworks: one native shape can carry many closed paths without hundreds of separate objects. Rounded, feathered, duotone and gradient-map image finishes are cached Pillow derivatives; charts never become pictures.

| Style | Purpose / defining choices | Title signature | Component signature | Visual signature | Recommended themes |
| --- | --- | --- | --- | --- | --- |
| `classic` | Original Deckwright composition: left title, hairline rule, tinted cards and numbered footer. | heading 21–32 pt · hairline · left | p/c 0.055/0 · hdr 0.7 · block · page · tbl accent | classic / none / none accent→accent2 @0° / none / linear | blueprint, gallery, graphite, nightwatch |
| `minimal` | Quiet square-cornered layout with no title rule and an index-only footer. | heading 20–30 pt · none · left | p/c 0/0 · hdr 0.52 · plain · index · tbl accent | minimal / none / none accent→accent2 @0° / none / linear | gallery, matcha, tundra |
| `editorial` | Report-like bracketed title, serif-friendly scale and taller card headers. | heading 22–34 pt · brackets · left | p/c 0.02/0.02 · hdr 0.78 · line · page · tbl accent | frame / diagonal / linear bg_alt→tint @32° / soft / linear | clay, orchard, rose |
| `swiss` | Poster-scale uppercase titles, heavy underline, hard corners and index footer. | heading 24–38 pt · thick · left · UPPER | p/c 0/0 · hdr 0.62 · line · index · tbl accent | poster / blocks / none accent→accent2 @0° / none / linear | cobalt, citrus, metro |
| `terminal` | Monospaced console titles, double rules, slash kickers and technical footers. | mono 20–30 pt · double · left · UPPER | p/c 0/0 · hdr 0.5 · plain · technical · tbl ink | spotlight / grid / linear bg_alt→accent @90° / duotone / sequential | signal, cipher, graphite |
| `frame` | Thin title outline, centered cover and softer corners for presentation plates. | heading 21–32 pt · frame · center | p/c 0.08/0.08 · hdr 0.7 · plain · page · tbl accent | frame / circles / radial accent→accent2 @0° / rounded / converge | lavender, orchard, rose |
| `cinematic` | Large display titles, little furniture, tall card bands and no footer. | heading 24–40 pt · none · left | p/c 0.02/0.02 · hdr 0.82 · block · none · tbl accent | spotlight / waves / radial bg_alt→accent2 @0° / gradient / fanout | nightwatch, plum, gallery |
| `cypherphunk` | Cipherpunk and privacy briefings: mono type, offset rules, hard corners and console footers. | mono 21–34 pt · offset · left · UPPER | p/c 0/0 · hdr 0.54 · line · technical · tbl ink | spotlight / hexagons / linear bg_alt→accent2 @135° / duotone / stepped | cipher, graphite, nightwatch |
| `corporate` | Boardrooms and quarterly reviews: compact hierarchy, restrained rules and dense tables. | heading 19–28 pt · hairline · left | p/c 0.02/0.02 · hdr 0.56 · block · page · tbl ink | minimal / none / none accent→accent2 @0° / none / parallel | boardroom, graphite, cobalt |
| `evil` | Threat briefings and antagonist pitches: severe uppercase type, heavy rules and no friendly furniture. | heading 26–44 pt · thick · left · UPPER | p/c 0/0 · hdr 0.58 · block · technical · tbl ink | poster / chevrons / blob accent→warn @28° / gradient / converge | inferno, nightwatch, ember |
| `good` | Community and humanitarian reports: open centered covers, soft cards and readable page numbers. | heading 22–34 pt · brackets · left | p/c 0.1/0.1 · hdr 0.68 · line · index · tbl bg_alt | centered / circles / radial tint→accent @0° / soft / fanout | rose, orchard, matcha |
| `mega` | Launch-keynote scale: oversized titles and covers, thick underline, hard cards and no footer. | heading 32–58 pt · thick · left · UPPER | p/c 0/0 · hdr 0.56 · line · none · tbl accent | poster / diagonal / linear accent→accent2 @18° / gradient / linear | citrus, cobalt, gallery |
| `boring` | Deliberately plain administrative decks: small type, no rule, square panels and page-count footer. | heading 18–24 pt · none · left | p/c 0/0 · hdr 0.46 · plain · page · tbl bg_alt | minimal / none / none accent→accent2 @0° / none / linear | graphite, blueprint, matcha |
| `dossier` | Investigations and case files: monospaced labels, bracketed titles and technical page references. | mono 20–30 pt · brackets · left | p/c 0/0 · hdr 0.5 · block · technical · tbl ink | frame / grid / linear bg_alt→tint @75° / duotone / stepped | dossier, graphite, nightwatch |
| `risograph` | Workshop and zine decks: playful offset rules, rounded cards and print-shop kickers. | heading 22–36 pt · offset · left | p/c 0.12/0.12 · hdr 0.64 · line · index · tbl accent | poster / dots / blob accent→accent2 @210° / soft / parallel | risograph, lavender, orchard |
| `newsroom` | Briefings and live updates: large headlines, heavy rules and compact evidence cards. | heading 24–40 pt · thick · left · UPPER | p/c 0/0 · hdr 0.54 · line · technical · tbl accent | split / blocks / linear bg_alt→tint @0° / none / linear | newsroom, metro, gallery |
| `observatory` | Scientific field notes: mono titles, double rules and instrument-like annotations. | mono 20–30 pt · double · left | p/c 0/0 · hdr 0.5 · plain · technical · tbl ink | frame / grid / radial bg_alt→accent2 @0° / duotone / converge | observatory, tundra, cockpit |
| `carnival` | Events and community launches: centered framed titles, soft cards and exuberant cover scale. | heading 23–38 pt · frame · center | p/c 0.14/0.14 · hdr 0.66 · line · index · tbl accent | centered / circles / blob accent→accent2 @155° / rounded / fanout | carnival, neon, rose |
| `legal` | Contracts and compliance: compact mono headings, ruled tables and precise folios. | mono 18–27 pt · double · left | p/c 0/0 · hdr 0.48 · block · technical · tbl ink | frame / diagonal / none accent→accent2 @0° / none / sequential | legal, graphite, clay |
| `classroom` | Teaching and training: friendly bracketed titles, generous cards and plain-language hierarchy. | heading 21–32 pt · brackets · left | p/c 0.08/0.08 · hdr 0.66 · line · page · tbl bg_alt | centered / blocks / linear tint→accent @45° / soft / sequential | botanical, matcha, orchard |
| `museum` | Exhibitions and portfolio walks: quiet centered titles, hard panels and index-only captions. | heading 20–30 pt · none · center | p/c 0/0 · hdr 0.5 · plain · index · tbl bg_alt | minimal / circles / radial bg_alt→tint @0° / rounded / stepped | museum, monochrome, gallery |
| `civic-hearing` | Public hearings: open centered covers, bracketed titles and roomy evidence cards. | heading 21–32 pt · brackets · left | p/c 0.04/0.04 · hdr 0.7 · line · technical · tbl bg_alt | frame / triangles / linear bg_alt→tint2 @120° / soft / parallel | civic, blueprint, clay |
| `industrial-safety` | Safety briefings: high-contrast uppercase commands, thick alert rules and compact hazard panels. | heading 22–34 pt · thick · left · UPPER | p/c 0/0 · hdr 0.58 · plain · technical · tbl ink | diagonal / chevrons / linear accent→warn @315° / gradient / parallel | ember, inferno, signal |
| `culinary-workshop` | Cooking workshops: offset print rules, soft rounded cards and generous ingredient-card spacing. | heading 22–34 pt · offset · left | p/c 0.14/0.14 · hdr 0.76 · line · page · tbl bg_alt | centered / circles / radial tint2→accent @0° / rounded / sequential | workshop, orchard, clay |
| `fashion-lookbook` | Fashion lookbooks: quiet centered titles, oversized covers, wide image-like cards and no folios. | heading 20–28 pt · none · center | p/c 0/0 · hdr 0.44 · plain · none · tbl bg_alt | minimal / diagonal / linear bg_alt→tint2 @60° / soft / stepped | plum, monochrome, gallery |
| `field-notes` | Ecology and expedition reports: instrument-style labels, disciplined double rules and compact field panels. | body 20–30 pt · double · left | p/c 0/0 · hdr 0.46 · block · technical · tbl ink | split / grid / linear bg_alt→accent @105° / duotone / stepped | tundra, botanical, matcha |
| `arcade` | Game-design pitches: readable uppercase mono titles, framed compositions and compact hard-edged cards. | mono 22–34 pt · frame · left · UPPER | p/c 0/0 · hdr 0.46 · block · index · tbl ink | poster / dots / radial accent→accent2 @0° / gradient / fanout | neon, cobalt, citrus |
| `hotel-concierge` | Premium hospitality briefings: serif-friendly centered titles, quiet rules and generous rounded cards. | heading 20–30 pt · hairline · center | p/c 0.18/0.18 · hdr 0.68 · line · page · tbl bg_alt | spotlight / circles / linear bg_alt→accent @80° / rounded / linear | concierge, plum, clay |
| `repair-cafe` | Community repair workshops: friendly offset rules, warm rounded panels and lesson-style kickers. | heading 21–32 pt · offset · left | p/c 0.18/0.18 · hdr 0.6 · plain · page · tbl bg_alt | centered / blocks / radial tint→accent2 @0° / soft / parallel | matcha, workshop, orchard |
| `transit-map` | Public transport and wayfinding: route-scale mono titles, strong route rules and compact hard-edged diagrams. | mono 22–34 pt · thick · left · UPPER | p/c 0/0 · hdr 0.42 · block · technical · tbl ink | split / grid / linear bg_alt→tint @90° / none / linear | metro, cobalt, tundra |
| `type-specimen` | Typography and design workshops: very large display type, no title rule, minimal furniture and compact square panels. | heading 34–60 pt · none · left | p/c 0/0 · hdr 0.4 · plain · index · tbl bg_alt | poster / blocks / none accent→accent2 @0° / none / stepped | monochrome, gallery, lavender |
| `flight-deck` | Aviation and mission operations: framed mono system headings, compact hazard cards, technical folios and dense data tables. | mono 21–32 pt · frame · left · UPPER | p/c 0/0 · hdr 0.38 · plain · technical · tbl ink | frame / triangles / linear bg_alt→accent @150° / duotone / converge | cockpit, signal, graphite |
| `seed-bank` | Agriculture and conservation catalogs: serif-friendly bracketed titles, accession kickers, generous rounded cards and page folios. | heading 21–32 pt · brackets · left | p/c 0.16/0.22 · hdr 0.74 · line · page · tbl bg_alt | centered / hexagons / radial tint→accent @0° / soft / fanout | orchard, botanical, clay |
| `flex-magazine` | Magazine mastheads, target motifs and poster-scale show-off covers. | heading 30–54 pt · thick · left · UPPER | p/c 0/0 · hdr 0.55 · line · index · tbl accent | masthead / targets / radial accent2→accent @0° / gradient / fanout | flex-magazine, carnival, gallery |
| `swiss-asymmetry` | Strict Swiss grid interrupted by one huge off-axis circle. | heading 28–48 pt · none · left | p/c 0/0 · hdr 0.5 · plain · index · tbl accent | asymmetric / grid / none accent→accent2 @0° / none / linear | swiss-signal, metro, monochrome |
| `neo-brutalist` | Neon fields, hard offset shadows and deliberately knocked-off-axis boxes. | heading 26–46 pt · thick · left · UPPER | p/c 0/0 · hdr 0.52 · block · technical · tbl accent | brutalist / blocks / linear accent→accent2 @0° / gradient / parallel | brutal-signal, cobalt, citrus |
| `red-pen` | Editorial before-and-after copy with visible red correction marks. | heading 22–34 pt · offset · left | p/c 0.02/0.02 · hdr 0.62 · line · page · tbl accent | markup / markup / none accent→accent2 @0° / soft / sequential | redline, newsroom, clay |
| `synthwave` | Neon sunset, perspective grid and late-night gradient light. | heading 26–44 pt · none · left | p/c 0.04/0.04 · hdr 0.58 · plain · technical · tbl accent | synthwave / grid / linear bg_alt→accent2 @90° / gradient / stepped | synthwave, neon, nightwatch |
| `data-story` | One finding, one proof and a single decisive accent color. | heading 24–38 pt · hairline · left | p/c 0.02/0.02 · hdr 0.54 · line · index · tbl accent | data / blocks / none accent→accent2 @0° / none / linear | data-red, gallery, graphite |
| `broadsheet` | Newsprint hierarchy, masthead rules and narrow editorial columns. | heading 24–40 pt · double · left | p/c 0/0 · hdr 0.5 · line · technical · tbl accent | broadsheet / columns / none accent→accent2 @0° / none / sequential | broadsheet, legal, dossier |
| `bauhaus` | Primary-color geometry, playful circles and utilitarian bold type. | heading 28–50 pt · thick · left · UPPER | p/c 0/0 · hdr 0.52 · block · index · tbl accent | bauhaus / primary / none accent→accent2 @0° / rounded / parallel | bauhaus, cobalt, citrus |
| `blueprint-spec` | Drafting-blue technical plates with cyan linework and mono annotations. | mono 20–32 pt · double · left · UPPER | p/c 0/0 · hdr 0.46 · plain · technical · tbl ink | blueprint / grid / linear bg_alt→accent @90° / duotone / stepped | blueprint-spec, cockpit, cobalt |
| `encore` | Maximum-scale repeated typography and violet-magenta curtain energy. | heading 34–60 pt · none · left · UPPER | p/c 0/0 · hdr 0.48 · line · none · tbl accent | repeat / repeat / radial accent→accent2 @0° / gradient / fanout | encore, plum, carnival |
| `art-deco` | Symmetrical gold sunbursts, navy evening grounds and double frames. | heading 24–38 pt · frame · center | p/c 0.02/0.02 · hdr 0.58 · line · index · tbl accent | deco / sunburst / linear bg_alt→accent @0° / soft / converge | art-deco, concierge, plum |
| `overprint` | Translucent risograph inks, off-register type and overlapping color circles. | heading 26–44 pt · offset · left · UPPER | p/c 0.12/0.12 · hdr 0.62 · line · index · tbl accent | overprint / circles / blob accent→accent2 @155° / soft / parallel | overprint, risograph, lavender |
| `starburst` | Comic-book starbursts, hard shadows and unapologetic yellow-red contrast. | heading 30–52 pt · thick · left · UPPER | p/c 0/0 · hdr 0.5 · block · technical · tbl accent | starburst / starburst / radial accent→accent2 @0° / gradient / fanout | starburst, carnival, citrus |
| `code-review` | Terminal windows, traffic-light status and precise lint-style annotations. | mono 19–30 pt · double · left | p/c 0/0 · hdr 0.44 · plain · technical · tbl ink | code / grid / linear bg_alt→accent @90° / duotone / sequential | code-review, signal, cipher |
| `negative-space` | One circle, one statement and a large field of intentional silence. | heading 22–34 pt · none · left | p/c 0/0 · hdr 0.46 · plain · none · tbl accent | negative / none / none accent→accent2 @0° / none / linear | negative-space, gallery, museum |
| `route-story` | Transit-style routes, station nodes and a clear narrative main line. | heading 22–36 pt · thick · left | p/c 0.08/0.08 · hdr 0.5 · block · technical · tbl accent | route / routes / none accent→accent2 @0° / rounded / linear | route-story, metro, tundra |
| `taxonomy` | Four-color classification columns for structured explainers. | heading 23–38 pt · frame · left · UPPER | p/c 0.06/0.06 · hdr 0.56 · block · index · tbl accent | taxonomy / columns / linear bg_alt→accent @45° / rounded / parallel | taxonomy, civic, botanical |
| `bold-index` | Extreme scale contrast with one giant numeral and compact proof text. | heading 36–64 pt · none · left · UPPER | p/c 0/0 · hdr 0.44 · plain · none · tbl accent | stat / blocks / radial accent→accent2 @0° / gradient / stepped | bold-index, gallery, lavender |
| `maximum-confetti` | Maximum-volume confetti, radial rays and oversized declarative type. | heading 40–72 pt · none · left · UPPER | p/c 0/0 · hdr 0.46 · line · none · tbl accent | maximal / confetti / radial accent→accent2 @20° / gradient / fanout | maximum-confetti, carnival, neon |
| `warp-drive` | Vanishing-point speed lines and deep-blue cinematic acceleration. | heading 38–68 pt · none · left · UPPER | p/c 0.02/0 · hdr 0.48 · plain · none · tbl accent | warp / speedlines / linear bg_alt→accent @90° / gradient / sequential | warp-drive, nightwatch, cockpit |
| `spreadsheet-noir` | Dark dot-matrix ledgers, warning orange and oversized spreadsheet drama. | heading 28–48 pt · frame · left | p/c 0/0 · hdr 0.44 · plain · technical · tbl ink | spreadsheet / dotmatrix / radial accent→accent2 @0° / duotone / parallel | spreadsheet-noir, inferno, dossier |
| `chrome-future` | Chrome-blue orbital rings, centered display type and polished gradient light. | heading 32–58 pt · none · center · UPPER | p/c 0.16/0.16 · hdr 0.58 · line · none · tbl accent | chrome / circles / radial accent→accent2 @0° / gradient / converge | chrome-future, observatory, nightwatch |
| `system-overload` | RGB-split scanlines, repeated system labels and controlled visual overload. | mono 26–46 pt · double · left · UPPER | p/c 0/0 · hdr 0.42 · plain · technical · tbl ink | glitch / glitch / linear accent→accent2 @0° / duotone / stepped | system-overload, cipher, neon |
| `neon-fireworks` | Purple-night fireworks, confetti color and celebratory poster scale. | heading 36–64 pt · frame · center · UPPER | p/c 0.12/0.12 · hdr 0.54 · line · none · tbl accent | fireworks / fireworks / radial accent→accent2 @30° / gradient / fanout | neon-fireworks, carnival, neon |

Canonical style names are trimmed and case-insensitive. `get_style()` also accepts these legacy aliases: `modern` → `minimal`, `bold` → `swiss`, `tech` → `terminal`, `outline` → `frame`, `keynote` → `cinematic`, `cyber` → `cypherphunk`, `boardroom` → `corporate`, `villain` → `evil`, `hopeful` → `good`, `poster` → `mega`, `plain` → `boring`, `casefile` → `dossier`.

## Deck and slide overrides

```json
{
  "theme": "graphite",
  "style": "corporate",
  "slides": [
    {"type": "title", "title": "Threat briefing", "style": "evil", "theme": "inferno"},
    {"type": "process", "title": "Evidence converges", "style": "observatory",
     "theme": "observatory", "steps": [
       {"label": "Interviews", "detail": "User evidence"},
       {"label": "Telemetry", "detail": "Product evidence"},
       {"label": "Market scan", "detail": "External evidence"}]},
    {"type": "bullets", "title": "Deck style restored", "bullets": ["One"]}
  ]
}
```

Resolution order:

1. The deck base is explicit deck `style`, otherwise the selected theme’s `default_style`. Absolute defaults are theme `blueprint` and style `classic`.
2. Deck `style_options` create one derivative of that base.
3. A slide with `style` starts from that named preset. If it also has `style_options`, they refine the named preset; deck-level options are not implicitly carried into it.
4. A slide with only `style_options` refines the current deck style.
5. A slide with `theme` uses that palette/font set for the slide only. `theme_context()` restores the exact prior theme in `finally`, even when slide construction raises.
6. `style_context()` and `theme_context()` never mutate catalog objects or caller input.

`classic` keeps its original geometry: no gradient, motif, blob or new cover structure. Corporate and boring intentionally use clean minimal covers; evil uses a poster cover, three chevrons and a yellow-to-red blob gradient; cypherphunk uses near-black green, terminal green, electric purple and a hexagon system.

## The 51 override controls

Omitted options preserve the selected preset’s values. Point values are in pt; geometry values are in inches. `style_option_schema()` reports `classic` defaults plus the same ranges and choices.

| Area | Keys | Accepted values / constraints |
| --- | --- | --- |
| Title scale | `title_max_pt`, `title_min_pt` | 12–96 and 10–80; final `title_min_pt <= title_max_pt`. |
| Title role/case | `title_font`, `title_upper`, `head_align` | `heading`/`body`/`mono`; strict boolean; `left`/`center`. |
| Title rule | `head_rule` | `hairline`, `none`, `thick`, `double`, `frame`, `brackets`, `offset`. |
| Title box/spacing | `title_box_h`, `title_y`, `kicker_gap`, `head_gap` | 0.5–2.8, 0.2–1.4, 0.2–0.8, 0.15–0.8. |
| Body extent | `body_bottom` | 6.3–7.1; shared lower content boundary. |
| Kicker type/affixes | `kicker_pt`, `kicker_prefix`, `kicker_suffix` | 9–20 pt; prefix/suffix strings of at most 24 characters. |
| Panels/cards | `panel_radius`, `card_header_h`, `card_body_gap`, `card_radius`, `card_pad` | 0–0.35, 0.35–1.4, 0.15–0.55, 0–0.35, 0.12–0.6. |
| Sections | `section_mode`, `section_width` | `block`/`line`/`plain`; width 2.4–6.0. |
| Footer | `footer_mode`, `footer_y`, `footer_pt` | `page`/`index`/`technical`/`none`; y 6.6–7.35; type 8–14 pt. |
| Table | `table_header`, `table_row_h`, `table_pad_x`, `table_pad_y` | `accent`/`ink`/`bg_alt`; row height 0.24–0.65; horizontal padding 0.04–0.20; vertical padding 0.01–0.08. |
| Cover scale | `cover_max_pt`, `cover_min_pt` | 18–110 and 14–80; final `cover_min_pt <= cover_max_pt`. |
| Optional cover/end caps | `cover_side_max_pt`, `cover_plain_max_pt`, `end_max_pt` | 18–110, 18–110, 18–90; `null` removes a cap. |
| Cover alignment/rule | `cover_align`, `cover_rule_w` | `left`/`center`; rule width 0–3.0. |
| Quote | `quote_mark`, `quote_align`, `quote_max_pt`, `quote_min_pt` | Strict boolean; `left`/`center`; 14–60 and 10–40. |
| KPI/bullets | `kpi_max_pt`, `bullets_max_pt` | 18–72 and 12–36. |
| Cover composition | `cover_layout` | 32 native layouts: `classic`, `centered`, `split`, `poster`, `diagonal`, `spotlight`, `frame`, `minimal`, `masthead`, `asymmetric`, `brutalist`, `markup`, `synthwave`, `data`, `broadsheet`, `bauhaus`, `blueprint`, `repeat`, `deco`, `overprint`, `starburst`, `code`, `negative`, `route`, `taxonomy`, `stat`, `maximal`, `warp`, `spreadsheet`, `chrome`, `glitch`, `fireworks`. |
| Background motif | `background_motif` | 23 native motifs: `none`, `grid`, `chevrons`, `triangles`, `hexagons`, `circles`, `diagonal`, `waves`, `dots`, `blocks`, `targets`, `markup`, `columns`, `primary`, `repeat`, `sunburst`, `starburst`, `routes`, `confetti`, `speedlines`, `dotmatrix`, `glitch`, `fireworks`. |
| Gradient | `gradient_kind`, `gradient_from`, `gradient_to`, `gradient_angle` | `none`/`linear`/`radial`/`blob`; color tokens; angle 0–360. |
| Motif paint | `motif_token`, `motif_opacity` | Theme color token; opacity 0–0.5. |
| Image finish | `image_treatment` | `none`, `rounded`, `soft`, `duotone`, `gradient`. |
| Process diagram | `diagram_style` | `linear`, `sequential`, `parallel`, `converge`, `fanout`, `stepped`. |

## Process diagrams

`process` is the fifteenth slide archetype. It requires `title` and 2–8 `steps`; each step is a string or `{'label', 'detail', 'lane'}`. Optional `layout` overrides the style’s `diagram_style`. Nodes, labels and arrow connectors remain native editable shapes. Parallel lanes, converging inputs, fan-out outputs and stepped flows use the same accessible text and contrast rules as other slides.

## Validation and compatibility

Unknown keys, locked identity fields (`name`, `description`, `recommended_themes`), invalid choices, booleans used as numbers, non-finite numbers, out-of-range values and inverted fitting ranges fail with the offending key. Numeric ranges are inclusive. `customize_style()` uses `dataclasses.replace()` and never mutates its base or options.

Research direction: current presentation design favors tactile gradient blooms, geometric framing, editorial scale and modular compositions. Deckwright applies those selectively instead of making every style busy; clean corporate/legal presentations deliberately omit gradients and motifs.
