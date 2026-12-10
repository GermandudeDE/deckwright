# Country tours and native Morph

Deckwright can turn a country or region list into a click-through PowerPoint tour. Each stop is a full-bleed world-map frame with the current country highlighted green by default. Between stops, native PowerPoint **Morph** moves the same-named map picture while the country label, detail and metadata remain editable text.

The map feature is available through the JSON `map` archetype, `DeckBuilder.map_sequence()`, `build_map()`, the `deckwright map` CLI command, and the MCP `build_map` tool. Selection is by name, ISO code or JSON object; Deckwright does not require an interactive map UI.

## Quick start

```powershell
python -m deckwright maps
python -m deckwright map Kenya Japan --projection globe --camera zoom -o country_tour.pptx
python -m deckwright map --region Africa -o africa.pptx
python -m deckwright map --region Africa --group -o africa_overview.pptx
python -m deckwright audit country_tour.pptx
```

`--region Africa` expands to 52 alphabetical country stops. `--region Africa --group` creates one stop that highlights all 52 countries together. Repeat `--region` for more regions, or use `--stop` for custom labels, details and colors:

```powershell
python -m deckwright map Kenya Japan --stop '{"country":"Brazil","label":"Amazon","detail":"Field visit","color":"#06B6D4"}' --highlight-mode fade
```

List every supported option with `python -m deckwright map --help`.

## JSON contract

One `map` input slide expands into as many PowerPoint slides as there are stops. Other archetypes remain one-to-one.

```json
{
  "theme": "signal",
  "style": "classic",
  "slides": [
    {"type": "title", "title": "Country tour", "subtitle": "Click to move between stops"},
    {
      "type": "map",
      "title": "Country tour",
      "projection": "globe",
      "camera": "zoom",
      "zoom": 2,
      "highlight_mode": "morph",
      "duration_ms": 1100,
      "advance_on_click": true,
      "show_labels": true,
      "countries": [
        {"country": "Kenya", "label": "Kenya", "detail": "East Africa"},
        {"country": "Japan", "label": "Japan", "detail": "East Asia"}
      ]
    },
    {"type": "end", "text": "Questions?"}
  ]
}
```

The first map stop fades in. Later stops use Morph by default. A slide-level `transition` or `animation` overrides the map default for every expanded stop; `"none"` disables it.

### Selection

`countries` accepts country names, ISO2/ISO3 codes, common aliases such as `USA`, `UK`, `UAE` and `South Korea`, or objects with:

| Key | Meaning |
| --- | --- |
| `country` | Exactly one country name or ISO code. |
| `region` | Exactly one region name; used instead of `country`. |
| `label` | Optional display label; defaults to the canonical country/region name. |
| `detail` | Optional card detail; defaults to the map slide `subtitle`. |
| `group` | Region-only strict boolean. `true` highlights the entire region in one stop. |
| `color` | Optional `#RRGGBB` highlight color for this stop. |

`regions` is a list of region names. It supports continents, subregions, UN regions and `World`. The bundled Natural Earth 1:110m dataset contains 177 records: `Africa` 52, `Europe` 39, `Asia` 47 and `World` 177. Selection is deterministic, deduplicated and capped at 200 stops. Unknown names include the JSON path and close suggestions.

## Options

| Key | Default | Valid values / meaning |
| --- | --- | --- |
| `projection` | `flat` | `flat` or `globe`. Globe rendering clips geometry at the horizon and draws a graticule. |
| `camera` | `pan` | `overview`, `pan` or `zoom`. Overview forces 1×; zoom is 35% tighter than pan, capped at 6×. |
| `zoom` | `2` | Finite number 1–6. |
| `highlight_mode` | `morph` | `morph`, `fade` or `trail`; details below. |
| `highlight_color` | `#22C55E` | Any `#RRGGBB`; per-stop colors override it. |
| `land_color` | theme tint | `#RRGGBB` or `null`. |
| `ocean_color` | theme alternate ground | `#RRGGBB` or `null`. |
| `border_color` | theme secondary ink | `#RRGGBB` or `null`. |
| `duration_ms` | `1100` | Whole number 100–5000. |
| `advance_on_click` | `true` | Strict boolean. Presenter clicks advance the tour. |
| `show_labels` | `true` | Strict boolean. Controls the editable label/detail/metadata card. |
| `subtitle` | `""` | Default detail for stops without their own `detail`. |
| `note` | `""` | Speaker notes copied to every expanded stop. |

### Highlight behavior

- **`morph`** — the current highlight is baked into the same map picture. The picture moves and the green country changes as part of the Morph object.
- **`fade`** — the base map keeps a stable picture name, while a separate transparent overlay has a unique name per slide. A native entrance fade makes the highlight appear after the camera arrives.
- **`trail`** — the current country is fully green and previously visited countries remain green at reduced strength.

### Camera and projection

- **`overview`** keeps the whole world centered and uses 1× zoom.
- **`pan`** centers each selected country while retaining the requested zoom.
- **`zoom`** centers each country and applies a tighter 1.35× framing, capped at 6×.
- **`globe`** rotates the visible hemisphere toward each stop. Flat rendering wraps safely at the dateline.

The map pictures are raster derivatives, matching the Photoshop-to-PowerPoint workflow. Country labels, details, metadata, speaker notes, transitions and entrance animations remain native and editable. Charts elsewhere in the deck are unaffected.

## Python API

```python
from deckwright import build_map, map_catalog

print(map_catalog()["regions"])
result = build_map(
    ["Kenya", "Japan"],
    output_path="country_tour.pptx",
    title="Country tour",
    projection="globe",
    camera="zoom",
    highlight_mode="morph",
)
print(result["slides"])
```

For full control inside an existing presentation:

```python
from deckwright import DeckBuilder

builder = DeckBuilder(theme="signal", style="classic")
slides = builder.map_sequence(
    "Country tour",
    ["Kenya", "Japan"],
    projection="globe",
    camera="zoom",
    highlight_mode="fade",
)
builder.save("country_tour.pptx")
```

`map_catalog` with `compact=False` adds all 177 geometry-free country records. `expand_selection()`, `normalize_map_options()` and `render_map_frame()` are also public.

## MCP

- `map_catalog(compact=true)` returns projections, camera modes, highlight modes, defaults, limits and all region names/counts. `compact=false` adds country metadata.
- `build_map(...)` accepts the same selection and option values plus `output_path`, `title`, `theme`, `style`, `style_options` and `group_regions`.

The tool uses bundled geometry and performs no network request. Errors return `SPEC ERROR`, `MAP ERROR` or `BUILD ERROR` text with the named location and valid choices.

## Offline data, caching and limits

Geometry comes from Natural Earth 1:110m Admin 0 countries, which is public domain. It is bundled in `deckwright/data/world_countries.json`; normal builds do not download anything. `tools/build_world_map_data.py` is the maintenance updater.

Rendered PNG frames are cached under `~/.deckwright/maps`. The cache is atomic, bounded to 256 PNGs and non-fatal: if the home cache is unavailable, Deckwright tries temporary storage and finally an in-memory image stream. Cache keys include projection, camera, center, zoom, palette, highlight mode and highlighted country IDs.

Natural Earth 1:110m is generalized for small-scale maps; it is not survey-grade or a source for precise borders. The feature does not infer political claims beyond the source dataset. Morph requires a PowerPoint version that supports it; Deckwright emits a native fade fallback for older hosts.

## Verification

```powershell
python tools/build_map_showcase.py
python -m deckwright audit showcase/map_flat_morph.pptx
python tools/verify_motion.py showcase/map_flat_morph.pptx --json
python tools/render_deck.py showcase/map_flat_morph.pptx
```

Unit tests prove selection, validation, cache behavior, same picture names/geometry, exact `p159:morph` XML, fallback transitions and overlay targets. **Only PowerPoint can prove slideshow interpolation and timing.** Open the deck in PowerPoint, run the slideshow and inspect `SlideShowTransition.EntryEffect`, `Duration`, `AdvanceOnClick` and `TimeLine.MainSequence`.

The recorded PowerPoint COM check covered 86 map slides: 75 transitions reported
Morph effect `3954`, all durations/click settings matched, and 10 fade-overlay
entrances appeared in `MainSequence`. See
[map_host_verification.json](../showcase/map_host_verification.json).
