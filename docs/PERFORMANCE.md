# Performance

Measured on Python 3.13.14 on Windows with the bundled specs, using three or
five timed runs per spec as noted. PPTX outputs were written to the session
scratch directory. Runs used the normal image/search/map caches; a fresh
machine may pay provider latency on its first build.

## Commands

```bash
python tools/benchmark.py --runs 5 --profile
python -m deckwright check decks/feature_test.json
```

The benchmark reports median, minimum, maximum and every run for both build
and audit. `--profile` adds `cProfile` output for the 37-slide feature test.
Custom specs can be passed as positional paths. `check` runs deterministic
static preflight only: no PPTX, image fetch, network request or file write.

## Warm-cache results

| Spec | Slides | Native charts | PPTX size | Build median | Audit median |
| --- | ---: | ---: | ---: | ---: | ---: |
| `examples/demo_spec.json` | 21 | 5 | 1,366,822 bytes | 0.329 s | 0.126 s |
| `decks/feature_test.json` | 37 | 17 | 1,656,197 bytes | 0.501 s | 0.196 s |
| `decks/cold_war_germany.json` | 15 | 1 | 1,563,195 bytes | 0.241 s | 0.075 s |
| `showcase/concept_showcase.json` | 41 | 3 | 436,487 bytes | 1.835 s | 0.240 s |
| `showcase/map_flat_morph.json` | 7 | 0 | 1,159,429 bytes | 0.277 s | 0.035 s |
| `showcase/map_africa_countries.json` | 54 | 0 | 19,030,818 bytes | 3.493 s | 0.256 s |
| `showcase/all_styles_showcase.json` | 350 | 57 | 4,101,896 bytes | 7.800 s | 2.050 s |

All audits passed with zero errors, warnings or info notes. Every row uses
a five-run warm-cache median. Map frames are unique PNG derivatives, so long
tours produce larger PPTX files. File sizes and timings vary slightly with
image metadata and machine load.

Static preflight of the 37-slide feature spec had a **0.00051 s median** over
25 in-process runs (0.00048–0.00104 s). It catches schema/catalog/chart-data
mistakes early; it does not replace the saved-artifact audit.

## What changed

1. **Search-result cache.** Wikimedia/Pexels JSON is stored under
   `~/.deckwright/cache/search/` for 24 hours. Keys include the full request
   URL and an authorization-header hash without persisting secrets. Corrupt,
   malformed or expired entries are discarded and refetched. Writes are atomic,
   failures do not break a build, and the directory is bounded to 512 files.
2. **Image-cache reuse.** Pexels requests enough results for both six-hit
   previews and subsequent `pick` builds. Download digests use cleaned URLs so
   tracking-parameter variants share bytes. Successful Pillow verification is
   memoized by absolute path, size and nanosecond mtime for the current build;
   a new process or changed file still validates the bytes.
3. **Audit metadata.** Each slide shape's geometry, kind, fill and alpha are
   read once. Paragraph/run properties are read once per text shape, reused for
   contrast and overflow, and repeated foreground/background contrast pairs
   are memoized. Translucent solids composite over known paint; high-opacity
   scrims preserve the legacy saved-artifact result. All three bundled baselines
   still match exactly.
4. **Shape-chart cell cloning.** Heatmap, treemap and waffle cells clone a
   detached, styled `p:sp` prototype instead of rebuilding every property.
   Transform, fill and unique `cNvPr` identity are updated per clone. Every
   cell remains an individual editable shape; z-order, line, shadow, radius,
   save/reopen behavior and audit results are regression-tested against the
   original construction path.
5. **Shared validation and table auditing.** Chart data is validated once by
   a shared module used by both preflight and chart construction, eliminating
   rule drift and raw conversion/index errors. The audit now checks table-cell
   text contrast and the 9 pt floor while preserving the original reports for
   all three bundled decks.
6. **Offline map-frame cache.** Bundled Natural Earth geometry renders flat
   and globe frames without network access. Atomic PNG writes are bounded to
   256 files; unavailable disk caches fall back to temporary storage and then
   an in-memory stream. Cache keys include camera, projection, palette and
   highlighted country IDs.
7. **Compound reference geometry.** The 24 Style Flex presets translate dense
   confetti, speed lines, dot matrices, glitch bars and fireworks into one
   native `a:custGeom` shape with many closed paths. The heaviest reference
   slide had 652 shapes; the new style covers peak at 9 decorations and the
   six-example style blocks peak at 39 shapes. Reference covers own their
   complete motif, so valid background-motif overrides cannot duplicate it.
8. **Native PPTX QA integration.** Package/relationship/content-type checks,
   saved chart XML validation, content extraction, placeholder QA, portable
   rendering, named layouts and native sections run outside the normal build
   path. Composite `validate_deck`/`qa_deck`, CLI and MCP tools expose the
   complete workflow without changing existing audit baselines.
9. **Visual Concept Compiler.** Twenty-eight concepts and twenty procedural
   scenes compile into bounded native slide graphs. The 41-slide showcase
   builds in 1.835 s and audits in 0.240 s at five-run medians; its busiest
   slide uses 38 shapes and no geometry leaves the 16:9 canvas.

The original pre-cache 37-slide baseline was 9.051 s. The current warm median
is 0.501 s (about 18.1× faster overall, across separate measurement sessions).
Alpha-aware visual auditing adds work relative to the earlier 0.419 s build /
0.179 s audit record; the per-run values above are the current reproducible
result. Machine load affects exact ratios.

## Current profile

The profiled 37-slide build took 0.884 s. Native chart construction accounted
for 0.747 s in `chart_slide`, including 0.245 s in chart creation. Network I/O
is no longer a warm-build hotspot.

The profiled audit took 0.311 s. Paint records took 0.136 s, text metadata
0.079 s and opening the PPTX package 0.048 s. The remaining cost is primarily
python-pptx XML property access, including alpha inspection, not repeated
contrast maths.

## Agent-payload size

Compact mode omits repeated prose/examples, not valid vocabulary. Sizes below
are minified UTF-8 JSON bytes from the live catalogs.

| Payload | Full | Compact | Reduction |
| --- | ---: | ---: | ---: |
| Spec contract | 158,102 | 16,247 | 89.7% |
| Playbook | 8,671 | 2,253 | 74.0% |
| Motion catalog | 745 | 536 | 28.1% |

`quick_contract()` is 10,951 bytes; `compact_catalog()` is 31,979 bytes with all
57 style descriptions, 51 option keys, 57 theme names, the compact map
selection catalog, visual concepts and the native PPTX QA workflow. MCP catalog/schema tools
default to compact output; `compact=false` remains available. CLI catalogs
accept `--compact`.

## Reference-style performance

The performance-heavy Style Flex volume contains 652 shapes on its busiest
slide and 510 on another. Deckwright preserves the visual families with
compound native geometry: the new covers use at most 9 decoration shapes,
and no six-example style block exceeds 39 shapes. The 350-slide catalog builds
in 7.800 s and audits in 2.050 s at the measured medians. Every motif remains
editable; no reference artwork is flattened into a screenshot.


## Agent-command startup

Seven fresh-process runs on the same Windows/Python setup produced these
medians: `contract` 0.471 s, `catalog` 0.457 s, `check` 0.468 s and
`tools/check_docs.py` 0.464 s. The shared cost is package import, dominated by
python-pptx/Pillow; in-process preflight of the 37-slide spec remains about
0.00051 s. Long-lived Python/MCP sessions amortize that startup cost.

## Reproducibility notes

- Run the benchmark twice on a fresh machine: the first run populates
  search/download/crop caches; the second measures warm behavior.
- Map tours use the bundled geometry and `~/.deckwright/maps`; the first run
  populates frame PNGs and later runs measure warm rendering/package cost.
- The audit opens the saved PPTX and measures the artifact, so it includes
  package load time.
- Cold-cache builds still depend on provider latency. Use local image paths or
  `source: "local"` for deterministic/offline builds, or
  `"fallback": "placeholder"` when a failed fetch should not stop the deck.
- Static rendering through PowerPoint COM is intentionally not part of the
  numerical benchmark; it is a separate host-compatibility and visual QA step.
