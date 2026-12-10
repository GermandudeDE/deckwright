# PowerPoint QA

Deckwright’s QA workflow mirrors the PowerPoint skill: validate the package,
validate native chart XML, audit accessibility and fit, check content, then
render and inspect every slide. Build performance is unaffected because these
checks run only when requested.

## Workflow

```powershell
python -m deckwright check spec.json
python -m deckwright build spec.json -o deck.pptx
python -m deckwright validate deck.pptx
python -m deckwright audit deck.pptx
python -m deckwright content-check deck.pptx
python -m deckwright render deck.pptx -o renders
python -m deckwright text deck.pptx
```

For the complete saved-file report:

```powershell
python -m deckwright validate deck.pptx --json
python -m deckwright content-check deck.pptx --require-notes --json
```

`validate` exits non-zero for package/chart errors. `audit` retains its existing
contrast/fit/alt-text contract. `content-check` exits non-zero for placeholder
errors. Warnings and informational notes never become invented failures.

## Python API

```python
from deckwright import (
    audit_content,
    audit_deck,
    extract_deck_text,
    qa_deck,
    render_deck,
    validate_deck,
    validate_ooxml,
    validate_chart_parts,
)

structural = validate_deck("deck.pptx")
accessibility = audit_deck("deck.pptx")
content = audit_content("deck.pptx", require_notes=True)
complete = qa_deck("deck.pptx", require_notes=True)
markdown = extract_deck_text("deck.pptx")
render = render_deck("deck.pptx", "renders", backend="auto")
```

All reports are read-only, deterministic apart from render elapsed time, and
JSON-serializable. `qa_deck()` tags each issue with its source: `ooxml`,
`chart`, `accessibility`, or `content`.

## Package and chart validation

`validate_ooxml()` checks:

- ZIP integrity and required OPC parts;
- well-formed XML and relationship targets;
- content-type declarations;
- unique and resolved slide IDs;
- orphan slide parts;
- presentation child order and native section-list placement;
- 16:9 slide size as a non-blocking compatibility warning.

`validate_ooxml(path, original=template.pptx)` baselines schema/order issues
already present in a template. ZIP, relationship, content-type and slide-ID
failures remain blocking.

`validate_chart_parts()` inspects saved `ppt/charts/chart*.xml` for supported
chart elements, axis-ID references, duplicate axis IDs, stacked-label rules,
cache counts/indexes, finite values and empty series. Shape-composed charts
remain native editable shapes and are covered by the normal accessibility and
fit audit.

## Public PPTX skill validation

Deckwright can also run the public Apache-2.0 PPTX skill validator, including
its bundled ECMA/ISO XSD schemas and PowerPoint-fatal slide/chart checks:

```powershell
python -m pip install -e ".[qa]"
python tools/validate_public_pptx.py deck.pptx --skill-path path/to/pptx-skill
```

The wrapper discovers `~/.claude/skills/pptx` or `~/.agents/skills/pptx` by
default; `DECKWRIGHT_PPTX_SKILL` and `--skill-path` override it. It records the
upstream source and pinned commit, returns structured JSON, forwards
`--original` for template-derived decks, and never uses the upstream
`--auto-repair` mode because that rewrites the input file.

Upstream source:
`https://github.com/K-Dense-AI/claude-scientific-writer` at commit
`9820740d252800ecf0b8fc066ffb5bf9659f4a51`.

## Content QA

`extract_deck_text()` emits Markdown with slide markers, text, tables, native
chart data, picture alt text and speaker notes. It reads `.pptx` and `.potx`
without modifying the source.

`audit_content()` detects:

- leftover `xxx`, `lorem`, `ipsum`, `TODO`, `[insert` and template-layout text;
- literal bullet glyphs instead of native bullets;
- titles ending in a period;
- effectively empty slides;
- duplicate titles;
- missing notes when `require_notes=True`.

## Rendering and visual QA

```powershell
python -m deckwright render deck.pptx -o renders --backend auto --width 1600
python -m deckwright render deck.pptx -o renders --backend powerpoint --no-contact-sheet
python -m deckwright render deck.pptx -o renders --backend libreoffice --json
```

- `auto` tries dedicated Windows PowerPoint COM first, then LibreOffice and
  `pdftoppm`.
- PowerPoint opens the source read-only and never reuses an already-open
  presentation window.
- Stale `slide*.png` files are removed before each clean render.
- Output includes every slide PNG, labeled 3×4 contact sheets and
  `render_manifest.json`.
- The manifest records backend, dimensions, slide/file counts, contact sheets,
  font-reliability warnings and elapsed seconds.

PowerPoint is the compatibility oracle for motion and section/layout behavior.
LibreOffice is a portable visual fallback, not proof of PowerPoint slideshow
semantics. If neither backend is installed, `render_deck` raises `RenderError`
with setup guidance.

## Layouts, sections and editability

Deckwright maps archetypes to named PowerPoint layouts such as
`Deckwright Title`, `Deckwright Section`, `Deckwright Content`,
`Deckwright Chart`, `Deckwright Table` and `Deckwright Image`. Cloned stock
placeholders are removed before Deckwright writes its own editable geometry,
so the visible result remains unchanged.

Decks with section dividers receive native `p14:sectionLst` entries. Slides
before the first divider belong to an implicit `Opening` section; each divider
starts a named section. Decks without dividers do not gain an empty section
list.

## MCP

The stdio server exposes:

- `validate_deck_tool(path, original="")`
- `qa_deck_tool(path, original="", require_notes=false)`
- `extract_deck_text_tool(path)`
- `audit_content_tool(path, require_notes=false)`
- `render_deck_tool(path, output_dir="renders", backend="auto", width=1600, contact_sheet=true)`

Errors are returned as bounded `VALIDATION ERROR`, `CONTENT ERROR` or
`RENDER ERROR` messages instead of tracebacks.

## Verification rule

Unit tests prove diagnostics and deterministic behavior; they do not replace
host verification. For release candidates, render through PowerPoint, inspect
all contact sheets, open high-risk slides at full resolution, and verify that
PowerPoint opens layouts/sections without repair.
