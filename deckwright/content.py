"""Native content extraction and content QA for finished decks.

Unlike rendering, this reads the OOXML package directly: every text frame,
table cell, native chart series, picture description and speaker note is
available without a PowerPoint install.  The package is opened from bytes, so
neither extraction nor audit can mutate the file on disk.

Only the finished file matters here.  Decks built by other tools are read with
the same code path as Deckwright decks.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

_SUPPORTED_SUFFIXES = {".pptx", ".potx"}
_SLIDE_MARKER = "<!-- Slide number: {number} -->"
_BULLET_GLYPH = "\u2022"

# Patterns for text a human left in a template by mistake.  Matched against
# everything the extractor can see, including notes, alt text and chart data.
_PLACEHOLDER_PATTERNS = (
    (re.compile(r"xxx", re.IGNORECASE), "xxx"),
    (re.compile(r"lorem", re.IGNORECASE), "lorem"),
    (re.compile(r"ipsum", re.IGNORECASE), "ipsum"),
    (re.compile(r"\btodo\b", re.IGNORECASE), "TODO"),
    (re.compile(r"\[insert", re.IGNORECASE), "[insert"),
    (re.compile(r"\bthis\s+(?:page|slide)\b.{0,120}?\blayout\b",
                re.IGNORECASE | re.DOTALL), "this page/slide ... layout"),
)

# Decorative paint, rules and footers are not slide content for the empty-slide check.
_DECORATIVE_WORDS = ("decoration", "background", "footer", "kicker", "rule")
_SKIP_SHAPE_TYPES = {getattr(MSO_SHAPE_TYPE, "LINE", None)}


def _load(path: str | Path) -> Presentation:
    """Open a .pptx/.potx package read-only, independent of its file suffix."""
    source = Path(path)
    if source.suffix.lower() not in _SUPPORTED_SUFFIXES:
        raise ValueError(
            f"content extraction supports .pptx and .potx files, got "
            f"{source.suffix or source.name!r}")
    with source.open("rb") as handle:
        return Presentation(io.BytesIO(handle.read()))


def _attr(shape, name: str) -> str:
    """Read a cNvPr attribute (shape name or alt text) without side effects."""
    try:
        node = shape._element.find(".//" + qn("p:cNvPr"))
        if node is None:
            return ""
        return (node.get(name) or "").strip()
    except (AttributeError, TypeError, ValueError):
        return ""


def _shape_name(shape) -> str:
    return _attr(shape, "name")


def _alt_text(shape) -> str:
    # PowerPoint writes screen-reader alt text to cNvPr/@descr.
    return _attr(shape, "descr")


def _paragraphs(text_frame) -> list[str]:
    """Non-blank paragraph texts, preserving the paragraph boundaries."""
    if text_frame is None:
        return []
    try:
        paragraphs = text_frame.paragraphs
    except (AttributeError, TypeError, ValueError):
        return []
    texts = []
    for paragraph in paragraphs:
        text = (getattr(paragraph, "text", "") or "").strip()
        if text:
            texts.append(text)
    return texts


def _is_decorative(shape, name: str = "") -> bool:
    name = (name or _shape_name(shape)).casefold()
    return any(word in name for word in _DECORATIVE_WORDS)


def _find_title(slide) -> tuple[str, object | None]:
    """Return (title text, title shape) using placeholders or Deckwright names."""
    try:
        placeholder = slide.shapes.title
    except (AttributeError, TypeError, ValueError):
        placeholder = None
    if placeholder is not None and getattr(placeholder, "has_text_frame", False):
        text = " ".join(_paragraphs(placeholder.text_frame))
        if text:
            return text, placeholder

    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        name = _shape_name(shape).casefold()
        if "title" not in name or "subtitle" in name:
            continue
        if _is_decorative(shape, name):
            continue
        text = " ".join(_paragraphs(shape.text_frame))
        if text:
            return text, shape

    # Foreign decks do not always use a title placeholder.  The highest
    # non-decorative text shape is the least surprising fallback; ignore
    # page numbers and other punctuation-only rune boxes.
    candidates: list[tuple[int, str]] = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        name = _shape_name(shape).casefold()
        if _is_decorative(shape, name) or "subtitle" in name:
            continue
        texts = _paragraphs(shape.text_frame)
        if not texts or all(re.fullmatch(r"[\W\d_]+", t) for t in texts):
            continue
        candidates.append((int(shape.top or 0), " ".join(texts)))
    if candidates:
        candidates.sort(key=lambda item: item[0])
        return candidates[0][1], None
    return "", None


def _format_value(value) -> str:
    """Chart values come back as floats; keep whole numbers readable."""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _chart_block(shape, body: list[str], search: list[str]) -> None:
    """Emit native chart categories, series, values and any alt text."""
    body.append("### Chart")
    alt = _alt_text(shape)
    if alt:
        body.append(f"- Alt text: {alt}")
        search.append(alt)
    try:
        chart = shape.chart
        plots = list(chart.plots)
        series_list = list(chart.series)
        has_title = bool(chart.has_title)
        chart_title = ""
        if has_title and chart.chart_title is not None:
            chart_title = chart.chart_title.text_frame.text.strip()
    except (AttributeError, TypeError, ValueError):
        return

    if chart_title:
        body.append(f"- Chart title: {chart_title}")
        search.append(chart_title)

    categories: list[str] = []
    if plots:
        try:
            categories = [str(cat) for cat in plots[0].categories]
        except (AttributeError, TypeError, ValueError):
            categories = []
    if categories:
        line = "- Categories: " + ", ".join(categories)
        body.append(line)
        search.append(line)

    for series in series_list:
        try:
            name = str(series.name)
        except (AttributeError, TypeError, ValueError):
            name = ""
        try:
            values = [_format_value(v) for v in series.values]
        except (AttributeError, TypeError, ValueError):
            values = []
        line = f'- Series "{name}": {", ".join(values)}'
        body.append(line)
        search.append(line)
        if categories and values:
            pairs = []
            for index, value in enumerate(values):
                label = categories[index] if index < len(categories) else str(index + 1)
                pairs.append(f"{label}={value}")
            data = f"- Data ({name}): " + ", ".join(pairs)
            body.append(data)
            search.append(data)


def _table_block(shape, body: list[str], search: list[str],
                 paragraphs: list[dict] | None = None, shape_name: str = "") -> None:
    """Emit a Markdown table plus the description on the graphic frame."""
    body.append("### Table")
    alt = _alt_text(shape)
    if alt:
        body.append(f"- Alt text: {alt}")
        search.append(alt)
    try:
        rows = []
        for row in shape.table.rows:
            cells = []
            for cell in row.cells:
                if paragraphs is not None:
                    for para in cell.text_frame.paragraphs:
                        text = (getattr(para, "text", "") or "").strip()
                        if text:
                            paragraphs.append({"text": text, "shape": shape_name,
                                               "literal": _literal_bullet(para)})
                text = " ".join(_paragraphs(cell.text_frame))
                search.append(text)
                cells.append(text.replace("|", r"\|"))
            rows.append(cells)
    except (AttributeError, TypeError, ValueError):
        return
    for index, cells in enumerate(rows):
        body.append("| " + " | ".join(cells) + " |")
        if index == 0:
            body.append("| " + " | ".join("---" for _ in cells) + " |")


def _picture_block(shape, body: list[str], search: list[str]) -> None:
    alt = _alt_text(shape)
    line = f"- Picture alt text: {alt}" if alt else "- Picture (no alt text)"
    body.append(line)
    search.append(line)


def _notes_of(slide) -> str:
    try:
        if not slide.has_notes_slide:
            return ""
        frame = slide.notes_slide.notes_text_frame
        return "\n".join(_paragraphs(frame))
    except (AttributeError, TypeError, ValueError):
        return ""


def _literal_bullet(paragraph) -> bool:
    """True when a '•' was typed into the text, not just a marker run."""
    text = (getattr(paragraph, "text", "") or "").strip()
    if not text.startswith(_BULLET_GLYPH):
        return False
    try:
        runs = [r for r in paragraph.runs if (getattr(r, "text", "") or "").strip()]
    except (AttributeError, TypeError, ValueError):
        return True
    for index, run in enumerate(runs):
        run_text = (getattr(run, "text", "") or "").strip()
        if not run_text.startswith(_BULLET_GLYPH):
            continue
        # Deckwright's marker is a standalone first run. A glyph baked into
        # the content run (including after that marker) is a leftover.
        if index == 0 and run_text == _BULLET_GLYPH and len(runs) >= 2:
            continue
        return True
    return False


def _collect_slide(slide, number: int) -> dict:
    title, title_shape = _find_title(slide)
    body: list[str] = []
    search: list[str] = []
    paragraphs: list[dict] = []
    pictures = charts = tables = 0
    has_content = False
    map_frame = False

    for shape in slide.shapes:
        name = _shape_name(shape)
        decorative = _is_decorative(shape, name)

        if getattr(shape, "has_chart", False):
            charts += 1
            has_content = True
            _chart_block(shape, body, search)
            continue
        if getattr(shape, "has_table", False):
            tables += 1
            has_content = True
            _table_block(shape, body, search, paragraphs, name)
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            pictures += 1
            has_content = True
            map_frame = map_frame or name == "Deckwright World Map"
            _picture_block(shape, body, search)
            continue

        if getattr(shape, "has_text_frame", False):
            texts = []
            for paragraph in shape.text_frame.paragraphs:
                text = (getattr(paragraph, "text", "") or "").strip()
                if not text:
                    continue
                texts.append(text)
                paragraphs.append({"text": text, "shape": name,
                                   "literal": _literal_bullet(paragraph)})
                search.append(text)
            if texts:
                if title_shape is None or (
                        getattr(shape, "_element", None) is not title_shape._element):
                    body.extend(f"- {text}" for text in texts)
                if not decorative:
                    has_content = True
            continue

        # A real, non-decorative shape is content even with no text in it.
        if (not decorative and shape.shape_type not in _SKIP_SHAPE_TYPES):
            has_content = True

    notes = _notes_of(slide)
    if notes:
        search.append(notes)
    return {
        "number": number,
        "title": title,
        "body": body,
        "search_text": "\n".join(search),
        "paragraphs": paragraphs,
        "notes": notes,
        "pictures": pictures,
        "charts": charts,
        "tables": tables,
        "has_content": has_content,
        "is_map": map_frame,
    }


def _extract(path: str | Path) -> dict:
    source = Path(path)
    prs = _load(source)
    records = [_collect_slide(slide, number)
               for number, slide in enumerate(prs.slides, 1)]

    markdown: list[str] = []
    for record in records:
        markdown.append(_SLIDE_MARKER.format(number=record["number"]))
        markdown.append(f"## Slide {record['number']}")
        if record["title"]:
            markdown.append(f"### Title: {record['title']}")
        markdown.extend(record["body"])
        if record["notes"]:
            markdown.append("### Speaker notes")
            markdown.extend(record["notes"].splitlines())
        markdown.append("")
    text = "\n".join(markdown).rstrip() + "\n"

    stats = {
        "slides": len(records),
        "notes": sum(1 for r in records if r["notes"]),
        "pictures": sum(r["pictures"] for r in records),
        "charts": sum(r["charts"] for r in records),
        "tables": sum(r["tables"] for r in records),
        "characters": len(text),
        "chars": len(text),
    }
    return {
        "path": str(source.resolve()),
        "markdown": text,
        "records": records,
        "stats": stats,
    }


def extract_deck_text(path: str | Path) -> str:
    """Return every slide's readable content as Markdown.

    Each slide starts with an HTML ``<!-- Slide number: N -->`` marker, then
    its title, text frames, tables, native chart data, picture alt text and
    speaker notes.  The source package is never modified.
    """
    return _extract(path)["markdown"]


def _issue(slide: int, severity: str, kind: str, detail: str,
           text: str = "", shape: str = "") -> dict:
    return {
        "slide": slide,
        "severity": severity,
        "kind": kind,
        "detail": detail,
        "shape": shape,
        "text": str(text)[:60],
    }


def audit_content(path: str | Path, *, require_notes: bool = False) -> dict:
    """Check a deck's content for template leftovers and editorial mistakes.

    ``ok`` is false only for errors; warnings and optional notes are reported
    but do not block a deck.  ``counts`` and all ``stats`` are plain JSON
    primitives, so the result can be returned by a CLI or MCP tool directly.
    """
    data = _extract(path)
    issues: list[dict] = []
    seen_titles: dict[str, int] = {}

    for record in data["records"]:
        number = record["number"]

        for pattern, label in _PLACEHOLDER_PATTERNS:
            match = pattern.search(record["search_text"])
            if match:
                snippet = re.sub(r"\s+", " ", match.group(0)).strip()
                issues.append(_issue(
                    number, "error", "placeholder-text",
                    f"leftover placeholder text matching {label!r}", snippet))

        for paragraph in record["paragraphs"]:
            text = paragraph["text"]
            if paragraph["literal"]:
                issues.append(_issue(
                    number, "warning", "literal-bullet",
                    "literal bullet glyph at paragraph start; use native bullets",
                    text, paragraph["shape"]))

        title = record["title"]
        if title and title.rstrip().endswith("."):
            issues.append(_issue(
                number, "warning", "title-period",
                "slide title ends in a period", title))

        if not record["has_content"]:
            issues.append(_issue(
                number, "warning", "empty-slide",
                "slide has no meaningful text, picture, chart, table, or "
                "non-background shape"))

        if require_notes and not record["notes"]:
            issues.append(_issue(
                number, "info", "missing-notes", "slide has no speaker notes"))

        key = " ".join(title.casefold().split()) if title else ""
        if key:
            if key in seen_titles:
                first_number, first_is_map = seen_titles[key]
                if not (record["is_map"] or first_is_map):
                    issues.append(_issue(
                        number, "warning", "duplicate-title",
                        f"duplicate slide title; first used on slide {first_number}",
                        title))
            else:
                seen_titles[key] = (number, record["is_map"])

    counts = {severity: sum(1 for i in issues if i["severity"] == severity)
              for severity in ("error", "warning", "info")}
    return {
        "ok": counts["error"] == 0,
        "issues": issues,
        "counts": counts,
        "stats": data["stats"],
        "path": data["path"],
    }
