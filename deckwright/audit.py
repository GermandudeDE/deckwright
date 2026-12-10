"""Static quality audit for a built deck.

The build step cannot check what a reader will actually experience: it writes
shapes it believes fit. This module reads the finished ``.pptx`` back and
measures the result directly —

- WCAG 2.1 contrast of every text run against its painted backdrop;
- type sizes, including anything below a readable floor;
- text that no longer fits its box (a build-time estimate was wrong);
- pictures, native charts and tables with no alt text;
- how much of the data story is a native, editable chart.

Nothing here mutates the file, so it is safe to run on any deck, including
ones Deckwright did not build.
"""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from .fit import needed_height_in

EMU_PER_IN = 914400.0

MIN_CONTRAST = 4.5          # WCAG AA for normal text
MIN_CONTRAST_LARGE = 3.0    # WCAG AA for >=18pt, or >=14pt bold
LARGE_PT = 18.0
LARGE_BOLD_PT = 14.0
MIN_FONT_PT = 9.0
OVERFLOW_TOLERANCE = 1.05   # the height estimate is rough: flag clear overflow

DEFAULT_TEXT_PT = 14.0


# --------------------------------------------------------------------------- #
# color maths (WCAG 2.1 relative luminance)
# --------------------------------------------------------------------------- #

def _hex_rgb(value: str) -> tuple[int, int, int]:
    """``'#RRGGBB'`` -> ``(r, g, b)``."""
    hx = str(value).lstrip("#")
    return tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]


def _to_rgb(color) -> tuple[int, int, int] | None:
    """A pptx color object -> ``(r, g, b)``, or None when it has no RGB."""
    try:
        hx = str(color)
        if len(hx) != 6:
            return None
        return tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]
    except (TypeError, ValueError):
        return None


def _channel(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb) -> float:
    """WCAG relative luminance of an ``(r, g, b)`` triple."""
    r, g, b = (x / 255.0 for x in rgb)
    return 0.2126 * _channel(r) + 0.7152 * _channel(g) + 0.0722 * _channel(b)


def contrast_ratio(fg, bg) -> float:
    """WCAG contrast ratio between two ``(r, g, b)`` triples: 1.0 .. 21.0."""
    a, b = relative_luminance(fg), relative_luminance(bg)
    hi, lo = max(a, b), min(a, b)
    return round((hi + 0.05) / (lo + 0.05), 2)


# --------------------------------------------------------------------------- #
# shape inspection
# --------------------------------------------------------------------------- #

def _slide_rgb(slide) -> tuple[int, int, int]:
    """The slide's own background, which is what text is read against."""
    try:
        fill = slide.background.fill
        if fill.type == MSO_FILL.SOLID:
            rgb = _to_rgb(fill.fore_color.rgb)
            if rgb is not None:
                return rgb
    except (AttributeError, TypeError, ValueError):
        pass
    return (255, 255, 255)


def _run_rgb(run) -> tuple[int, int, int] | None:
    try:
        if run.font.color.type is None:
            return None
        return _to_rgb(run.font.color.rgb)
    except (AttributeError, TypeError, ValueError):
        return None


def _alt_of(shape) -> str:
    c_nv_pr = shape._element.find(".//" + qn("p:cNvPr"))
    if c_nv_pr is None:
        return ""
    return (c_nv_pr.get("descr") or "").strip()


def _shape_name(shape) -> str:
    c_nv_pr = shape._element.find(".//" + qn("p:cNvPr"))
    if c_nv_pr is None:
        return ""
    return (c_nv_pr.get("name") or "").strip()


def _text_frame_metadata(text_frame) -> tuple[list, list]:
    """Read paragraphs and run properties once for contrast and overflow."""
    paras, runs = [], []
    for para in text_frame.paragraphs:
        text = "".join(run.text for run in para.runs).strip()
        if text:
            paras.append((text, para.level or 0))
        for run in para.runs:
            if not run.text.strip():
                continue
            size = run.font.size.pt if run.font.size else None
            runs.append((run.text, size, _run_rgb(run), bool(run.font.bold)))
    return paras, runs


def _text_metadata(shape) -> tuple[list, list]:
    if not getattr(shape, "has_text_frame", False):
        return [], []
    return _text_frame_metadata(shape.text_frame)


def _overflow(shape, paras: list, runs: list,
              geometry: tuple | None) -> tuple[float, float] | None:
    """(needed, available) inches when text clearly no longer fits."""
    if not paras or geometry is None:
        return None
    left, top, right, bottom = geometry[:4]
    box_w, box_h = (right - left) / EMU_PER_IN, (bottom - top) / EMU_PER_IN
    if box_w <= 0.1 or box_h <= 0:
        return None
    sizes = [size for _, size, _, _ in runs if size is not None]
    size = max(sizes) if sizes else DEFAULT_TEXT_PT
    gap = 0.0 if len(paras) == 1 else 6.0
    needed = needed_height_in(paras, size, box_w, para_gap_pt=gap)
    return (needed, box_h) if needed > box_h * OVERFLOW_TOLERANCE else None


def _paint_record(shape):
    """Geometry, kind, opaque/translucent fill and alpha read once per shape."""
    try:
        left, top = shape.left, shape.top
        right, bottom = left + shape.width, top + shape.height
        kind = shape.shape_type
    except (AttributeError, TypeError, ValueError):
        return None
    picture = kind == MSO_SHAPE_TYPE.PICTURE
    fill_rgb, alpha = None, 100000
    if not picture:
        try:
            fill = shape.fill
            if fill.type == MSO_FILL.SOLID:
                srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
                fill_rgb = _to_rgb(fill.fore_color.rgb)
                node = srgb.find(qn("a:alpha")) if srgb is not None else None
                if node is not None:
                    alpha = max(0, min(100000, int(node.get("val", "100000"))))
        except (AttributeError, TypeError, ValueError):
            pass
    return (left, top, right, bottom, kind, picture, fill_rgb, alpha)


def _blend_over(fg, bg, alpha: int) -> tuple[int, int, int]:
    amount = alpha / 100000.0
    return tuple(round(f * amount + b * (1 - amount)) for f, b in zip(fg, bg))


def _backdrop(records, position: int, slide_rgb):
    """Return the painted solid backdrop, or photo uncertainty.

    Translucent solids composite over known solid paint.  If the underlying
    layer is a photo, a scrim cannot make its contrast knowable from XML alone.
    """
    current = records[position]
    if current is None:
        return slide_rgb, False
    left, top, right, bottom = current[:4]
    cx, cy = left + (right - left) / 2, top + (bottom - top) / 2
    color, over_photo = slide_rgb, False
    for record in records[:position]:
        if record is None:
            continue
        left, top, right, bottom, _, picture, fill_rgb, alpha = record
        if not (left <= cx < right and top <= cy < bottom):
            continue
        if picture:
            over_photo = True
            continue
        if fill_rgb is not None and over_photo and alpha >= 60000:
            color, over_photo = fill_rgb, False
        elif fill_rgb is not None and not over_photo:
            color = fill_rgb if alpha >= 99999 else _blend_over(fill_rgb, color, alpha)
    return color, over_photo


# --------------------------------------------------------------------------- #
# the audit
# --------------------------------------------------------------------------- #

def _check_text(shape, runs: list, bg, over_photo: bool, slide: int,
                stats: dict, issues: list, contrast_cache: dict) -> None:
    """Apply the shared contrast and readable-floor checks to text runs."""
    if runs and over_photo:
        issues.append(_issue(
            slide, "info", "contrast-unverifiable",
            "text sits on a picture; contrast cannot be verified "
            "from the file alone", shape))

    for text, size, fg, bold in runs:
        if size is not None:
            stats["min_font_pt"] = (size if stats["min_font_pt"] is None
                                    else min(stats["min_font_pt"], size))
        if size is not None and size < MIN_FONT_PT:
            issues.append(_issue(
                slide, "warning", "text-too-small",
                f"{size:g}pt is below the {MIN_FONT_PT:g}pt readable "
                f"floor", shape, text))
        if over_photo or fg is None or bg is None:
            continue
        key = (fg, bg)
        ratio = contrast_cache.get(key)
        if ratio is None:
            ratio = contrast_ratio(fg, bg)
            contrast_cache[key] = ratio
        stats["lowest_contrast"] = (
            ratio if stats["lowest_contrast"] is None
            else min(stats["lowest_contrast"], ratio))
        large = ((size or 0) >= LARGE_PT
                 or ((size or 0) >= LARGE_BOLD_PT and bold))
        need = MIN_CONTRAST_LARGE if large else MIN_CONTRAST
        if ratio < need:
            issues.append(_issue(
                slide, "error", "low-contrast",
                f"{ratio}:1 contrast, needs {need}:1 for "
                f"{'large' if large else 'normal'} text",
                shape, text))


def _cell_rgb(cell) -> tuple[int, int, int] | None:
    """The cell's own opaque fill, never an assumed table/slide backdrop."""
    try:
        fill = cell.fill
        if fill.type == MSO_FILL.SOLID:
            return _to_rgb(fill.fore_color.rgb)
    except (AttributeError, TypeError, ValueError):
        pass
    return None


def _audit_table(shape, slide: int, stats: dict, issues: list,
                 contrast_cache: dict) -> None:
    for row_idx, row in enumerate(shape.table.rows, 1):
        for col_idx, cell in enumerate(row.cells, 1):
            _, runs = _text_frame_metadata(cell.text_frame)
            if not runs:
                continue
            bg = _cell_rgb(cell)
            where = f"row {row_idx}, column {col_idx}"
            if bg is None:
                issues.append(_issue(
                    slide, "info", "contrast-unverifiable",
                    f"table cell ({where}) has no determinable solid fill; "
                    "contrast cannot be verified from the file alone", shape))
            _check_text(shape, runs, bg, False, slide, stats, issues,
                        contrast_cache)


def _issue(slide: int, severity: str, kind: str, detail: str,
           shape=None, text: str = "") -> dict:
    return {"slide": slide, "severity": severity, "kind": kind,
            "detail": detail, "shape": _shape_name(shape) if shape is not None else "",
            "text": text[:60]}


def audit_deck(path: str | Path) -> dict:
    """Measure a built deck. Returns stats, issues and an overall verdict."""
    prs = Presentation(str(path))
    issues: list[dict] = []
    stats = {
        "slides": len(prs.slides),
        "text_shapes": 0,
        "text_runs": 0,
        "pictures": 0,
        "pictures_with_alt": 0,
        "charts_native": 0,
        "tables": 0,
        "min_font_pt": None,
        "lowest_contrast": None,
    }

    for index, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        records = [_paint_record(shape) for shape in shapes]
        slide_bg = _slide_rgb(slide)
        contrast_cache: dict[tuple, float] = {}
        for position, shape in enumerate(shapes):
            record = records[position]
            kind = record[4] if record is not None else None

            if kind == MSO_SHAPE_TYPE.PICTURE:
                stats["pictures"] += 1
                if _alt_of(shape):
                    stats["pictures_with_alt"] += 1
                else:
                    issues.append(_issue(
                        index, "warning", "picture-without-alt",
                        "picture has no alt text for screen readers", shape))
                continue

            if getattr(shape, "has_chart", False):
                stats["charts_native"] += 1
                if not _alt_of(shape):
                    issues.append(_issue(
                        index, "info", "chart-without-alt",
                        "native chart has no alt text", shape))
                continue

            if getattr(shape, "has_table", False):
                stats["tables"] += 1
                if not _alt_of(shape):
                    issues.append(_issue(
                        index, "info", "table-without-alt",
                        "table has no alt text for screen readers", shape))
                _audit_table(shape, index, stats, issues, contrast_cache)
                continue

            paras, runs = _text_metadata(shape)
            if not runs:
                continue

            stats["text_shapes"] += 1
            stats["text_runs"] += len(runs)
            bg, over_photo = _backdrop(records, position, slide_bg)
            _check_text(shape, runs, bg, over_photo, index, stats, issues,
                        contrast_cache)

            overflow = _overflow(shape, paras, runs, record)
            if overflow is not None:
                needed, available = overflow
                issues.append(_issue(
                    index, "error", "text-overflow",
                    f"text needs ~{needed:.2f}in but the box is "
                    f"{available:.2f}in tall", shape))

    blocking = [i for i in issues if i["severity"] == "error"]
    return {
        "path": str(Path(path).resolve()),
        "ok": not blocking,
        "stats": stats,
        "issues": issues,
        "counts": {sev: sum(1 for i in issues if i["severity"] == sev)
                   for sev in ("error", "warning", "info")},
    }


def audit_themes() -> list[dict]:
    """Contrast of each theme's own palette: the floor every deck inherits."""
    from .theme import THEMES

    rows = []
    for name, theme in THEMES.items():
        rows.append({
            "theme": name,
            "ink_on_bg": contrast_ratio(_hex_rgb(theme.ink), _hex_rgb(theme.bg)),
            "soft_on_bg": contrast_ratio(_hex_rgb(theme.ink_soft),
                                         _hex_rgb(theme.bg)),
            "accent_on_bg": contrast_ratio(_hex_rgb(theme.accent),
                                           _hex_rgb(theme.bg)),
        })
    return rows


def format_report(report: dict) -> str:
    """Human-readable summary of :func:`audit_deck`."""
    s = report["stats"]
    c = report["counts"]
    lines = [
        f"{report['path']}",
        f"  {s['slides']} slides · {s['text_runs']} text runs · "
        f"{s['pictures']} pictures · {s['charts_native']} native charts · "
        f"{s['tables']} tables",
        f"  min font {s['min_font_pt'] or '?'}pt · lowest contrast "
        f"{s['lowest_contrast'] or '?'}:1 · alt text "
        f"{s['pictures_with_alt']}/{s['pictures']}",
        f"  {'PASS' if report['ok'] else 'FAIL'} — "
        f"{c['error']} error(s), {c['warning']} warning(s), {c['info']} note(s)",
    ]
    for issue in report["issues"]:
        if issue["severity"] == "info":
            continue
        where = f"slide {issue['slide']}"
        if issue["shape"]:
            where += f" · {issue['shape']}"
        lines.append(f"    {issue['severity']:<7} {where}: {issue['detail']}"
                     + (f" — “{issue['text']}”" if issue["text"] else ""))
    return "\n".join(lines)
