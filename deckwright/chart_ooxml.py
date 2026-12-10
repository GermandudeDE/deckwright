"""Read-only validation of saved native-chart OOXML parts in a .pptx package.

Deckwright writes editable PowerPoint charts (``ppt/charts/chartN.xml``).
This module inspects those parts directly, without opening or rewriting the
deck, and reports actionable issues alongside counts and statistics.

Every issue has ``part``, ``severity``, ``kind``, ``detail`` and ``fix`` keys.
The returned report is JSON-serializable and never raises for a bad chart part;
malformed XML, missing parts and unreadable packages become error issues.
"""

from __future__ import annotations

from pathlib import Path
import math
import re
import zipfile
import xml.etree.ElementTree as ET

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"

SUPPORTED_CHARTS = (
    "barChart", "lineChart", "areaChart", "pieChart", "doughnutChart",
    "scatterChart", "bubbleChart", "radarChart", "stockChart",
    "surfaceChart", "ofPieChart",
)
AXIS_TAGS = ("catAx", "valAx", "dateAx", "serAx")
CACHE_TAGS = ("numCache", "numLit", "strCache", "strLit")
VALUE_TAGS = ("val", "xVal", "yVal", "bubbleSize")
_CHART_PART = re.compile(r"ppt/charts/chart[^/]*\.xml$")
_SEVERITIES = ("error", "warning", "info")


def q(tag: str) -> str:
    """Qualify a ``c:`` element name for namespace-aware ElementTree queries."""
    return f"{{{C_NS}}}{tag}"


def _local(tag) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if tag.startswith("{") else tag


def _display(node) -> str:
    name = _local(node.tag)
    return f"c:{name}" if isinstance(node.tag, str) and node.tag.startswith(q("")) else name


def _issue(part: str, severity: str, kind: str, detail: str, fix: str,
           **extra) -> dict:
    row = {"part": part, "severity": severity, "kind": kind,
           "detail": detail, "fix": fix}
    row.update(extra)
    return row


def _xpath(node, parents: dict) -> str:
    """A short, human-readable path such as ``c:ser[0]/c:cat/c:strRef``."""
    steps = []
    current = node
    while current is not None:
        name = _display(current)
        parent = parents.get(current)
        if parent is not None:
            twins = [child for child in parent if child.tag == current.tag]
            if len(twins) > 1:
                name = f"{name}[{twins.index(current)}]"
        steps.append(name)
        current = parent
    return "/".join(reversed(steps))


def _finite(text: str) -> bool:
    try:
        return math.isfinite(float(text))
    except (TypeError, ValueError, OverflowError):
        return False


def _range_point_count(cache, parents: dict) -> int | None:
    """Point count implied by the cache's A1 reference, when readable.

    python-pptx (and Excel) omit ``c:pt`` elements for blank cells while
    keeping ``c:ptCount`` at the full referenced range size. The formula lets
    us distinguish those legitimate gaps from a corrupted point count.
    """
    parent = parents.get(cache)
    while parent is not None and _local(parent.tag) not in ("numRef", "strRef"):
        parent = parents.get(parent)
    if parent is None:
        return None
    formula = parent.find(q("f"))
    text = "".join(formula.itertext()).strip() if formula is not None else ""
    # Drop the sheet name: "Sheet1" itself looks like an A1 cell to a regex.
    text = text.rsplit("!", 1)[-1]
    cells = re.findall(r"\$?([A-Za-z]{1,3})\$?(\d+)", text)
    if not cells:
        return None
    try:
        if len(cells) == 1:
            return 1
        first_col, first_row = cells[0]
        last_col, last_row = cells[1]
        col_span = (_col_number(last_col) - _col_number(first_col) + 1)
        row_span = int(last_row) - int(first_row) + 1
        return col_span * row_span if col_span > 0 and row_span > 0 else None
    except (TypeError, ValueError):
        return None


def _col_number(letters: str) -> int:
    number = 0
    for char in letters.upper():
        number = number * 26 + (ord(char) - ord("A") + 1)
    return number


def _check_caches(root, part: str, parents: dict, issues: list[dict],
                  stats: dict) -> None:
    """Check every cached point array: counts, indexes, and numeric values."""
    for cache in root.iter():
        cache_name = _local(cache.tag)
        if cache_name not in CACHE_TAGS:
            continue
        path = _xpath(cache, parents)
        is_numeric = cache_name in ("numCache", "numLit")
        is_category = "/c:cat/" in path
        if is_numeric:
            stats["numeric_points"] += sum(
                1 for _ in cache.iter(q("pt")))
        elif is_category:
            stats["category_points"] += sum(
                1 for _ in cache.iter(q("pt")))

        pts = cache.findall(q("pt"))
        declared_node = cache.find(q("ptCount"))
        declared = None
        if declared_node is None:
            if pts:
                issues.append(_issue(
                    part, "error", "cache-without-pt-count",
                    f"{path} has {len(pts)} cached points but no c:ptCount.",
                    "Add c:ptCount with the exact number of c:pt children, or "
                    "rebuild the chart with Deckwright."))
        else:
            raw = (declared_node.get("val") or "").strip()
            try:
                declared = int(raw)
            except ValueError:
                issues.append(_issue(
                    part, "error", "invalid-pt-count",
                    f"{path} has a non-integer c:ptCount/@val {raw!r}.",
                    "Set c:ptCount/@val to a non-negative integer matching "
                    "the cached points."))
            else:
                if declared < 0:
                    issues.append(_issue(
                        part, "error", "invalid-pt-count",
                        f"{path} has negative c:ptCount/@val {declared}.",
                        "Set c:ptCount/@val to a non-negative integer."))
                expected = _range_point_count(cache, parents)
                try:
                    blank_gaps_allowed = (
                        expected == declared > len(pts)
                        and all(0 <= int(point.get("idx") or -1) < declared
                                for point in pts)
                    )
                except ValueError:  # malformed indexes are reported below
                    blank_gaps_allowed = False
                if declared != len(pts) and not blank_gaps_allowed:
                    issues.append(_issue(
                        part, "error",
                        "category-cache-count-mismatch" if is_category
                        else "cache-count-mismatch",
                        f"{path} declares c:ptCount={declared} but contains "
                        f"{len(pts)} c:pt elements"
                        + (f" (the workbook range holds {expected})."
                           if expected is not None else "."),
                        f"Set c:ptCount/@val to {expected if expected is not None else len(pts)} "
                        "or restore the missing cached points."))

        seen: set[int] = set()
        for point in pts:
            point_path = _xpath(point, parents)
            raw_index = (point.get("idx") or "").strip()
            try:
                index = int(raw_index)
            except ValueError:
                issues.append(_issue(
                    part, "error", "invalid-point-index",
                    f"{point_path} has a non-integer c:pt/@idx {raw_index!r}.",
                    "Give each cached point a unique, non-negative integer "
                    "c:pt/@idx in sequence."))
                continue
            if index in seen:
                issues.append(_issue(
                    part, "error", "duplicate-point-index",
                    f"{point_path} repeats c:pt/@idx={index}.",
                    "Give each cached point a unique c:pt/@idx (0, 1, 2, ...) "
                    "or delete the duplicate point."))
            seen.add(index)
            if declared is not None and not (0 <= index < declared):
                issues.append(_issue(
                    part, "error", "point-index-out-of-range",
                    f"{point_path} has c:pt/@idx={index} outside "
                    f"0..{max(0, declared - 1)}.",
                    "Move the point to an index below c:ptCount or correct "
                    "c:ptCount."))
            if not is_numeric:
                continue
            value = point.find(q("v"))
            if value is None:
                continue
            text = "".join(value.itertext()).strip()
            if text and not _finite(text):
                issues.append(_issue(
                    part, "error", "nonfinite-cache-value",
                    f"{point_path}/c:v is non-numeric or non-finite "
                    f"({text[:40]!r}).",
                    "Replace it with a finite number (or leave c:v empty for "
                    "a blank cell), then rebuild or resave the chart."))


def _series_value_points(series) -> tuple[int, bool, bool]:
    """(max cached points, has value container, has uncached value reference)."""
    points, has_value, has_ref = 0, False, False
    for name in VALUE_TAGS:
        node = series.find(q(name))
        if node is None:
            continue
        has_value = True
        count = 0
        for element in node.iter():
            if _local(element.tag) in CACHE_TAGS:
                count += len(element.findall(q("pt")))
            elif _local(element.tag) in ("numRef", "strRef"):
                has_ref = True
        points = max(points, count)
    return points, has_value, has_ref


def _validate_part(part: str, data: bytes, issues: list[dict],
                   stats: dict) -> None:
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        issues.append(_issue(
            part, "error", "malformed-chart-xml",
            f"chart XML cannot be parsed: {str(exc)[:180]}.",
            "Repair the XML syntax or regenerate the chart with Deckwright."))
        return
    if root.tag != q("chartSpace"):
        issues.append(_issue(
            part, "error", "invalid-chart-root",
            f"root element is {_display(root)!r}, expected 'c:chartSpace'.",
            "Replace the part with a valid c:chartSpace document or rebuild "
            "the chart."))
        return
    stats["parsed_charts"] += 1
    parents = {child: parent for parent in root.iter() for child in parent}

    chart = root.find(q("chart"))
    if chart is None:
        issues.append(_issue(
            part, "error", "missing-chart-element",
            "c:chartSpace has no c:chart element.",
            "Add the c:chart element with a c:plotArea and native series, or "
            "rebuild the chart."))
        return
    plot = chart.find(q("plotArea"))
    if plot is None:
        issues.append(_issue(
            part, "error", "missing-plot-area",
            "c:chart has no c:plotArea.",
            "Add c:plotArea containing a supported chart element, or rebuild "
            "the chart."))
        return

    native = []
    unsupported = []
    for child in plot:
        name = _local(child.tag)
        if name in SUPPORTED_CHARTS:
            native.append((child, name))
        elif name.endswith("Chart"):
            unsupported.append(name)
    for name in unsupported:
        issues.append(_issue(
            part, "error", "unsupported-chart-type",
            f"c:plotArea contains c:{name}, which this validator does not "
            "support.",
            f"Replace c:{name} with a supported native chart: "
            f"{', '.join(SUPPORTED_CHARTS)}."))
    if not native and not unsupported:
        issues.append(_issue(
            part, "error", "missing-chart-type",
            "c:plotArea contains no supported native chart element.",
            "Add one of: " + ", ".join(SUPPORTED_CHARTS) + "."))

    # Axis IDs: definitions must be unique and every chart reference must bind.
    axis_ids: set[str] = set()
    for axis in plot:
        if _local(axis.tag) not in AXIS_TAGS:
            continue
        stats["axes"] += 1
        for node in axis.findall(q("axId")):
            axis_id = (node.get("val") or "").strip()
            if not axis_id:
                issues.append(_issue(
                    part, "error", "axis-without-id",
                    f"c:{_local(axis.tag)} has a c:axId without @val.",
                    "Give the axis a unique c:axId/@val.",
                    location=_xpath(node, parents)))
                continue
            stats["axis_ids"] += 1
            if axis_id in axis_ids:
                issues.append(_issue(
                    part, "error", "duplicate-axis-id",
                    f"axis id {axis_id} is defined more than once.",
                    "Give each axis a unique c:axId/@val or delete the "
                    "duplicate axis definition.",
                    location=_xpath(node, parents)))
            axis_ids.add(axis_id)
    for chart_node, chart_name in native:
        for node in chart_node.findall(q("axId")):
            axis_id = (node.get("val") or "").strip()
            if not axis_id:
                issues.append(_issue(
                    part, "error", "invalid-axis-reference",
                    f"c:{chart_name} references a c:axId without @val.",
                    "Point the reference at a real axis c:axId/@val.",
                    location=_xpath(node, parents)))
            elif axis_id not in axis_ids:
                issues.append(_issue(
                    part, "error", "missing-axis-reference",
                    f"c:{chart_name} references axis id {axis_id}, which no "
                    "c:catAx/c:valAx/c:dateAx/c:serAx defines.",
                    f"Add an axis with c:axId/@val={axis_id} under c:plotArea "
                    "or remove the stale c:axId from the chart.",
                    location=_xpath(node, parents)))

    # Stacked bar/column data labels cannot be placed outside the stack.
    for chart_node, chart_name in native:
        grouping_node = chart_node.find(q("grouping"))
        grouping = ((grouping_node.get("val") or "").strip().lower()
                    if grouping_node is not None else "")
        if chart_name != "barChart" or grouping not in ("stacked",
                                                        "percentstacked"):
            continue
        for label_pos in chart_node.iter(q("dLblPos")):
            value = (label_pos.get("val") or "").strip()
            if value.lower() == "outend":
                issues.append(_issue(
                    part, "error", "invalid-stacked-label-position",
                    f"stacked bar/column chart uses c:dLblPos/@val={value!r}; "
                    "outEnd is not valid on a stack.",
                    "Use ctr, inEnd or inBase instead of outEnd.",
                    location=_xpath(label_pos, parents)))

    # Cached values: count, index and finiteness checks apply to every cache.
    _check_caches(root, part, parents, issues, stats)

    # Series must exist and carry cached or referenced numeric values.
    part_series = 0
    for chart_node, chart_name in native:
        series_nodes = chart_node.findall(q("ser"))
        part_series += len(series_nodes)
        stats["native_chart_types"] += 1
        stats["chart_types"][chart_name] = (
            stats["chart_types"].get(chart_name, 0) + 1)
        if not series_nodes:
            issues.append(_issue(
                part, "error", "empty-chart-series",
                f"c:{chart_name} has no c:ser elements.",
                "Add at least one native series with cached values (or "
                "c:xVal/c:yVal for scatter and c:bubbleSize for bubble)."))
        for position, series in enumerate(series_nodes):
            stats["series"] += 1
            points, has_value, has_ref = _series_value_points(series)
            if not has_value or (not points and not has_ref):
                stats["empty_series"] += 1
                issues.append(_issue(
                    part, "error", "empty-series",
                    f"series {position} of c:{chart_name} has no numeric "
                    "values to plot.",
                    "Add finite values under c:val (or c:xVal/c:yVal/..."
                    "c:bubbleSize) or delete the empty series.",
                    location=_xpath(series, parents)))

    # Cache-only charts still warn: an editable chart is expected to link an
    # embedded workbook. A missing link is never, by itself, a hard failure.
    has_data = any(_local(node.tag) in CACHE_TAGS or _local(node.tag) == "f"
                   for node in root.iter())
    if has_data and part_series and root.find(q("externalData")) is None:
        stats["charts_without_external_data"] += 1
        issues.append(_issue(
            part, "warning", "missing-external-data",
            "native series carry cached data but c:externalData is absent; "
            "Edit Data may not open an embedded workbook.",
            "Resave the chart with its embedded workbook relationship, or "
            "accept a cache-only chart if no editing is required."))


def validate_chart_parts(path: str | Path) -> dict:
    """Validate all ``ppt/charts/chart*.xml`` parts in a saved deck.

    The deck is opened read-only. Malformed parts produce error issues rather
    than exceptions, so the report is always JSON-serializable.
    """
    target = Path(path)
    stats = {
        "chart_parts": 0,
        "parsed_charts": 0,
        "native_chart_types": 0,
        "series": 0,
        "empty_series": 0,
        "axes": 0,
        "axis_ids": 0,
        "numeric_points": 0,
        "category_points": 0,
        "charts_without_external_data": 0,
        "chart_types": {},
    }
    issues: list[dict] = []
    try:
        with zipfile.ZipFile(str(target)) as archive:
            parts = sorted(
                (name for name in archive.namelist()
                 if _CHART_PART.fullmatch(name)),
                key=lambda name: (len(name), name),
            )
            stats["chart_parts"] = len(parts)
            for part in parts:
                _validate_part(part, archive.read(part), issues, stats)
    except (OSError, zipfile.BadZipFile, RuntimeError) as exc:
        issues.append(_issue(
            "(package)", "error", "unreadable-package",
            f"cannot read chart parts from {target}: {str(exc)[:180]}.",
            "Pass an existing, valid .pptx file built by Deckwright."))

    return {
        "path": str(target.resolve()),
        "ok": not any(issue["severity"] == "error" for issue in issues),
        "issues": issues,
        "counts": {severity: sum(1 for issue in issues
                                 if issue["severity"] == severity)
                   for severity in _SEVERITIES},
        "stats": stats,
    }
