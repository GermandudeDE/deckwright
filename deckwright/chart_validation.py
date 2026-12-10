"""Shared, deterministic validation for every Deckwright chart-data form."""

from __future__ import annotations

import math

from .charts import CHART_TYPES, NATIVE_TYPES, ChartError

_MAX_VALUES = 10_000
_MAX_CELLS = 4_096
_MAX_WAFFLE_CELLS = 5_000


def _fail(path: str, message: str):
    exc = ChartError(message)
    exc.validation_path = path
    raise exc


def _sequence(value, path: str, *, minimum=0, maximum=_MAX_VALUES):
    if not isinstance(value, (list, tuple)):
        _fail(path, f"{path} must be a list.")
    if not minimum <= len(value) <= maximum:
        _fail(path, f"{path} must contain {minimum}-{maximum} items; got {len(value)}.")
    return value


def _number(value, path: str) -> float:
    if (isinstance(value, bool) or not isinstance(value, (int, float))
            or not math.isfinite(value)):
        _fail(path, f"{path} must be a finite number.")
    return float(value)


def _values(row: dict, index: int, *, nonnegative=False) -> list[float]:
    path = f"series[{index}].values"
    raw = _sequence(row.get("values"), path, minimum=1)
    out = []
    for j, value in enumerate(raw):
        number = _number(value, f"{path}[{j}]")
        if nonnegative and number < 0:
            _fail(f"{path}[{j}]", f"{path}[{j}] must be zero or positive.")
        out.append(number)
    return out


def _categories(categories, *, required=True) -> list:
    if categories is None:
        if required:
            _fail("categories", "This chart needs 'categories': a list of labels.")
        return []
    result = _sequence(categories, "categories")
    if required and not result:
        _fail("categories", "This chart needs a non-empty 'categories' list.")
    for i, label in enumerate(result):
        if isinstance(label, (dict, list, tuple)) or label is None:
            _fail(f"categories[{i}]", "Category labels must be strings or numbers.")
    return result


def _series(series) -> list[dict]:
    rows = _sequence(series, "series", minimum=1)
    for i, row in enumerate(rows):
        if not isinstance(row, dict):
            _fail(f"series[{i}]", f"series[{i}] must be an object.")
    return rows


def validate_chart_data(chart_type, categories=None, series=None) -> None:
    """Raise ``ChartError`` with a ``validation_path`` for invalid chart data.

    The function never mutates caller input. It is shared by ``add_chart`` and
    the offline spec preflight so build-time and pre-time rules cannot drift.
    """
    if not isinstance(chart_type, str) or chart_type.strip().lower() not in CHART_TYPES:
        _fail("chart_type", f"Unknown chart_type {chart_type!r}. Valid: {', '.join(CHART_TYPES)}.")
    kind = chart_type.strip().lower()
    cats = _categories(categories, required=kind not in (
        "scatter", "scatter_markers", "bubble", "gantt", "heatmap"))
    rows = _series(series)

    if kind in ("scatter", "scatter_markers", "bubble"):
        width = 3 if kind == "bubble" else 2
        for i, row in enumerate(rows):
            path = f"series[{i}].points"
            points = _sequence(row.get("points"), path, minimum=1)
            for j, point in enumerate(points):
                pp = f"{path}[{j}]"
                if not isinstance(point, (list, tuple)) or len(point) != width:
                    _fail(pp, f"{pp} must contain exactly {width} numbers.")
                for k, value in enumerate(point):
                    _number(value, f"{pp}[{k}]")
        return

    if kind == "heatmap":
        path = "series[0].matrix"
        matrix = _sequence(rows[0].get("matrix"), path, minimum=1, maximum=_MAX_CELLS)
        if not isinstance(matrix[0], (list, tuple)) or not matrix[0]:
            _fail(path, "matrix rows must contain at least one cell.")
        cols = len(matrix[0])
        count = 0
        for i, row in enumerate(matrix):
            rp = f"{path}[{i}]"
            if not isinstance(row, (list, tuple)) or len(row) != cols:
                _fail(rp, f"Heatmap matrix rows must all be the same length "
                          f"(row 0 has {cols}). Row {i} has {len(row)}.")
            count += len(row)
            for j, value in enumerate(row):
                if (isinstance(value, bool) or not isinstance(value, (int, float))
                        or not math.isfinite(value)):
                    _fail(f"{rp}[{j}]", f"Heatmap values must be numbers; "
                                       f"{rp}[{j}] has {value!r}.")
        if count > _MAX_CELLS:
            _fail(path, f"heatmap exceeds {_MAX_CELLS} editable cells.")
        for key, expected in (("row_labels", len(matrix)), ("col_labels", cols)):
            labels = rows[0].get(key)
            if labels is not None:
                _sequence(labels, f"series[0].{key}")
                if len(labels) != expected:
                    _fail(f"series[0].{key}", f"series[0].{key} must contain {expected} labels.")
        return

    if kind == "gantt":
        for i, task in enumerate(rows):
            path = f"series[{i}]"
            if "name" not in task or "start" not in task:
                _fail(path, f"{path} needs 'name' and 'start'; 'end' is optional.")
            if not isinstance(task["name"], str) or not task["name"].strip():
                _fail(path + ".name", f"{path}.name must be a non-empty string.")
            start = _number(task["start"], path + ".start")
            end = _number(task.get("end", task["start"] + 1), path + ".end")
            if end < start:
                _fail(path + ".end", f"{path} ends before it starts: "
                                     f"start={start:g}, end={end:g}.")
        return

    if kind in NATIVE_TYPES:
        for i, row in enumerate(rows):
            values = _values(row, i)
            if len(values) != len(cats):
                if kind == "waterfall":
                    _fail(f"series[{i}].values",
                          f"Waterfall needs exactly one category per step: {len(values)} "
                          f"values but {len(cats)} categories.")
                _fail(f"series[{i}].values",
                      f"series[{i}].values must contain one value per category ({len(cats)}).")
        if kind == "pyramid" and len(rows) < 2:
            _fail("series", "Pyramid needs two series with 'values'.")
        return

    values = _values(rows[0], 0, nonnegative=kind in ("treemap", "waffle"))
    if kind == "funnel" and len(cats) < len(values):
        _fail("categories", f"Funnel has {len(values)} values but only {len(cats)} "
                            "categories (one stage label per value).")
    if kind == "treemap":
        total = sum(values)
        if not math.isfinite(total) or total <= 0:
            _fail("series[0].values", "Treemap needs a finite, positive total.")
    if kind == "waffle":
        if len(cats) < len(values):
            _fail("categories", "Waffle needs one label per value.")
        raw_unit = rows[0].get("unit") or 0
        unit = _number(raw_unit, "series[0].unit")
        if unit < 0:
            _fail("series[0].unit", "Waffle unit must be zero or positive.")
        try:
            unit = unit or max(1.0, sum(values) / 100.0)
            cells = sum(max(1, int(round(value / unit))) for value in values)
        except (OverflowError, ValueError, ZeroDivisionError):
            _fail("series[0].unit", "Waffle unit produces an unsafe size.")
        if cells > _MAX_WAFFLE_CELLS:
            _fail("series[0].unit",
                  f"Waffle would create {cells} shapes; increase unit or reduce values "
                  f"to at most {_MAX_WAFFLE_CELLS} squares.")
