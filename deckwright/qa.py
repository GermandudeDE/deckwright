"""Composite PowerPoint QA built from the independent saved-file validators."""

from __future__ import annotations

from pathlib import Path

from .audit import audit_deck
from .chart_ooxml import validate_chart_parts
from .content import audit_content
from .ooxml import validate_ooxml


def _counts(issues: list[dict]) -> dict:
    return {severity: sum(1 for issue in issues if issue.get("severity") == severity)
            for severity in ("error", "warning", "info")}


def _tagged(report: dict, source: str) -> list[dict]:
    return [{**issue, "source": source} for issue in report.get("issues", [])]


def validate_deck(path: str | Path, original: str | Path | None = None) -> dict:
    """Validate package structure and saved native-chart XML without rendering."""
    package = validate_ooxml(path, original=original)
    charts = validate_chart_parts(path)
    issues = _tagged(package, "ooxml") + _tagged(charts, "chart")
    return {
        "path": str(Path(path).resolve()),
        "ok": not any(issue.get("severity") == "error" for issue in issues),
        "issues": issues,
        "counts": _counts(issues),
        "stats": {
            "package": package.get("stats", {}),
            "charts": charts.get("stats", {}),
        },
        "checks": {"ooxml": package, "charts": charts},
    }


def qa_deck(path: str | Path, *, original: str | Path | None = None,
            require_notes: bool = False) -> dict:
    """Run structural, chart, accessibility, fit and content QA on a saved deck."""
    validation = validate_deck(path, original=original)
    accessibility = audit_deck(path)
    content = audit_content(path, require_notes=require_notes)
    issues = (validation["issues"] + _tagged(accessibility, "accessibility")
              + _tagged(content, "content"))
    return {
        "path": str(Path(path).resolve()),
        "ok": not any(issue.get("severity") == "error" for issue in issues),
        "issues": issues,
        "counts": _counts(issues),
        "stats": {
            "slides": accessibility.get("stats", {}).get("slides"),
            "package": validation["stats"]["package"],
            "charts": validation["stats"]["charts"],
            "accessibility": accessibility.get("stats", {}),
            "content": content.get("stats", {}),
        },
        "checks": {
            "validation": validation,
            "accessibility": accessibility,
            "content": content,
        },
    }
