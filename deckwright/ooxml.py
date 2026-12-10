"""Read-only, deterministic validation of an OOXML (.pptx) package.

``validate_ooxml`` inspects the package itself rather than trusting a reader
library: ZIP integrity, XML well-formedness, internal relationship targets,
content-type coverage, slide identity and presentation structure. It never
writes to the package and never resolves external entities or relationships.

The report is JSON-serializable::

    {"ok": bool, "issues": [...], "counts": {...}, "stats": {...}}

Each issue has ``severity`` (error/warning/info), ``code``, ``location``
(a package part or ``package``), an actionable ``detail`` and a ``fix``.
``ok`` is false only when at least one error exists; warnings never block.

When ``original`` is supplied, only presentation-order issues that already
exist in the original are baselined. ZIP, relationship, content-type and
slide-ID failures are always reported, even if the original had them.
"""

from __future__ import annotations

import posixpath
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zipfile import BadZipFile, ZipFile

from lxml import etree

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

CONTENT_TYPES = "[Content_Types].xml"
ROOT_RELS = "_rels/.rels"
PRESENTATION = "ppt/presentation.xml"
PRESENTATION_RELS = "ppt/_rels/presentation.xml.rels"
REQUIRED_PARTS = (CONTENT_TYPES, ROOT_RELS, PRESENTATION)

# ECMA-376 CT_Presentation sequence. Only these known p: children are checked:
# foreign-namespace extensions and unknown future p: children are left alone.
_PRESENTATION_ORDER = (
    "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst",
    "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst",
    "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle",
    "modifyVerifier", "extLst",
)
_RANK = {name: rank for rank, name in enumerate(_PRESENTATION_ORDER)}
_BASELINEABLE = frozenset({"presentation-order"})
_SEVERITIES = ("error", "warning", "info")
_SEVERITY_RANK = {severity: rank for rank, severity in enumerate(_SEVERITIES)}
_WIDESCREEN = 16.0 / 9.0
_SIZE_TOLERANCE = 0.01  # 1% relative: tolerate rounding, flag 4:3 and 16:10


def _issue(severity: str, code: str, location: str, detail: str, fix: str) -> dict:
    return {"severity": severity, "code": code, "location": location,
            "detail": detail, "fix": fix}


def _stats() -> dict:
    return {
        "parts": 0,
        "xml_parts": 0,
        "rels_parts": 0,
        "relationships": 0,
        "external_relationships": 0,
        "slides": 0,
        "slide_parts": 0,
        "content_type_defaults": 0,
        "content_type_overrides": 0,
        "aspect_ratio": None,
        "baselined": 0,
    }


def _finish(issues: list[dict], stats: dict) -> dict:
    issues.sort(key=lambda row: (_SEVERITY_RANK[row["severity"]], row["location"],
                                 row["code"], row["detail"]))
    return {
        "ok": not any(row["severity"] == "error" for row in issues),
        "issues": issues,
        "counts": {severity: sum(row["severity"] == severity for row in issues)
                   for severity in _SEVERITIES},
        "stats": stats,
    }


def _parser() -> etree.XMLParser:
    """An XML parser that cannot fetch DTDs, expand entities or recover errors."""
    return etree.XMLParser(resolve_entities=False, load_dtd=False,
                           no_network=True, huge_tree=False, recover=False,
                           attribute_defaults=False)


def _local(node) -> str:
    if not isinstance(node.tag, str):
        return ""
    return etree.QName(node).localname


def _namespace(node) -> str:
    if not isinstance(node.tag, str):
        return ""
    return etree.QName(node).namespace or ""


def _part_name(name: str) -> str:
    return name.replace("\\", "/").lstrip("/")


def _source_part(rels_part: str) -> str | None:
    """Map a relationship part to the part it describes ('' for the root)."""
    if rels_part == ROOT_RELS:
        return ""
    head, sep, filename = rels_part.rpartition("/")
    if not sep or "/_rels" not in "/" + head or not filename.endswith(".rels"):
        return None
    parent = head.rsplit("/_rels", 1)[0]
    return f"{parent}/{filename[:-5]}"


def _resolve_target(source: str, target: str) -> tuple[str | None, str]:
    """Resolve an internal relationship target to a normalized package part."""
    raw = target.strip()
    if not raw:
        return None, "has an empty Target"
    split = urlsplit(raw)
    path = unquote(split.path)
    if not path:
        return None, f"has no usable Target path ({raw!r})"
    if path.startswith("/"):
        resolved = posixpath.normpath(path.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source), path))
    if resolved in ("", ".", "..") or resolved.startswith("../"):
        return None, f"target {raw!r} escapes the package root from {source or 'package root'!r}"
    return resolved, ""


def _check_parts(zf: ZipFile, names: set[str], bad_member: str | None,
                 issues: list[dict], stats: dict) -> set[str]:
    """Parse all XML/relationship parts once; return the usable roots by name."""
    roots: dict[str, etree._Element] = {}
    for name in sorted(names):
        lower = name.lower()
        if not (lower.endswith(".xml") or lower.endswith(".rels")):
            continue
        if lower.endswith(".rels"):
            stats["rels_parts"] += 1
        else:
            stats["xml_parts"] += 1
        if name == bad_member:
            continue  # already reported by the ZIP integrity check
        try:
            roots[name] = etree.fromstring(zf.read(name), parser=_parser())
        except (etree.XMLSyntaxError, ValueError, TypeError) as exc:
            message = str(exc).strip().splitlines()[0][:200]
            issues.append(_issue(
                "error", "malformed-xml", name,
                f"XML is malformed: {message}",
                f"Repair the XML in {name} or regenerate the deck with Deckwright."))
        except (BadZipFile, OSError, RuntimeError) as exc:
            issues.append(_issue(
                "error", "zip-member", name,
                f"package member cannot be read: {type(exc).__name__}",
                f"Repackage the deck so {name} can be decompressed."))
    return roots


def _check_content_types(root, names: set[str], issues: list[dict],
                         stats: dict) -> None:
    defaults: dict[str, str] = {}
    overrides: set[str] = set()
    for node in root:
        if _namespace(node) != CT_NS:
            continue
        if _local(node) == "Default":
            extension = (node.get("Extension") or "").strip().lower()
            if extension:
                defaults[extension] = (node.get("ContentType") or "").strip().lower()
        elif _local(node) == "Override":
            part = (node.get("PartName") or "").strip().lstrip("/")
            if part:
                overrides.add(part.lower())
    stats["content_type_defaults"] = len(defaults)
    stats["content_type_overrides"] = len(overrides)
    for name in sorted(names):
        if name.lower() == CONTENT_TYPES.lower() or name.lower() in overrides:
            continue
        extension = name.rsplit(".", 1)[-1].lower() if "." in name.rsplit("/", 1)[-1] else ""
        generic = defaults.get(extension, "")
        # A generic application/xml Default is not a valid declaration for a
        # specialized presentation or property part: those need an Override.
        specialized = (name.lower().startswith(("ppt/", "docprops/"))
                       and name.lower().endswith(".xml"))
        if extension in defaults and not (specialized
                                          and generic in ("application/xml", "text/xml")):
            continue
        declared = f'<Override PartName="/{name}" ContentType="..."/>'
        if extension in defaults:
            detail = (f"[Content_Types].xml declares only the generic content type "
                      f"{generic!r} for '/{name}'; a specific Override is required.")
        else:
            detail = (f"[Content_Types].xml has no Default for extension {extension!r} "
                      f"and no Override for '/{name}'.")
            if name.endswith(".xml"):
                declared = f'<Default Extension="xml" ContentType="application/xml"/> or {declared}'
            else:
                declared = f'<Default Extension="{extension}" ContentType="..."/>'
        issues.append(_issue(
            "error", "content-type", name, detail,
            f"Add {declared} to [Content_Types].xml, or rebuild the package."))


def _check_relationships(roots: dict[str, etree._Element], names: set[str],
                         issues: list[dict], stats: dict) -> dict[str, dict[str, str | None]]:
    """Return {rels part: {relationship id: resolved target or None}}."""
    by_id: dict[str, dict[str, str | None]] = {}
    for rels_part in sorted(name for name in roots if name.lower().endswith(".rels")):
        source = _source_part(rels_part)
        ids: dict[str, str | None] = {}
        by_id[rels_part] = ids
        for node in roots[rels_part]:
            if _namespace(node) != REL_NS or _local(node) != "Relationship":
                continue
            stats["relationships"] += 1
            rid = (node.get("Id") or "").strip()
            mode = (node.get("TargetMode") or "").strip().lower()
            if mode == "external":
                stats["external_relationships"] += 1
                continue
            target = node.get("Target") or ""
            resolved, reason = _resolve_target(source or "", target)
            label = f"Relationship {rid or '(no Id)'} in {rels_part}"
            where = f"{rels_part}#{rid}" if rid else rels_part
            if resolved is None:
                issues.append(_issue(
                    "error", "relationship-target", where,
                    f"{label} {reason}.",
                    f"Give the relationship a valid in-package Target or set "
                    f"TargetMode=\"External\" if it is an outside resource."))
            elif resolved not in names:
                issues.append(_issue(
                    "error", "relationship-target", where,
                    f"{label} points to missing part '{resolved}' "
                    f"(from {source or 'the package root'}).",
                    f"Restore '{resolved}' in the package or remove/repoint the "
                    f"relationship in {rels_part}."))
            elif rid:
                ids[rid] = resolved
        if source is None:
            issues.append(_issue(
                "error", "relationship-part", rels_part,
                "relationship part is not in a '<folder>/_rels/' directory; "
                "its internal targets cannot be resolved safely.",
                f"Move the file to the _rels directory of its source part."))
    return by_id


def _check_order(root, issues: list[dict]) -> None:
    children = [child for child in root if isinstance(child.tag, str)]
    ranked: list[tuple[int, str]] = []
    for child in children:
        if _namespace(child) == P_NS and _local(child) in _RANK:
            name = _local(child)
            ranked.append((_RANK[name], "p:" + name))
    for (first_rank, first), (second_rank, second) in zip(ranked, ranked[1:]):
        if second_rank < first_rank:
            issues.append(_issue(
                "error", "presentation-order", PRESENTATION,
                f"{second} appears before {first}; OOXML requires {first} before {second}.",
                f"Move {second} after {first} in <p:presentation>."))

    # p14:sectionLst is a legitimate extension: allow it after defaultTextStyle
    # and before extLst, but not somewhere that would break strict readers.
    defaults = [i for i, child in enumerate(children)
                if _namespace(child) == P_NS and _local(child) == "defaultTextStyle"]
    extensions = [i for i, child in enumerate(children)
                  if _namespace(child) == P_NS and _local(child) == "extLst"]
    for position, child in enumerate(children):
        if _namespace(child) != P14_NS or _local(child) != "sectionLst":
            continue
        if defaults and position < min(defaults):
            issues.append(_issue(
                "error", "presentation-order", PRESENTATION,
                "p14:sectionLst appears before p:defaultTextStyle.",
                "Move p14:sectionLst after p:defaultTextStyle in <p:presentation>."))
        if extensions and position > max(extensions):
            issues.append(_issue(
                "error", "presentation-order", PRESENTATION,
                "p14:sectionLst appears after p:extLst.",
                "Move p14:sectionLst before p:extLst in <p:presentation>."))


def _check_slide_size(root, issues: list[dict], stats: dict) -> None:
    size = next((child for child in root
                 if _namespace(child) == P_NS and _local(child) == "sldSz"), None)
    if size is None:
        issues.append(_issue(
            "warning", "slide-size", PRESENTATION,
            "presentation has no p:sldSz element, so its aspect ratio is unknown.",
            "Add <p:sldSz cx=\"12192000\" cy=\"6858000\"/> to the presentation."))
        return
    try:
        cx, cy = int(size.get("cx") or ""), int(size.get("cy") or "")
    except (TypeError, ValueError):
        issues.append(_issue(
            "warning", "slide-size", PRESENTATION,
            "p:sldSz has missing or non-numeric cx/cy attributes.",
            "Set p:sldSz/@cx and @cy to numeric EMU values (16:9: 12192000 x 6858000)."))
        return
    if cy <= 0:
        issues.append(_issue(
            "warning", "slide-size", PRESENTATION,
            f"p:sldSz has a non-positive height (cy={cy}).",
            "Set p:sldSz/@cy to a positive EMU value."))
        return
    ratio = cx / cy
    stats["aspect_ratio"] = round(ratio, 4)
    if abs(ratio - _WIDESCREEN) > _WIDESCREEN * _SIZE_TOLERANCE:
        issues.append(_issue(
            "warning", "slide-size", PRESENTATION,
            f"slide size {cx}x{cy} EMU is about {ratio:.2f}:1, not 16:9.",
            "Set p:sldSz/@cx and @cy to a 16:9 ratio (e.g. 12192000 x 6858000)."))


def _check_slides(root, by_id: dict[str, dict[str, str | None]], names: set[str],
                  issues: list[dict], stats: dict) -> None:
    if root is None:
        return
    lists = [child for child in root
             if _namespace(child) == P_NS and _local(child) == "sldIdLst"]
    entries: list[tuple[str, str, int]] = []
    for sld_list in lists:
        for child in sld_list:
            if _namespace(child) == P_NS and _local(child) == "sldId":
                entries.append((child.get("id") or "",
                                child.get("{%s}id" % R_NS) or "", len(entries) + 1))
    stats["slides"] = len(entries)

    first_seen: dict[str, int] = {}
    for slide_id, rid, position in entries:
        if slide_id in first_seen:
            issues.append(_issue(
                "error", "duplicate-slide-id", PRESENTATION,
                f"p:sldId at position {position} repeats id {slide_id!r} "
                f"already used at position {first_seen[slide_id]}.",
                f"Give the second p:sldId a unique id (>= 256) or remove the duplicate."))
        else:
            first_seen[slide_id] = position

    presentation_ids = by_id.get(PRESENTATION_RELS, {})
    referenced: set[str] = set()
    for slide_id, rid, position in entries:
        if not rid:
            issues.append(_issue(
                "error", "slide-relationship", PRESENTATION,
                f"p:sldId at position {position} (id {slide_id!r}) has no r:id attribute.",
                f"Add a slide relationship in {PRESENTATION_RELS} and set r:id on the p:sldId."))
            continue
        if rid not in presentation_ids:
            issues.append(_issue(
                "error", "slide-relationship", PRESENTATION_RELS,
                f"p:sldId at position {position} references relationship {rid!r}, "
                f"which is not defined in {PRESENTATION_RELS}.",
                f"Add relationship {rid} targeting the slide part, or correct the r:id."))
            continue
        target = presentation_ids[rid]
        if target is None:
            continue  # the missing target is already an error
        if not (target.startswith("ppt/slides/") and target.endswith(".xml")
                and "/_rels/" not in target):
            issues.append(_issue(
                "error", "slide-relationship", PRESENTATION_RELS,
                f"slide relationship {rid!r} targets '{target}', which is not a slide part.",
                f"Point {rid} at a part under ppt/slides/ (e.g. ppt/slides/slide1.xml)."))
            continue
        referenced.add(target)

    slide_parts = sorted(name for name in names
                         if name.startswith("ppt/slides/") and name.endswith(".xml")
                         and "/_rels/" not in name)
    stats["slide_parts"] = len(slide_parts)
    for name in slide_parts:
        if name not in referenced:
            issues.append(_issue(
                "warning", "orphan-slide", name,
                "slide part is not referenced by any p:sldId in the presentation.",
                "Remove the unused slide part (and its .rels), or add a p:sldId "
                "referencing its relationship."))


def _baseline(original: str | Path) -> set[tuple[str, str, str]]:
    try:
        report = validate_ooxml(original)
    except Exception:
        return set()
    return {(row["code"], row["location"], row["detail"])
            for row in report["issues"] if row["code"] in _BASELINEABLE}


def validate_ooxml(path: str | Path, original: str | Path | None = None) -> dict:
    """Validate a .pptx package without modifying it.

    ``original``, when given, suppresses presentation-order issues that are
    already present in that baseline package. All structural failures (ZIP,
    relationships, content types, slide IDs) remain visible.
    """
    issues: list[dict] = []
    stats = _stats()
    try:
        archive = ZipFile(str(path), "r")
    except (OSError, BadZipFile, ValueError) as exc:
        issues.append(_issue(
            "error", "zip", "package",
            f"cannot open the package: {type(exc).__name__}: {exc}",
            "Provide a valid .pptx file or rebuild the deck with Deckwright."))
        return _finish(issues, stats)

    with archive:
        try:
            bad_member = archive.testzip()
        except (OSError, BadZipFile, RuntimeError, ValueError) as exc:
            bad_member = None
            issues.append(_issue(
                "error", "zip", "package",
                f"ZIP integrity check failed: {type(exc).__name__}: {exc}",
                "Repackage the deck; the ZIP container is damaged."))
        else:
            if bad_member:
                issues.append(_issue(
                    "error", "zip", _part_name(bad_member),
                    "ZIP CRC check failed for this member.",
                    "Repackage or restore this member; its stored bytes are corrupt."))

        infos = sorted((info for info in archive.infolist() if not info.is_dir()),
                       key=lambda info: info.filename)
        names = {_part_name(info.filename) for info in infos}
        stats["parts"] = len(names)
        for required in REQUIRED_PARTS:
            if required not in names:
                issues.append(_issue(
                    "error", "required-part", required,
                    "required OOXML package part is missing.",
                    f"Rebuild the deck so it contains {required}."))

        roots = _check_parts(archive, names, bad_member, issues, stats)
        if CONTENT_TYPES in roots:
            _check_content_types(roots[CONTENT_TYPES], names, issues, stats)
        by_id = _check_relationships(roots, names, issues, stats)
        presentation = roots.get(PRESENTATION)
        if presentation is not None:
            _check_order(presentation, issues)
            _check_slide_size(presentation, issues, stats)
        _check_slides(presentation, by_id, names, issues, stats)

    if original is not None:
        baseline = _baseline(original)
        before = len(issues)
        issues = [row for row in issues
                  if row["code"] not in _BASELINEABLE
                  or (row["code"], row["location"], row["detail"]) not in baseline]
        stats["baselined"] = before - len(issues)
    return _finish(issues, stats)
