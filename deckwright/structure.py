"""Real slide-layout and section semantics for Deckwright decks.

Deckwright still draws every visible object itself.  These helpers only give
the resulting slides meaningful PowerPoint layouts and native section
metadata: cloned layout placeholders are removed immediately, so geometry,
text and visual output stay exactly as the builder authored them.
"""

from __future__ import annotations

import uuid
from collections.abc import Mapping

from lxml import etree
from pptx.oxml.ns import qn

P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
OPENING_SECTION = "Opening"

# Semantic frame -> the Deckwright name given to an existing stock layout.
LAYOUT_NAMES = {
    "title": "Deckwright Title",
    "section": "Deckwright Section",
    "content": "Deckwright Content",
    "chart": "Deckwright Chart",
    "table": "Deckwright Table",
    "image": "Deckwright Image",
}

# Stock layout (name, default index) reused for each semantic frame.  The
# stock layouts already carry the right master relationships in python-pptx's
# default template; only their cSld/@name is changed.
STOCK_LAYOUTS = {
    "title": ("Title Slide", 0),
    "section": ("Section Header", 2),
    "content": ("Title Only", 5),
    "chart": ("Title and Content", 1),
    "table": ("Two Content", 3),
    "image": ("Picture with Caption", 8),
}

# Deckwright archetypes -> final layout name.  This is the public frame map.
FRAME_LAYOUTS = {
    "title": LAYOUT_NAMES["title"],
    "end": LAYOUT_NAMES["title"],
    "quote": LAYOUT_NAMES["title"],
    "cover": LAYOUT_NAMES["title"],
    "section": LAYOUT_NAMES["section"],
    "section_divider": LAYOUT_NAMES["section"],
    "divider": LAYOUT_NAMES["section"],
    "content": LAYOUT_NAMES["content"],
    "title_only": LAYOUT_NAMES["content"],
    "bullets": LAYOUT_NAMES["content"],
    "cards": LAYOUT_NAMES["content"],
    "comparison": LAYOUT_NAMES["content"],
    "process": LAYOUT_NAMES["content"],
    "timeline": LAYOUT_NAMES["content"],
    "kpi": LAYOUT_NAMES["content"],
    "map": LAYOUT_NAMES["content"],
    "chart": LAYOUT_NAMES["chart"],
    "table": LAYOUT_NAMES["table"],
    "split": LAYOUT_NAMES["image"],
    "gallery": LAYOUT_NAMES["image"],
    "image_full": LAYOUT_NAMES["image"],
    "image": LAYOUT_NAMES["image"],
    "picture": LAYOUT_NAMES["image"],
}
FRAME_TO_LAYOUT = FRAME_LAYOUTS

_LAYOUT_KEY_BY_NAME = {name: key for key, name in LAYOUT_NAMES.items()}
_SECTION_FRAME_KEYS = {"section"}


def _frame_key(frame) -> str:
    """Normalize a frame hint (string, mapping or object) to a layout key."""
    if frame is None:
        return "content"
    if isinstance(frame, Mapping):
        for key in ("frame", "layout", "archetype", "type", "name"):
            if key in frame:
                return _frame_key(frame[key])
        return "content"
    value = None
    for attr in ("frame", "archetype", "layout", "name"):
        value = getattr(frame, attr, None)
        if value:
            break
    raw = str(value if value is not None else frame).strip().lower()
    raw = raw.replace("-", "_").replace(" ", "_")
    if raw in FRAME_LAYOUTS:
        return _LAYOUT_KEY_BY_NAME[FRAME_LAYOUTS[raw]]
    if raw in _LAYOUT_KEY_BY_NAME:
        return _LAYOUT_KEY_BY_NAME[raw]
    return "content"


def configure_layouts(prs):
    """Rename the stock layouts once; return ``{frame_key: layout}``.

    The operation is idempotent: an already renamed deck is matched by its
    Deckwright name rather than renamed twice or duplicated.
    """
    layouts = list(prs.slide_layouts)
    configured = {}
    used = set()
    for key, desired in LAYOUT_NAMES.items():
        stock_name, index = STOCK_LAYOUTS[key]
        match = next((layout for layout in layouts
                      if id(layout) not in used and layout.name == stock_name), None)
        if match is None:
            match = next((layout for layout in layouts
                          if id(layout) not in used and layout.name == desired), None)
        if match is None and index < len(layouts) and id(layouts[index]) not in used:
            match = layouts[index]
        if match is None:  # pragma: no cover - only for non-standard templates
            continue
        match._element.find(qn("p:cSld")).set("name", desired)
        configured[key] = match
        used.add(id(match))
    return configured


def _ensure_layouts(prs) -> None:
    names = {layout.name for layout in prs.slide_layouts}
    if not set(LAYOUT_NAMES.values()).issubset(names):
        configure_layouts(prs)


def layout_for_frame(prs, frame):
    """Return the configured layout for *frame* (archetype or frame name)."""
    _ensure_layouts(prs)
    wanted = FRAME_LAYOUTS.get(_frame_key(frame), LAYOUT_NAMES["content"])
    for layout in prs.slide_layouts:
        if layout.name == wanted:
            return layout
    configure_layouts(prs)  # pragma: no cover - recovery for altered templates
    for layout in prs.slide_layouts:
        if layout.name == wanted:
            return layout
    raise RuntimeError(f"No Deckwright layout named {wanted!r}")  # pragma: no cover


def remove_placeholders(slide) -> int:
    """Remove placeholders cloned from the layout; return the removal count."""
    tree = slide.shapes._spTree
    removed = 0
    for shape in list(slide.shapes):
        element = shape._element
        if element.find(".//" + qn("p:ph")) is not None:
            tree.remove(element)
            removed += 1
    return removed


def add_structured_slide(prs, frame="content"):
    """Add a slide on the mapped layout with no cloned placeholder shapes.

    All visible geometry is still owned by Deckwright; the layout relationship
    only supplies PowerPoint's semantic frame (and outline/navigation names).
    """
    slide = prs.slides.add_slide(layout_for_frame(prs, frame))
    remove_placeholders(slide)
    return slide


def _section_tag(local: str) -> str:
    return f"{{{P14_NS}}}{local}"


def _guid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def _clean_name(name, fallback: str) -> str:
    value = str(name).strip() if name is not None else ""
    return value or fallback


def _title_of(slide) -> str:
    for shape in slide.shapes:
        if shape.name == "Deckwright Title" and getattr(shape, "has_text_frame", False):
            text = shape.text_frame.text.strip()
            if text:
                return text
    return ""


class SectionTracker:
    """Collect section starts and write native ``p14:sectionLst`` on save.

    Slides before the first divider fall into an implicit ``Opening`` section.
    A divider slide starts a section named after its title and belongs to that
    section.  Without a divider (or an explicit request) no section list is
    emitted at all.
    """

    def __init__(self, prs, opening_name: str = OPENING_SECTION,
                 requested: bool = False):
        self.prs = prs
        self.opening_name = opening_name
        self._requested = bool(requested)
        self._starts: list[dict] = []
        self._last_slide_id: int | None = None
        self._opening_guid: str | None = None

    @property
    def requested(self) -> bool:
        return self._requested

    def request(self):
        """Explicitly ask for sections even in a deck without dividers."""
        self._requested = True
        return self

    def track(self, slide, frame=None, name=None) -> None:
        """Record a slide; a ``section`` frame starts a named section there."""
        self._last_slide_id = int(slide.slide_id)
        if _frame_key(frame) in _SECTION_FRAME_KEYS:
            title = _clean_name(name or _title_of(slide),
                                f"Section {len(self._starts) + 1}")
            self._start(self._last_slide_id, title)

    def add_section(self, name, slide=None) -> int | None:
        """Explicitly start a section, optionally at *slide*."""
        self._requested = True
        if slide is not None:
            slide_id = int(slide.slide_id)
        else:
            slide_id = self._last_slide_id
            if slide_id is None:
                slides = list(self.prs.slides)
                slide_id = int(slides[-1].slide_id) if slides else None
        if slide_id is not None:
            self._start(slide_id, name)
        return slide_id

    def _start(self, slide_id: int, name) -> None:
        title = _clean_name(name, f"Section {len(self._starts) + 1}")
        for start in self._starts:
            if start["slide_id"] == slide_id:
                start["name"] = title
                return
        self._starts.append({"slide_id": slide_id, "name": title,
                             "guid": _guid()})

    def _plan(self) -> list[dict]:
        ids = [int(slide.slide_id) for slide in self.prs.slides]
        if not ids:
            return []
        starts = []
        for start in self._starts:
            if start["slide_id"] in ids:
                starts.append((ids.index(start["slide_id"]), start))
        starts.sort(key=lambda item: item[0])
        # Duplicate starts on one slide are resolved by _start(); keep the
        # first boundary at each position so section ranges never overlap.
        ordered = []
        for index, start in starts:
            if not ordered or index > ordered[-1][0]:
                ordered.append((index, start))
        if self._opening_guid is None:
            self._opening_guid = _guid()

        plan: list[dict] = []
        if ordered and ordered[0][0] > 0:
            plan.append({"name": self.opening_name,
                         "guid": self._opening_guid,
                         "ids": ids[:ordered[0][0]]})
        for position, (index, start) in enumerate(ordered):
            end = ordered[position + 1][0] if position + 1 < len(ordered) else len(ids)
            plan.append({"name": start["name"], "guid": start["guid"],
                         "ids": ids[index:end]})
        if not plan and self._requested:
            plan.append({"name": self.opening_name,
                         "guid": self._opening_guid, "ids": ids})
        return [section for section in plan if section["ids"]]

    @staticmethod
    def _remove_section_ext(root) -> None:
        ext_lst = root.find(qn("p:extLst"))
        if ext_lst is None:
            return
        for ext in list(ext_lst.findall(qn("p:ext"))):
            if ext.get("uri") == SECTION_EXT_URI:
                ext_lst.remove(ext)
        if len(ext_lst) == 0:
            root.remove(ext_lst)

    def finalize(self):
        """Write (or refresh) the section extension; return its sectionLst."""
        root = self.prs.part._element
        self._remove_section_ext(root)
        plan = self._plan()
        if not plan:
            return None

        ext_lst = root.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(root, qn("p:extLst"))
        else:
            # extLst must be the last child of p:presentation.
            root.remove(ext_lst)
            root.append(ext_lst)
        ext = etree.SubElement(ext_lst, qn("p:ext"))
        ext.set("uri", SECTION_EXT_URI)
        section_lst = etree.SubElement(ext, _section_tag("sectionLst"),
                                       nsmap={"p14": P14_NS})
        for section in plan:
            node = etree.SubElement(section_lst, _section_tag("section"))
            node.set("name", section["name"])
            node.set("id", section["guid"])
            ids = etree.SubElement(node, _section_tag("sldIdLst"))
            for slide_id in section["ids"]:
                etree.SubElement(ids, _section_tag("sldId")).set("id", str(slide_id))
        return section_lst


# A readable alias for callers that prefer "manager" terminology.
SectionManager = SectionTracker
