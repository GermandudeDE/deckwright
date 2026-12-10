"""Editorial, narrative and data concept layouts for Deckwright.

Every concept returns a :class:`~deckwright.visual_ir.LayoutPlan`: ordinary
text roles stay in ``regions`` for the compiler, while roles that need native
content (comparison panels, charts, transcript lines, cards, connectors) are
drawn here and their final PowerPoint shape names are recorded in ``names``.

Geometry is always bounded to the slide, input data is never mutated, and all
variation is derived from the caller's ``seed`` with a stable hash (no globals,
no wall clock, no Python hash randomization).
"""

from __future__ import annotations

import copy
import hashlib
import inspect
import difflib
import math
import re
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .charts import NATIVE_TYPES, add_chart
from .fit import CHAR_W_EM, _wrapped_lines, fit_size, needed_height_in
from .audit import contrast_ratio
from .builder import DeckBuilder
from .visual_ir import LayoutPlan, Rect

CONCEPTS = (
    "editorial_redline",
    "data_spotlight",
    "newspaper_pastiche",
    "meta_infographic",
    "terminal_transcript",
    "negative_space",
    "narrative_transit",
    "periodic_taxonomy",
)

W_FALLBACK, H_FALLBACK = 13.333, 7.5
M = 0.62
CW_FALLBACK = W_FALLBACK - 2 * M


# --------------------------------------------------------------------------- #
# Small, deterministic primitives
# --------------------------------------------------------------------------- #
def _slide_size(slide):
    """Slide width/height in inches, read from the owning presentation."""
    width = height = None
    try:
        presentation = slide.part.package.presentation_part.presentation
        width, height = presentation.slide_width, presentation.slide_height
    except (AttributeError, TypeError, ValueError):
        pass
    try:
        w = float(width) / 914400.0 if width is not None else W_FALLBACK
        h = float(height) / 914400.0 if height is not None else H_FALLBACK
    except (TypeError, ValueError):
        w, h = W_FALLBACK, H_FALLBACK
    if not (5.0 <= w <= 30.0 and 3.0 <= h <= 20.0):
        w, h = W_FALLBACK, H_FALLBACK
    return round(w, 3), round(h, 3)


def _bbox(W, H, x, y, w, h, min_w=0.05, min_h=0.035):
    """Clamp an (x, y, w, h) box entirely inside the slide."""
    try:
        x, y, w, h = (float(x), float(y), float(w), float(h))
    except (TypeError, ValueError):
        x, y, w, h = (0.0, 0.0, 0.0, 0.0)
    if not all(math.isfinite(v) for v in (x, y, w, h)):
        x, y, w, h = (0.0, 0.0, 0.0, 0.0)
    x = min(max(x, 0.0), max(0.0, W - min_w))
    y = min(max(y, 0.0), max(0.0, H - min_h))
    w = min(max(w, min_w), max(min_w, W - x))
    h = min(max(h, min_h), max(min_h, H - y))
    return (round(x, 4), round(y, 4), round(w, 4), round(h, 4))


def _rect_obj(x, y, w, h):
    """Build Rect across the plausible field names of the shared IR."""
    attempts = (
        lambda: Rect(x=x, y=y, w=w, h=h),
        lambda: Rect(x=x, y=y, width=w, height=h),
        lambda: Rect(left=x, top=y, width=w, height=h),
        lambda: Rect(x, y, w, h),
    )
    errors = []
    for make in attempts:
        try:
            return make()
        except (TypeError, ValueError) as exc:
            errors.append(str(exc))
    raise TypeError(f"cannot construct Rect: {errors[-1] if errors else 'unknown'}")


def _make_plan(concept, regions, names, metadata, seed):
    """Build LayoutPlan across compatible dataclass signatures."""
    attempts = (
        lambda: LayoutPlan(regions=regions, names=names, metadata=metadata,
                           concept=concept, seed=seed),
        lambda: LayoutPlan(regions=regions, names=names, metadata=metadata,
                           concept_name=concept, seed=seed),
        lambda: LayoutPlan(regions=regions, names=names, metadata=metadata,
                           concept=concept),
        lambda: LayoutPlan(regions=regions, names=names, metadata=metadata),
    )
    errors = []
    for make in attempts:
        try:
            return make()
        except TypeError as exc:
            errors.append(str(exc))
    try:
        params = inspect.signature(LayoutPlan).parameters
        supplied = {}
        for key, param in params.items():
            if key == "regions":
                supplied[key] = regions
            elif key == "names":
                supplied[key] = names
            elif key in ("metadata", "meta", "hints"):
                supplied[key] = metadata
            elif key in ("concept", "concept_name", "name", "layout"):
                supplied[key] = concept
            elif key == "seed":
                supplied[key] = seed
            elif param.default is inspect.Parameter.empty:
                supplied[key] = ""
        return LayoutPlan(**supplied)
    except Exception:
        pass
    try:
        return LayoutPlan(regions, names, metadata)
    except TypeError:
        raise TypeError(f"cannot construct LayoutPlan: {errors[-1] if errors else 'unknown'}")


def _seed_floats(seed, concept, count=8):
    digest = hashlib.sha256(f"{concept}|{seed}".encode("utf-8")).digest()
    if not digest:
        return [0.5] * count
    return [round((digest[i % len(digest)] * 7 + digest[(i * 3 + 1) % len(digest)]) % 997 / 997.0, 4)
            for i in range(count)]


def _s(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    try:
        return str(value)
    except Exception:
        return ""


def _has(value):
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    if isinstance(value, (list, tuple, dict)):
        return bool(value)
    return True


def _items(value):
    """Normalize lists of strings/dicts into fresh dicts."""
    if value is None:
        return []
    if isinstance(value, dict):
        if "items" in value or "lines" in value or "columns" in value:
            return _items(value.get("items", value.get("lines", value.get("columns"))))
        return [copy.deepcopy(dict(value))]
    if isinstance(value, (list, tuple)):
        result = []
        for entry in value:
            if isinstance(entry, dict):
                result.append(copy.deepcopy(dict(entry)))
            else:
                text = _s(entry)
                result.append({"label": text, "text": text})
        return result
    text = _s(value)
    return [{"label": text, "text": text}] if text else []


def _roles_map(roles):
    if isinstance(roles, dict):
        return {_s(k): copy.deepcopy(v) for k, v in roles.items()}
    if isinstance(roles, (list, tuple)):
        out = {}
        for entry in roles:
            if isinstance(entry, dict):
                key = _s(entry.get("role") or entry.get("name") or entry.get("key"))
                if key:
                    out[key] = copy.deepcopy(entry.get("text", entry.get("value", entry)))
        return out
    return {}


_ROLE_ALIASES = {
    "kicker": "eyebrow", "eyebrow": "kicker",
    "title": "headline", "headline": "title",
    "subtitle": "subhead", "subhead": "subtitle",
    "callout": "proof", "proof": "callout",
    "annotations": "annotation", "annotation": "annotations",
}


def _role_key(roles, *names):
    for name in names:
        if name in roles:
            return name
    return ""


def _role_value(roles, *names):
    key = _role_key(roles, *names)
    return roles[key] if key else None


def _role_aliases(roles, role):
    alias = _ROLE_ALIASES.get(role)
    return (alias,) if alias and alias in roles else ()


def _hex_token(theme, token, default="accent"):
    hexes = theme.hexes()
    if isinstance(token, str) and token.startswith("#"):
        return token.upper()
    value = hexes.get(token)
    if isinstance(value, str) and value.startswith("#"):
        return value.upper()
    value = hexes.get(default)
    return value.upper() if isinstance(value, str) and value.startswith("#") else "#777777"


def _color(theme, token, default="accent"):
    if isinstance(token, str) and token.startswith("#"):
        try:
            return RGBColor.from_string(token.lstrip("#").upper())
        except Exception:
            pass
    try:
        if token in theme.hexes():
            return theme.c(token)
        return theme.c(default)
    except Exception:
        return theme.c("accent")


def _blend(theme, token_a, token_b, frac=0.55):
    a = _hex_token(theme, token_a)
    b = _hex_token(theme, token_b)
    frac = min(max(float(frac), 0.0), 1.0)
    channels = []
    for i in (1, 3, 5):
        va = int(a[i:i + 2], 16)
        vb = int(b[i:i + 2], 16)
        channels.append(int(round(va * (1 - frac) + vb * frac)))
    return RGBColor(*channels)


def _is_dark(hex_color):
    h = _s(hex_color).lstrip("#")
    if len(h) != 6:
        return False
    try:
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 128



def _best_text_on(theme, fill_token):
    """Return the highest-contrast theme text color for a solid fill."""
    value = _hex_token(theme, fill_token).lstrip("#")
    background = tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))
    for token in ("bg", "ink"):
        candidate = theme.c(token)
        rgb_value = tuple(int(str(candidate)[i:i + 2], 16) for i in (0, 2, 4))
        if contrast_ratio(rgb_value, background) >= 4.5:
            return candidate
    return RGBColor(0, 0, 0) if contrast_ratio((0, 0, 0), background) >= 4.5 else RGBColor(255, 255, 255)

# --------------------------------------------------------------------------- #
# Native PowerPoint drawing helpers
# --------------------------------------------------------------------------- #
def _segments(parts, size, color, bold, font):
    """Normalize text into runs, preserving semantic rich-text marks."""
    plain = {"strike": False, "underline": False, "italic": False}
    if parts is None:
        parts = ""
    if isinstance(parts, (str, int, float)):
        return [{"text": _s(parts), "color": color, "bold": bold, "size": size,
                 "font": font, "break": False, **plain}]
    segments = []
    for i, entry in enumerate(parts if isinstance(parts, (list, tuple)) else (parts,)):
        if isinstance(entry, dict):
            segments.append({
                "text": _s(entry.get("text", entry.get("label", ""))),
                "color": entry.get("color") or color,
                "bold": entry.get("bold", bold),
                "size": entry.get("size") or size,
                "font": entry.get("font") or font,
                "break": bool(entry.get("break", entry.get("newline", i > 0))),
                "strike": bool(entry.get("strike", entry.get("strikethrough", False))),
                "underline": bool(entry.get("underline", entry.get("u", False))),
                "italic": bool(entry.get("italic", False)),
            })
        else:
            segments.append({"text": _s(entry), "color": color, "bold": bold,
                             "size": size, "font": font, "break": False, **plain})
    return segments


def _text(slide, box, parts, *, size=14, color=None, bold=False, font=None,
          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name="", language="en-US",
          pad_x=0.06, pad_y=0.035):
    x, y, w, h = box
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shape.name = name
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(pad_x)
    tf.margin_top = tf.margin_bottom = Inches(pad_y)
    tf.vertical_anchor = anchor
    paragraph = tf.paragraphs[0]
    paragraph.alignment = align
    first = True
    for seg in _segments(parts, size, color, bold, font):
        if not first and seg["break"]:
            paragraph = tf.add_paragraph()
            paragraph.alignment = align
        first = False
        run = paragraph.add_run()
        run.text = seg["text"]
        rpr = run._r.get_or_add_rPr()
        rpr.set("lang", language)
        if seg["strike"]:
            rpr.set("strike", "sngStrike")
        if seg["underline"]:
            rpr.set("u", "sng")
        run.font.name = seg["font"] or "Aptos"
        run.font.size = Pt(float(seg["size"]))
        run.font.bold = bool(seg["bold"])
        run.font.italic = bool(seg["italic"])
        run.font.color.rgb = seg["color"] if isinstance(seg["color"], RGBColor) else theme_color(seg["color"])
    return shape


def theme_color(value):
    """Resolve a color argument that may already be an RGBColor or a hex string."""
    if isinstance(value, RGBColor):
        return value
    text = _s(value).lstrip("#")
    if len(text) == 6:
        try:
            return RGBColor.from_string(text.upper())
        except Exception:
            pass
    return RGBColor(90, 90, 90)


def _shape(slide, kind, box, *, fill=None, line=None, line_w=0.8, name="", radius=None):
    x, y, w, h = box
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shape.name = name
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_w)
    if radius is not None:
        try:
            shape.adjustments[0] = min(max(float(radius), 0.0), 0.45)
        except (IndexError, ValueError, TypeError):
            pass
    try:
        shape.shadow.inherit = False
    except (AttributeError, ValueError):
        pass
    return shape


def _line(slide, x1, y1, x2, y2, color, *, width=1.6, arrow=False, name=""):
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    if name:
        connector.name = name
    connector.line.color.rgb = color
    connector.line.width = Pt(width)
    if arrow:
        ln = connector._element.spPr.get_or_add_ln()
        tail = ln.find("{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd")
        if tail is None:
            tail = ln.makeelement(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd", {})
            ln.append(tail)
        tail.set("type", "triangle")
        tail.set("w", "sm")
        tail.set("len", "sm")
    try:
        connector.shadow.inherit = False
    except (AttributeError, ValueError):
        pass
    return connector


class _Recorder:
    """Names every native shape and keeps a role -> final-name mapping."""

    def __init__(self, concept):
        self.concept = concept
        self.names = {}
        self.counter = 0

    def add(self, role, shape, label="", aliases=()):
        if shape is None:
            return None
        self.counter += 1
        desired = f"Deckwright {self.concept} {role} {label or self.counter}".strip()
        shape.name = desired
        final = _s(shape.name) or desired
        self.names.setdefault(role, []).append(final)
        for alias in aliases:
            self.names.setdefault(alias, []).append(final)
        return final


    def freeze(self):
        """Map each drawn role to its primary final shape name (IR contract)."""
        return {role: names[0] for role, names in self.names.items() if names}



class _Ctx:
    def __init__(self, slide, theme, style, roles, options, area, seed, concept):
        self.slide = slide
        self.theme = theme
        self.style = style
        self.roles = roles
        self.options = options
        self.W, self.H = _slide_size(slide)
        self.area = _bbox(self.W, self.H, *area)
        self.seed = _s(seed)
        self.concept = concept
        self.jitter = _seed_floats(self.seed, concept)
        self.rec = _Recorder(concept)
        self.regions = {}
        self.metadata = {}
        self.font_body = _s(getattr(theme, "font_body", "Aptos")) or "Aptos"
        self.font_heading = _s(getattr(theme, "font_heading", "Segoe UI")) or "Segoe UI"
        self.font_mono = _s(getattr(theme, "font_mono", "Consolas")) or "Consolas"

    def _record(self, role, shape, label):
        self.rec.add(role, shape, label, _role_aliases(self.roles, role))

    def record(self, role, shape, label=""):
        """Record an existing native shape under an additional role alias."""
        final = _s(shape.name)
        self.rec.names.setdefault(role, []).append(final)
        for alias in _role_aliases(self.roles, role):
            self.rec.names.setdefault(alias, []).append(final)
        return shape

    def region(self, role, box):
        x, y, w, h = _bbox(self.W, self.H, *box)
        rect = _rect_obj(x, y, w, h)
        key = _s(role)
        self.regions[key] = rect
        for alias in _role_aliases(self.roles, key):
            self.regions.setdefault(alias, rect)

    def text(self, role, label, box, parts, **kwargs):
        kwargs.setdefault("font", self.font_body)
        shape = _text(self.slide, _bbox(self.W, self.H, *box), parts, **kwargs)
        self._record(role, shape, label)
        return shape

    def box(self, role, label, box, kind=MSO_SHAPE.RECTANGLE, **kwargs):
        shape = _shape(self.slide, kind, _bbox(self.W, self.H, *box), **kwargs)
        self._record(role, shape, label)
        return shape

    def line(self, role, label, coords, color, **kwargs):
        x1, y1, x2, y2 = coords
        x1, y1 = min(max(x1, 0.0), self.W), min(max(y1, 0.0), self.H)
        x2, y2 = min(max(x2, 0.0), self.W), min(max(y2, 0.0), self.H)
        shape = _line(self.slide, x1, y1, x2, y2, color, **kwargs)
        self._record(role, shape, label)
        return shape


def _generic_regions(ctx):
    """Reserve ordinary text-role frames; concepts may override them."""
    roles = ctx.roles
    W, H = ctx.W, ctx.H
    kicker = _role_key(roles, "kicker", "eyebrow")
    title = _role_key(roles, "title", "headline")
    subtitle = _role_key(roles, "subtitle", "subhead")
    if kicker and _has(roles[kicker]):
        ctx.region(kicker, (M, 0.30, W - 2 * M, 0.34))
    if title and _has(roles[title]):
        ctx.region(title, (M, 0.74, (W - 2 * M) * 0.86,
                           max(0.50, float(getattr(ctx.style, "title_box_h", 0.84)))))
    if subtitle and _has(roles[subtitle]):
        ctx.region(subtitle, (M, 1.42, (W - 2 * M) * 0.78, 0.34))
    if _has(roles.get("body")):
        ctx.region("body", (ctx.area[0], ctx.area[1], ctx.area[2], 0.62))
    if _has(roles.get("footnote")):
        ctx.region("footnote", (M, H - 0.52, W - 2 * M, 0.26))


def _area(options, W, H):
    default = (M, 1.92, W - 2 * M, max(2.0, H - 1.92 - 0.68))
    raw = options.get("area") or options.get("bounds")
    if raw is None:
        return default
    if isinstance(raw, dict):
        vals = (raw.get("x", default[0]), raw.get("y", default[1]),
                raw.get("w", raw.get("width", default[2])),
                raw.get("h", raw.get("height", default[3])))
    elif isinstance(raw, (list, tuple)) and len(raw) >= 4:
        vals = tuple(raw[:4])
    else:
        vals = default
    return _bbox(W, H, *vals)


def _clamp_count(value, default, low, high):
    try:
        n = int(value)
    except (TypeError, ValueError):
        n = default
    return max(low, min(high, n))


# --------------------------------------------------------------------------- #
# 1. editorial_redline — before / after with native annotations
# --------------------------------------------------------------------------- #
_WORD_RE = re.compile(r"\s+|[^\s]+")


def _plain_text(value):
    """Read author text out of strings, lists and semantic role objects."""
    if isinstance(value, dict):
        for key in ("text", "label", "body", "value", "message", "content"):
            if key in value:
                return _plain_text(value[key])
        for key in ("lines", "parts", "segments", "items"):
            if key in value:
                return _plain_text(value[key])
        return ""
    if isinstance(value, (list, tuple)):
        return " ".join(_plain_text(item) for item in value)
    return _s(value)


def _rich_segments(value, base_color, insert_color):
    """Honor explicitly authored inline run marks, when present."""
    if isinstance(value, dict):
        for key in ("parts", "segments", "runs"):
            if isinstance(value.get(key), (list, tuple)):
                return _rich_segments(value[key], base_color, insert_color)
        return None
    if not isinstance(value, (list, tuple)):
        return None
    out = []
    for entry in value:
        if isinstance(entry, dict) and ("text" in entry or "label" in entry):
            delete = bool(entry.get("strike", entry.get("delete", entry.get("removed", False))))
            insert = bool(entry.get("insert", entry.get("added", False)))
            out.append({
                "text": _plain_text(entry),
                "color": insert_color if insert else base_color,
                "bold": bool(entry.get("bold", insert)),
                "underline": bool(entry.get("underline", insert)),
                "strike": delete,
                "italic": bool(entry.get("italic", False)),
                "break": False,
            })
        else:
            text = _plain_text(entry)
            if text:
                out.append({"text": text, "color": base_color, "bold": False,
                            "underline": False, "strike": False, "italic": False,
                            "break": False})
    if not any(seg["strike"] or seg["underline"] for seg in out):
        return None
    return out


def _redline_diff(before, after, before_color, insert_color):
    """Word-level diff: deletions are struck, replacements are emphasized."""
    fill = {"text": "", "color": before_color, "bold": False,
            "underline": False, "strike": False, "italic": False, "break": False}
    explicit_before = _rich_segments(before, before_color, insert_color)
    explicit_after = _rich_segments(after, before_color, insert_color)
    if explicit_before is not None or explicit_after is not None:
        return (explicit_before or [dict(fill)]), (explicit_after or [dict(fill)]), []
    a = _WORD_RE.findall(before)
    b = _WORD_RE.findall(after)
    matches = difflib.SequenceMatcher(None, a, b, autojunk=False)
    before_runs, after_runs, hunks = [], [], []
    a_offsets = [0]
    b_offsets = [0]
    for token in a:
        a_offsets.append(a_offsets[-1] + len(token))
    for token in b:
        b_offsets.append(b_offsets[-1] + len(token))
    for tag, i1, i2, j1, j2 in matches.get_opcodes():
        if tag == "equal":
            text = "".join(a[i1:i2])
            for runs in (before_runs, after_runs):
                runs.append({"text": text, "color": before_color, "bold": False,
                             "underline": False, "strike": False, "italic": False,
                             "break": False})
            continue
        removed = "".join(a[i1:i2])
        added = "".join(b[j1:j2])
        if removed:
            before_runs.append({"text": removed, "color": before_color, "bold": False,
                                "underline": False, "strike": True, "italic": False,
                                "break": False})
            hunks.append({"side": "before", "text": removed, "kind": tag,
                          "fraction": min(0.94, max(0.06,
                                         (a_offsets[i1] + a_offsets[i2]) /
                                         (2.0 * max(1, a_offsets[-1]))))})
        if added:
            after_runs.append({"text": added, "color": insert_color, "bold": True,
                               "underline": True, "strike": False, "italic": False,
                               "break": False})
            hunks.append({"side": "after", "text": added, "kind": tag,
                          "fraction": min(0.94, max(0.06,
                                         (b_offsets[j1] + b_offsets[j2]) /
                                         (2.0 * max(1, b_offsets[-1]))))})
    return (before_runs or [dict(fill)]), (after_runs or [dict(fill)]), hunks


def _editorial_redline(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    variant = _s(opts.get("variant") or "strike").strip().lower()
    if variant not in ("strike", "margin", "split"):
        variant = "strike"
    gap = 0.40 + ctx.jitter[0] * 0.14
    panel_w = max(1.0, (w - gap) / 2)
    panel_h = h * (0.77 + ctx.jitter[1] * 0.02)
    panels = {
        "before": (x, y, panel_w, panel_h),
        "after": (x + panel_w + gap, y, panel_w, panel_h),
    }
    labels = {
        "before": _s(opts.get("before_label") or roles.get("before_label") or "BEFORE"),
        "after": _s(opts.get("after_label") or roles.get("after_label") or "AFTER"),
    }
    accents = {"before": "accent2", "after": "ok"}
    before_text = _plain_text(_role_value(roles, "before"))
    after_text = _plain_text(_role_value(roles, "after"))
    before_runs, after_runs, hunks = _redline_diff(
        before_text, after_text, theme.c("ink"), theme.c("accent"))

    for side, rect in panels.items():
        px, py, pw, ph = rect
        ctx.box("panels", f"{side} Panel", rect,
                fill=_color(theme, "bg_alt" if side == "before" else "tint"),
                line=_color(theme, "ink_soft"), line_w=0.7,
                radius=getattr(ctx.style, "card_radius", 0.02))
        strip = (px, py, pw, 0.40)
        ctx.box("panels", f"{side} Strip", strip,
                fill=_color(theme, accents[side]), line=None)
        ctx.text(side, f"{side} Label", strip, labels[side],
                 size=11, color=_best_text_on(theme, accents[side]), bold=True,
                 font=ctx.font_mono, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        body = (px + 0.16, py + 0.54, pw - 0.32, ph - 0.70)
        runs = before_runs if side == "before" else after_runs
        plain = before_text if side == "before" else after_text
        size = fit_size([plain or " "], max(1.0, body[2]), max(0.6, body[3]),
                        max_pt=15, min_pt=9.5)
        ctx.text(side, f"{side} Body", body, runs, size=size,
                 color=theme.c("ink"), font=ctx.font_body)
        ctx.region(side, rect)

    # Margin trace follows actual change positions, never literal wording.
    marks = hunks[:6] if variant in ("strike", "margin") else hunks[:2]
    for index, hunk in enumerate(marks):
        px, py, pw, ph = panels[hunk["side"]]
        mx = px + hunk["fraction"] * pw
        my = py + 0.62 + ctx.jitter[(index + 2) % len(ctx.jitter)] * max(0.1, ph - 1.20) * 0.65
        ctx.line("redline_marks", f"{hunk['side']} Change {index + 1}",
                 (mx - 0.07, my - 0.07, mx + 0.07, my + 0.07),
                 _color(theme, accents[hunk["side"]]), width=1.8)

    mid_y = y + h * 0.40
    ctx.line("redline_decor", "Revision Arrow",
             (panels["before"][0] + panel_w - 0.05, mid_y,
              panels["after"][0] + 0.05, mid_y),
             _color(theme, "accent"), width=2.4, arrow=True)

    annotations = _items(_role_value(roles, "annotations", "annotation")
                         or opts.get("annotations"))
    edits = _items(_role_value(roles, "edits", "revisions", "changes")
                   or opts.get("edits"))
    for edit in edits[:3]:
        note = _s(edit.get("note") or edit.get("label") or edit.get("text") or "")
        if note:
            annotations.append({"text": note, "target": "after"})
    annotations = annotations[:5]
    callout_y = max(y + h * 0.82, y + panel_h + 0.06)
    callout_h = max(0.38, min(0.58, y + h - callout_y - 0.04))
    annotation_targets = {}
    annotation_leaders = {}
    side_hunks = {side: [h for h in hunks if h["side"] == side]
                  for side in panels}
    used = {"before": 0, "after": 0}
    next_hunk = [0]
    if annotations:
        slot = w / len(annotations)
        for i, item in enumerate(annotations):
            text = _s(item.get("text") or item.get("label")
                      or item.get("detail") or item.get("note") or "")
            target = _s(item.get("target") or item.get("side") or "").lower()
            if target not in panels:
                target = ""
            phrase = _s(item.get("phrase") or item.get("anchor_text")
                        or item.get("quote") or "")
            fraction = None
            if phrase:
                source = before_text if target == "before" else after_text
                found = source.lower().find(phrase.lower())
                if found >= 0:
                    fraction = (found + len(phrase) / 2.0) / max(1, len(source))
            if fraction is None and target and side_hunks[target]:
                pool = side_hunks[target]
                hunk = pool[used[target] % len(pool)]
                used[target] += 1
                fraction = hunk["fraction"]
            if fraction is None and hunks:
                hunk = hunks[next_hunk[0] % len(hunks)]
                next_hunk[0] += 1
                fraction = hunk["fraction"]
                target = hunk["side"]
            if fraction is None:
                fraction = 0.45 + ctx.jitter[(i + 4) % len(ctx.jitter)] * 0.2
                target = "before" if i % 2 == 0 else "after"
            px, py, pw, ph = panels[target]
            ax = min(max(float(item.get("x", item.get("anchor_x", fraction))), 0.05), 0.95)
            ay = min(max(float(item.get("y", item.get("anchor_y",
                                      0.40 + ctx.jitter[(i + 1) % len(ctx.jitter)] * 0.22))),
                         0.10), 0.92)
            pad_x = min(0.08, pw * 0.08)
            pad_y = min(0.08, ph * 0.08)
            tx = min(max(px + ax * pw, px + pad_x), px + pw - pad_x)
            ty = min(max(py + ay * ph, py + min(0.48, ph * 0.25)),
                     py + ph - pad_y)
            bx = x + i * slot + 0.06
            bw = max(0.5, slot - 0.12)
            box = (bx, callout_y, bw, callout_h)
            ctx.box("annotations", f"Callout {i + 1}", box,
                    fill=_color(theme, "bg"), line=_color(theme, accents[target]),
                    line_w=0.9)
            ctx.text("annotations", f"Callout {i + 1} Text",
                     (bx + 0.07, callout_y + 0.03, bw - 0.14, callout_h - 0.06),
                     text, size=fit_size([text], max(0.4, bw - 0.14),
                                         max(0.3, callout_h - 0.08), max_pt=10.5, min_pt=8),
                     color=theme.c("ink"), font=ctx.font_mono)
            # Callout text sits below the panels.  Keep the leader inside the
            # target panel so the revision arrow is the only line spanning the
            # bridge between panels.
            lx = min(max(bx + bw / 2, px + pad_x), px + pw - pad_x)
            ly = py + ph - pad_y
            leader = ctx.line("annotation_leaders", f"Leader {i + 1}",
                              (lx, ly, tx, ty),
                              _color(theme, accents[target]), width=1.0)
            if leader is not None:
                annotation_targets[leader.name] = (target, round(tx, 4), round(ty, 4))
                annotation_leaders[leader.name] = (
                    target, round(lx, 4), round(ly, 4), round(tx, 4), round(ty, 4))
        ctx.region("annotations", (x, callout_y, w, callout_h))

    if _has(_role_value(roles, "body")) and "body" not in ctx.regions:
        ctx.region("body", (x, callout_y, w, callout_h))
    ctx.metadata.update({
        "before_panel": ctx.rec.names.get("panels", [None])[0],
        "after_panel": ctx.rec.names.get("panels", [None])[2],
        "annotation_count": len(annotations),
        "revision_direction": _s(opts.get("direction") or "before-to-after"),
        "annotation_targets": annotation_targets,
        "annotation_leaders": annotation_leaders,
        "variant": variant,
        "inline_changes": len(hunks),
        "strike_count": sum(1 for h in hunks if h["side"] == "before"),
        "insert_count": sum(1 for h in hunks if h["side"] == "after"),
        "change_hunks": tuple((h["side"], h["kind"], round(h["fraction"], 4))
                              for h in hunks[:6]),
    })
    return ctx


# --------------------------------------------------------------------------- #
# 2. data_spotlight — native chart + proof highlighting
# --------------------------------------------------------------------------- #
def _resolve_series_index(series, proof):
    if isinstance(proof, int):
        return min(max(proof, 0), len(series) - 1) if series else 0
    if isinstance(proof, str):
        for i, item in enumerate(series):
            if _s(item.get("name")) == proof:
                return i
    if isinstance(proof, dict):
        key = proof.get("series", proof.get("name"))
        if isinstance(key, int):
            return min(max(key, 0), len(series) - 1) if series else 0
        if isinstance(key, str):
            for i, item in enumerate(series):
                if _s(item.get("name")) == key:
                    return i
    return 0

def _max_point_index(series):
    """Index of the largest plotted value; ``None`` when nothing is numeric."""
    if not isinstance(series, dict):
        return None
    values = series.get("values")
    if not isinstance(values, (list, tuple)):
        points = series.get("points")
        values = ([p[1] if isinstance(p, (list, tuple)) and len(p) > 1 else None
                   for p in points] if isinstance(points, (list, tuple)) else ())
    best_index, best_value = None, None
    for index, value in enumerate(values):
        try:
            number = float(value)
        except (TypeError, ValueError):
            continue
        if not math.isfinite(number):
            continue
        if best_value is None or number > best_value:
            best_index, best_value = index, number
    return best_index


def _data_spotlight(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    # Give the claim the full content width.  The generic 86% title frame
    # leaves long data-story headlines with a one-word orphan on line two.
    title_role = _role_key(roles, "title", "headline")
    if title_role and _has(roles[title_role]):
        title_h = max(0.50, float(getattr(ctx.style, "title_box_h", 0.84)))
        title_rect = _rect_obj(*_bbox(ctx.W, ctx.H, x, 0.74, w, title_h))
        for key in ("title", "headline"):
            if key in ctx.roles or key in ctx.regions:
                ctx.regions[key] = title_rect
        ctx.metadata["headline_rect"] = (x, 0.74, w, title_h)
    role_chart = roles.get("chart")
    option_chart = opts.get("chart")
    # The advisor emits ``options.chart`` as a chart-type string; the actual
    # data lives in ``roles.chart`` (or an explicit ``chart_data`` object).
    raw_chart = copy.deepcopy(role_chart) if isinstance(role_chart, dict) else {}
    if not raw_chart and isinstance(opts.get("chart_data"), dict):
        raw_chart = copy.deepcopy(opts["chart_data"])
    if not raw_chart and isinstance(option_chart, dict):
        raw_chart = copy.deepcopy(option_chart)
    option_type = _s(option_chart) if isinstance(option_chart, str) else ""
    chart_type = _s(raw_chart.get("type") or raw_chart.get("chart_type")
                    or option_type or opts.get("chart_type") or "column").lower()
    if chart_type not in NATIVE_TYPES:
        chart_type = "column"
    categories = copy.deepcopy(raw_chart.get("categories") or opts.get("categories") or [])
    series = copy.deepcopy(raw_chart.get("series") or opts.get("series") or [])
    if isinstance(series, dict):
        series = [series]
    series = [copy.deepcopy(dict(s)) if isinstance(s, dict) else {"name": f"Series {i + 1}", "values": [s]}
              for i, s in enumerate(series)]
    raw_takeaways = raw_chart.get("takeaways") or opts.get("takeaways") or []
    if isinstance(raw_takeaways, str):
        raw_takeaways = [raw_takeaways]
    takeaways = [_s(value) for value in raw_takeaways if _s(value)][:3]
    takeaway_h = min(1.05, h * .18) if takeaways else 0.0
    proof = copy.deepcopy(raw_chart.get("proof") or opts.get("proof") or {})
    proof_series = _resolve_series_index(series, proof)
    point_spec = proof.get("point", proof.get("proof_point")) if isinstance(proof, dict) else None
    try:
        proof_point = int(point_spec) if point_spec is not None else None
    except (TypeError, ValueError):
        proof_point = None
    if proof_point is not None and series:
        candidate = series[proof_series].get("values")
        if candidate is None:
            candidate = series[proof_series].get("points")
        count = len(candidate) if isinstance(candidate, (list, tuple)) else 0
        if count:
            proof_point = min(max(proof_point, 0), count - 1)
    if proof_point is None and len(series) == 1:
        proof_point = _max_point_index(series[proof_series])

    kpi_w = min(3.25, max(2.35, w * 0.28))
    gap = 0.34
    chart_h = h - (takeaway_h + .16 if takeaways else 0.0)
    side = _s(opts.get("callout_side") or opts.get("side") or "").lower()
    if side not in ("left", "right"):
        side = "right" if ctx.jitter[0] > 0.52 else "left"
    if side == "left":
        chart_rect = _bbox(ctx.W, ctx.H, x + kpi_w + gap, y, w - kpi_w - gap, chart_h)
        kpi_rect = _bbox(ctx.W, ctx.H, x, y, kpi_w, h)
    else:
        chart_rect = _bbox(ctx.W, ctx.H, x, y, w - kpi_w - gap, chart_h)
        kpi_rect = _bbox(ctx.W, ctx.H, x + w - kpi_w, y, kpi_w, h)
    takeaway_rect = (chart_rect[0], y + chart_h + .16,
                     chart_rect[2], takeaway_h)

    ctx.box("callout", "Spotlight Card", kpi_rect,
            fill=_color(theme, "tint"), line=_color(theme, "ink_soft"), line_w=0.7,
            radius=getattr(ctx.style, "card_radius", 0.02))
    kpi = _role_value(roles, "callout", "proof") or opts.get("kpi") or {}

    if isinstance(kpi, dict):
        value = _s(kpi.get("value", kpi.get("number", "")))
        caption = _s(kpi.get("label", kpi.get("caption", "")))
        delta = _s(kpi.get("delta", ""))
    else:
        value, caption, delta = _s(kpi), "", ""
    ctx.text("callout", "Kicker", (kpi_rect[0] + 0.18, kpi_rect[1] + 0.22,
                                   kpi_rect[2] - 0.36, 0.32),
             caption.upper(), size=11, color=theme.c("ink_soft"), bold=True,
             font=ctx.font_mono)
    ctx.text("callout", "Value", (kpi_rect[0] + 0.18, kpi_rect[1] + 0.66,
                                  kpi_rect[2] - 0.36, 1.30),
             value or "—", size=fit_size([value or "—"], kpi_rect[2] - 0.36, 1.30,
                                         max_pt=40, min_pt=20),
             color=theme.c("accent"), bold=True, font=ctx.font_heading)
    if delta:
        delta_token = "ok" if not delta.strip().startswith("-") else "warn"
        ctx.text("callout", "Delta", (kpi_rect[0] + 0.18, kpi_rect[1] + 2.05,
                                      kpi_rect[2] - 0.36, 0.48),
                 delta, size=14, color=_color(theme, delta_token), bold=True,
                 font=ctx.font_mono)
    body_value = _role_value(roles, "body")
    if _has(body_value):
        ctx.text("callout", "Explainer", (kpi_rect[0] + 0.18, kpi_rect[1] + 2.70,
                                          kpi_rect[2] - 0.36,
                                          max(0.5, kpi_rect[3] - 2.95)),
                 body_value, size=fit_size([_s(body_value)],
                                           kpi_rect[2] - 0.36,
                                           max(0.5, kpi_rect[3] - 2.95),
                                           max_pt=13.5, min_pt=9.5),
                 color=theme.c("ink"), font=ctx.font_body)
        ctx.region("body", (kpi_rect[0] + 0.18, kpi_rect[1] + 2.70,
                            kpi_rect[2] - 0.36, max(0.5, kpi_rect[3] - 2.95)))
    ctx.region("callout", kpi_rect)

    chart_shape = None
    chart_alt = ""
    muted = []
    if categories and series:
        chart_shape = add_chart(
            ctx.slide, theme, chart_type, chart_rect[0], chart_rect[1],
            chart_rect[2], chart_rect[3],
            categories=[_s(v) for v in categories], series=series,
            value_suffix=_s(raw_chart.get("value_suffix") or opts.get("value_suffix") or ""),
            legend=raw_chart.get("legend", opts.get("legend")),
            title=_s(raw_chart.get("title") or ""),
        )
        ctx.rec.add("chart", chart_shape, "Native")
        chart_alt = DeckBuilder._chart_alt(chart_type, series)
        DeckBuilder._set_alt(chart_shape, chart_alt)
        chart = chart_shape.chart
        muted_rgb = _blend(theme, "bg_alt", "ink_soft", 0.45)
        proof_rgb = _color(theme, "accent")
        for i, s in enumerate(chart.series):
            try:
                if i != proof_series:
                    s.format.fill.solid()
                    s.format.fill.fore_color.rgb = muted_rgb
                    s.format.line.color.rgb = muted_rgb
                    muted.append(i)
                elif proof_point is not None and hasattr(s, "points"):
                    for j, point in enumerate(s.points):
                        try:
                            point.format.fill.solid()
                            point.format.fill.fore_color.rgb = (
                                proof_rgb if j == proof_point else muted_rgb)
                            point.format.line.color.rgb = muted_rgb
                        except (AttributeError, ValueError, IndexError):
                            continue
            except (AttributeError, ValueError, IndexError):
                continue
    else:
        # An empty spotlight still leaves an editable native scaffold.
        ctx.box("chart", "Chart Placeholder", chart_rect,
                fill=_color(theme, "bg_alt"), line=_color(theme, "ink_soft"),
                line_w=0.7)
        for i in range(3):
            bar_h = chart_rect[3] * (0.12 + i * 0.06)
            ctx.box("chart", f"Placeholder Bar {i + 1}",
                    (chart_rect[0] + 0.45,
                     chart_rect[1] + chart_rect[3] * (0.28 + i * 0.20),
                     chart_rect[2] - 0.9, bar_h),
                    fill=_blend(theme, "tint", "bg_alt", i * 0.2), line=None)
    # The proof point is already recolored on the native series/point above;
    # a separate bottom-of-chart line reads as a stray category tick.

    for index, takeaway in enumerate(takeaways):
        row_h = takeaway_h / max(1, len(takeaways))
        row = (takeaway_rect[0], takeaway_rect[1] + index * row_h,
               takeaway_rect[2], row_h)
        ctx.text("takeaways", f"Takeaway {index + 1}", row, takeaway,
                 size=fit_size([takeaway], row[2], row[3], max_pt=12, min_pt=9),
                 color=theme.c("ink_soft"), font=ctx.font_body)
    if takeaways:
        ctx.region("takeaways", takeaway_rect)
    ctx.region("chart", chart_rect)

    ctx.metadata.update({
        "chart_name": ctx.rec.names.get("chart", (None,))[0],
        "chart_type": chart_type,
        "chart_native": bool(chart_shape is not None and chart_shape.has_chart),
        "chart_alt": chart_alt,
        "proof_series": proof_series,
        "proof_point": proof_point,
        "muted_series": tuple(muted),
        "annotation_targets": {"chart": chart_rect, "callout": kpi_rect},
        "callout_side": side,
        "chart_rect": chart_rect,
        "proof_marker": None,
    })
    return ctx


# --------------------------------------------------------------------------- #
# 3. newspaper_pastiche — masthead, headline, lead and columns
# --------------------------------------------------------------------------- #
def _newspaper_pastiche(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    variant = _s(opts.get("variant") or "broadsheet").strip().lower()
    if variant not in ("broadsheet", "tabloid"):
        variant = "broadsheet"
    tabloid = variant == "tabloid"
    masthead = _s(opts.get("masthead") or roles.get("masthead") or "THE DAILY BRIEF")

    # Edition/datelined kicker sits above the masthead; the masthead itself
    # remains one editable text shape with the paper's full width.
    edition = _s(roles.get("edition") or roles.get("dateline") or roles.get("date")
                 or opts.get("edition") or _role_value(roles, "kicker", "eyebrow") or "")
    edition_h = 0.20 if edition else 0.0
    if edition:
        ctx.text("edition", "Edition Line", (x, y, w, edition_h), edition.upper(),
                 size=9.5, color=theme.c("ink_soft"), bold=True,
                 font=ctx.font_mono, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        ctx.region("edition", (x, y, w, edition_h))

    mast_y = y + edition_h
    mast_h = 0.68
    mast_size = fit_size([masthead or " "], w, mast_h, max_pt=36 if tabloid else 30,
                         min_pt=16)
    ctx.box("masthead", "Masthead", (x, mast_y, w, mast_h),
            fill=None, line=None)
    ctx.text("masthead", "Masthead Text", (x, mast_y, w, mast_h), masthead.upper(),
             size=mast_size, color=theme.c("ink"), bold=True, font=ctx.font_heading,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    rule_y = mast_y + mast_h + 0.03
    ctx.line("rules", "Masthead Rule", (x, rule_y, x + w, rule_y),
             _color(theme, "ink"), width=1.8 if tabloid else 1.4)
    hair_y = rule_y + (0.05 if tabloid else 0.045)
    ctx.line("rules", "Masthead Hairline", (x, hair_y, x + w, hair_y),
             _color(theme, "ink_soft"), width=0.5)
    ctx.region("masthead", (x, mast_y, w, mast_h))

    headline = _s(_role_value(roles, "title", "headline") or opts.get("headline") or "")
    head_y = hair_y + 0.12
    head_h = 0.72 + ctx.jitter[1] * 0.14
    head_size = fit_size([headline or " "], w, head_h,
                         max_pt=26 if tabloid else 24, min_pt=16)
    ctx.text("title", "Headline", (x, head_y, w, head_h), headline,
             size=head_size, color=theme.c("ink"), bold=True, font=ctx.font_heading,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    ctx.region("title", (x, head_y, w, head_h))
    head_rule_y = head_y + head_h + 0.03
    ctx.line("rules", "Headline Rule", (x, head_rule_y, x + w, head_rule_y),
             _color(theme, "ink_soft"), width=0.8)

    byline = _s(_role_value(roles, "byline") or opts.get("byline") or "")
    byline_h = 0.28 if byline else 0.0
    if byline:
        byline_y = head_rule_y + 0.05
        ctx.text("byline", "Byline", (x + 0.10, byline_y, w - 0.20, byline_h),
                 byline, size=fit_size([byline], w - 0.20, byline_h,
                                       max_pt=11.5, min_pt=9),
                 color=theme.c("ink_soft"), font=ctx.font_body,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        ctx.region("byline", (x, byline_y, w, byline_h))

    lead = _s(_role_value(roles, "lead", "subhead", "body") or "")
    lead_y = head_rule_y + 0.10 + (byline_h + 0.06 if byline else 0.0)
    lead_h = 0.56 + ctx.jitter[2] * 0.14
    lead_size = fit_size([lead or " "], w, lead_h, max_pt=15, min_pt=10.5)
    if lead:
        ctx.text("lead", "Lead", (x, lead_y, w, lead_h), lead,
                 size=lead_size, color=theme.c("ink"), font=ctx.font_heading)
        ctx.region("lead", (x, lead_y, w, lead_h))

    quote = _s(roles.get("quote") or "")
    quote_h = 0.44 if quote else 0.0
    if quote:
        qy = lead_y + lead_h + 0.06
        ctx.box("quote", "Pull Quote", (x, qy, w, quote_h),
                fill=_color(theme, "tint2"), line=None)
        ctx.text("quote", "Pull Quote Text", (x + 0.14, qy, w - 0.28, quote_h),
                 f"“ {quote} ”", size=fit_size([quote], w - 0.28, quote_h,
                                               max_pt=13.5, min_pt=10),
                 color=theme.c("ink"), bold=True, font=ctx.font_heading,
                 anchor=MSO_ANCHOR.MIDDLE)
        ctx.region("quote", (x, qy, w, quote_h))

    column_source = roles.get("columns", roles.get("paragraphs"))
    count_source = opts.get("columns", opts.get("column_count"))
    if isinstance(count_source, (list, tuple)) and not isinstance(column_source, (list, tuple)):
        column_source = count_source
        count_source = None
    items = _items(column_source)
    if count_source is None:
        count = 2 if tabloid else 3
    else:
        count = _clamp_count(count_source, 3, 2, 5)
    col_y = lead_y + lead_h + quote_h + 0.16
    col_h = max(0.7, y + h - col_y - 0.14)
    gap = 0.18 + ctx.jitter[3] * 0.10
    col_w = (w - gap * (count - 1)) / count
    col_size = fit_size([" ".join(_s(item.get("text", item.get("label", "")))
                                  for item in items)],
                        max(0.8, col_w), col_h, max_pt=12.5, min_pt=8.5)
    for i in range(count):
        cx = x + i * (col_w + gap)
        body = "\n".join(_s(item.get("text", item.get("label", "")))
                         for item in (items[i::count] if items else [])) or " "
        ctx.text("columns", f"Column {i + 1}", (cx, col_y, col_w, col_h), body,
                 size=col_size, color=theme.c("ink"), font=ctx.font_body,
                 anchor=MSO_ANCHOR.TOP)
        text_h = needed_height_in([body], col_size, max(0.8, col_w))
        rule_end = min(col_y + col_h - 0.03, col_y + text_h + 0.02)
        if i:
            ctx.line("column_rules", f"Column Rule {i}",
                     (cx - gap / 2, col_y + 0.03, cx - gap / 2, rule_end),
                     _color(theme, "ink_soft"), width=0.55)
    ctx.region("columns", (x, col_y, w, col_h))
    ctx.region("body", (x, lead_y, w, max(0.4, col_y + col_h - lead_y)))
    ctx.metadata.update({
        "column_count": count,
        "masthead_shape": ctx.rec.names.get("masthead", (None,))[0],
        "column_shapes": tuple(ctx.rec.names.get("columns", ())),
        "annotation_targets": {"headline": (x, head_y, w, head_h)},
        "variant": variant,
        "hierarchy": {"masthead": round(mast_size, 2), "headline": round(head_size, 2),
                      "lead": round(lead_size, 2), "column": round(col_size, 2)},
        "rule_count": 3 + max(0, count - 1),
    })
    return ctx


# --------------------------------------------------------------------------- #
# 4. meta_infographic — metrics and method steps
# --------------------------------------------------------------------------- #
def _blueprint_frames(ctx, outer, depth, variant):
    """Native nested blueprint frames with corner registration ticks."""
    theme = ctx.theme
    rects = []
    if variant == "ladder":
        x, y, w, h = outer
        band_h = max(0.4, h * 0.34)
        rects = [outer,
                 (x + 0.05, y + 0.05, w - 0.10, band_h),
                 (x + 0.09, y + band_h + 0.10, w - 0.18, max(0.4, h - band_h - 0.18))]
    else:
        count = depth if variant == "nested" else 1
        for i in range(count):
            inset = 0.05 + i * (0.07 + ctx.jitter[(i + 3) % len(ctx.jitter)] * 0.02)
            rects.append((outer[0] + inset, outer[1] + inset,
                          outer[2] - 2 * inset, outer[3] - 2 * inset))
    made = []
    for i, raw in enumerate(rects):
        rect = _bbox(ctx.W, ctx.H, *raw)
        if rect[2] < 0.15 or rect[3] < 0.15:
            continue
        line = theme.c("accent") if i == 0 else theme.c("ink_soft")
        frame = ctx.box("frames", f"Frame {i + 1}", rect, fill=None,
                        line=line, line_w=1.2 if i == 0 else 0.7)
        ctx.record("blueprint", frame)
        made.append(frame)
    if made:
        fx, fy, fw, fh = _bbox(ctx.W, ctx.H, *rects[0])
        tick = min(0.22, max(0.08, fw * 0.03))
        for i, (cx, cy, sx, sy) in enumerate((
                (fx, fy, 1, 1), (fx + fw, fy, -1, 1),
                (fx, fy + fh, 1, -1), (fx + fw, fy + fh, -1, -1))):
            ctx.line("frame_ticks", f"Corner {i + 1}",
                     (cx + sx * tick, cy, cx, cy + sy * tick),
                     theme.c("accent"), width=1.1)
        for alias in ("frames", "blueprint"):
            ctx.region(alias, (fx, fy, fw, fh))
    return made

def _meta_infographic(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    metric_role = next((role for role in ("items", "metrics")
                        if _has(_role_value(roles, role))), "")
    metric_value = _role_value(roles, metric_role) if metric_role else None
    if not _has(metric_value):
        metric_value = opts.get("items", opts.get("metrics"))
        if _has(metric_value):
            metric_role = "items" if "items" in opts else "metrics"
    metrics = _items(metric_value)[:4]
    step_role = next((role for role in ("annotations", "annotation", "steps")
                      if _has(_role_value(roles, role))), "")
    step_value = _role_value(roles, step_role) if step_role else None
    if not _has(step_value):
        step_value = opts.get("annotations", opts.get("steps"))
        if _has(step_value):
            step_role = "annotations" if "annotations" in opts else "steps"
    steps = _items(step_value)[:6]
    metric_h = 1.60 if metrics else 0.0
    if metrics:
        gap = 0.20
        card_w = (w - gap * (len(metrics) - 1)) / len(metrics)
        for i, item in enumerate(metrics):
            mx = x + i * (card_w + gap)
            rect = (mx, y, card_w, metric_h)
            card = ctx.box(metric_role, f"Metric Card {i + 1}", rect,
                           fill=_color(theme, "bg_alt"), line=_color(theme, "ink_soft"),
                           line_w=0.7, radius=getattr(ctx.style, "card_radius", 0.02))
            for alias in ("items", "metrics"):
                if alias in roles and alias != metric_role:
                    ctx.record(alias, card)
            label = _s(item.get("label", item.get("title", item.get("text", ""))))
            detail = _s(item.get("detail", item.get("text", "")))
            value = _s(item.get("value", item.get("number", "")))
            if not value:
                value, detail = detail, ""
            label_key = label.strip().casefold()
            value_key = value.strip().casefold()
            detail_key = detail.strip().casefold()
            # A lone label/detail string is the metric: show it once, in the
            # value row, instead of repeating it above in the label row.
            if label and label_key != value_key:
                ctx.text(metric_role, f"Metric Label {i + 1}",
                         (mx + 0.12, y + 0.10, card_w - 0.24, 0.34), label,
                         size=11, color=theme.c("ink_soft"), bold=True,
                         font=ctx.font_mono)
            ctx.text(metric_role, f"Metric Value {i + 1}",
                     (mx + 0.12, y + 0.40, card_w - 0.24, 0.52), value,
                     size=fit_size([value], card_w - 0.24, 0.52, max_pt=23, min_pt=13),
                     color=theme.c("accent"), bold=True, font=ctx.font_heading)
            if detail and detail_key not in (label_key, value_key):
                ctx.text(metric_role, f"Metric Detail {i + 1}",
                         (mx + 0.12, y + 0.94, card_w - 0.24, 0.28), detail,
                         size=fit_size([detail], card_w - 0.24, 0.28,
                                       max_pt=10.5, min_pt=8.5),
                         color=theme.c("ink_soft"), font=ctx.font_body)
            try:
                ratio = min(max(float(item.get("ratio", item.get("value", 0))), 0.0), 1.0)
            except (TypeError, ValueError):
                ratio = 0.0
            bar_rect = (mx + 0.12, y + 1.30, card_w - 0.24, 0.14)
            ctx.box(metric_role, f"Metric Bar Background {i + 1}", bar_rect,
                    fill=_color(theme, "tint2"), line=None)
            if ratio > 0:
                ctx.box(metric_role, f"Metric Bar {i + 1}",
                        (bar_rect[0], bar_rect[1], bar_rect[2] * ratio, bar_rect[3]),
                        fill=_color(theme, item.get("token", "accent")), line=None)
        for alias in ("items", "metrics"):
            if alias in roles:
                ctx.region(alias, (x, y, w, metric_h))

    step_y = y + metric_h + (0.28 if metrics else 0.0)
    step_h = min(1.55, max(0.9, y + h - step_y - 0.1))
    if steps:
        gap = 0.18
        card_w = (w - gap * (len(steps) - 1)) / len(steps)
        centers = []
        for i, item in enumerate(steps):
            sx = x + i * (card_w + gap)
            rect = (sx, step_y, card_w, step_h)
            centers.append((sx + card_w / 2, step_y + 0.18))
            card = ctx.box(step_role, f"Step Card {i + 1}", rect,
                           fill=_color(theme, "tint"),
                           line=_color(theme, "ink_soft"), line_w=0.7,
                           radius=getattr(ctx.style, "card_radius", 0.02))
            for alias in ("annotations", "annotation", "steps"):
                if alias in roles and alias != step_role:
                    ctx.record(alias, card)
            ctx.text(step_role, f"Step Index {i + 1}",
                     (sx + 0.12, step_y + 0.09, card_w - 0.24, 0.30),
                     f"{i + 1:02d}  {_s(item.get('index', ''))}",
                     size=10.5, color=theme.c("accent2"), bold=True,
                     font=ctx.font_mono)
            label = _s(item.get("label", item.get("title", item.get("text", ""))))
            detail = _s(item.get("detail", "")) if "text" in item else _s(item.get("detail", item.get("text", "")))
            ctx.text(step_role, f"Step Label {i + 1}",
                     (sx + 0.12, step_y + 0.42, card_w - 0.24, 0.42), label,
                     size=fit_size([label], card_w - 0.24, 0.42, max_pt=13.5, min_pt=10),
                     color=theme.c("ink"), bold=True, font=ctx.font_heading)
            if detail:
                ctx.text(step_role, f"Step Detail {i + 1}",
                         (sx + 0.12, step_y + 0.88, card_w - 0.24,
                          max(0.3, step_h - 0.98)), detail,
                         size=fit_size([detail], card_w - 0.24,
                                       max(0.3, step_h - 0.98), max_pt=11, min_pt=8.5),
                         color=theme.c("ink_soft"), font=ctx.font_body)
        link_y = max(y + 0.02, step_y - 0.12)
        for i in range(len(centers) - 1):
            ctx.line("step_links", f"Step Link {i + 1}",
                     (centers[i][0], link_y, centers[i + 1][0], link_y),
                     _color(theme, "accent"), width=1.2, arrow=True)
        for alias in ("annotations", "annotation", "steps"):
            if alias in roles:
                ctx.region(alias, (x, step_y, w, step_h))
    frame_variant = _s(opts.get("variant") or "nested").strip().lower()
    if frame_variant not in ("nested", "ladder", "frame"):
        frame_variant = "nested"
    repeat = _clamp_count(opts.get("repeat", 2), 2, 1, 6)
    bottom = step_y + step_h if steps else y + metric_h
    outer = (x - 0.08, y - 0.08, w + 0.16, max(0.4, bottom - y + 0.18))
    frames = _blueprint_frames(ctx, outer, repeat, frame_variant)

    ctx.metadata.update({
        "metric_count": len(metrics),
        "step_count": len(steps),
        "annotation_count": len(steps),
        "annotation_targets": {"steps": (x, step_y, w, step_h),
                               "frames": outer},
        "frame_count": len(frames),
        "nested_frames": len(frames),
        "frame_variant": frame_variant,
        "variant": frame_variant,
        "repeat": repeat,
    })
    return ctx


# --------------------------------------------------------------------------- #
# 5. terminal_transcript — colored console lines
# --------------------------------------------------------------------------- #
def _terminal_transcript(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    dark = _is_dark(_hex_token(theme, "bg"))
    panel_fill = _color(theme, "bg_alt" if dark else "ink")
    base = _color(theme, "ink" if dark else "bg")
    soft = _color(theme, "ink_soft" if dark else "bg_alt")
    prompt = _s(opts.get("prompt") or ">")
    variant = _s(opts.get("variant") or "shell").strip().lower()
    if variant not in ("shell", "chat", "log"):
        variant = "shell"
    try:
        glow = min(max(float(opts.get("glow", 0.4)), 0.0), 1.0)
    except (TypeError, ValueError):
        glow = 0.4

    # One large inset window: a title strip with traffic-light dots, the
    # headline as its first line, then the transcript on a generous grid.
    inset = min(0.22, max(0.05, w * 0.02), max(0.05, h * 0.045))
    wx, wy = x + inset, y + inset
    ww, wh = w - 2 * inset, h - 2 * inset
    window_rect = _bbox(ctx.W, ctx.H, wx, wy, ww, wh)
    wx, wy, ww, wh = window_rect
    ctx.box("panel", "Transcript Window", window_rect,
            fill=panel_fill, line=_color(theme, "ink_soft"), line_w=0.9,
            radius=getattr(ctx.style, "card_radius", 0.02))
    bar_h = min(0.72, max(0.52, wh * 0.14))
    ctx.line("window_bar", "Title Bar Rule",
             (wx + 0.12, wy + bar_h, wx + ww - 0.12, wy + bar_h), soft, width=0.7)
    palette = [token for token in (getattr(theme, "chart_palette", None) or ())
               if _has(token)]
    dot_tokens = (palette[:2] + [_hex_token(theme, "ok")]) if len(palette) >= 2 else (
        [_hex_token(theme, "warn"), _hex_token(theme, "accent2"),
         _hex_token(theme, "ok")])
    dot_names = []
    dot_size = min(0.13, bar_h * 0.28)
    for i, token in enumerate(dot_tokens[:3]):
        dot = ctx.box("window_dots", f"Traffic Light {i + 1}",
                      (wx + 0.16 + i * dot_size * 1.75,
                       wy + (bar_h - dot_size) / 2, dot_size, dot_size),
                      kind=MSO_SHAPE.OVAL, fill=_color(theme, token), line=None)
        dot_names.append(dot.name)

    headline_role = _role_key(roles, "headline", "title")
    headline_value = (_role_value(roles, headline_role) if headline_role else None)
    if not _has(headline_value):
        headline_value = opts.get("headline", opts.get("title"))
        if _has(headline_value):
            headline_role = "headline" if "headline" in opts else "title"
    headline = _s(_plain_text(headline_value))
    headline_rect = (wx + 0.86, wy + 0.07, ww - 1.06, bar_h - 0.12)
    if headline:
        display = headline.strip()
        accent_run = {"text": f"{prompt} ", "color": _color(theme, "accent"),
                      "bold": True, "font": ctx.font_mono, "break": False}
        text_run = {"text": display, "color": base, "bold": True,
                    "font": ctx.font_mono, "break": False}
        parts = display if display.startswith(("$", ">", "#")) else [accent_run, text_run]
        title = ctx.text(headline_role or "headline", "Headline", headline_rect,
                         parts, size=fit_size([display], headline_rect[2],
                                              headline_rect[3], max_pt=22, min_pt=13),
                         anchor=MSO_ANCHOR.MIDDLE)
        for alias in ("headline", "title"):
            if alias in roles or alias == headline_role:
                ctx.region(alias, headline_rect)
        ctx.metadata["headline_shape"] = title.name

    line_role = next((role for role in ("transcript", "lines")
                      if _has(_role_value(roles, role))), "")
    line_value = _role_value(roles, line_role) if line_role else None
    if not _has(line_value):
        line_value = opts.get("transcript", opts.get("lines"))
        if _has(line_value):
            line_role = "transcript" if "transcript" in opts else "lines"
    lines = _items(line_value)[:10]
    status_tokens = {
        "ok": "ok", "success": "ok", "done": "ok",
        "warn": "warn", "warning": "warn", "error": "warn", "fail": "warn",
        "info": "accent2", "note": "accent2",
        "system": "accent", "prompt": "accent",
    }
    overrides = opts.get("status_colors") or {}
    resolved = {}
    body_y = wy + bar_h + 0.10
    body_h = max(0.4, wh - bar_h - 0.26)
    row_h = min(1.02, max(0.34, (body_h - 0.10) / max(1, len(lines))))
    scan_count = min(6, int(round(glow * 6)))
    for i in range(scan_count):
        sy = body_y + 0.06 + i * (body_h - 0.12) / max(1, scan_count)
        ctx.line("scanlines", f"Scanline {i + 1}",
                 (wx + 0.10, sy, wx + ww - 0.10, sy), soft, width=0.4)
    for i, item in enumerate(lines):
        status = _s(item.get("status", item.get("level", item.get("tone", "info")))).lower()
        token = status_tokens.get(status, "accent2")
        if isinstance(overrides, dict) and status in overrides:
            token = overrides[status]
        line_color = _color(theme, token, "accent2")
        resolved[status] = _hex_token(theme, token, "accent2")
        ly = body_y + i * row_h + (ctx.jitter[(i + 1) % len(ctx.jitter)] - 0.5) * 0.012
        speaker = _s(item.get("speaker", item.get("who", "")))
        stamp = _s(item.get("time", item.get("timestamp", "")))
        body = _s(item.get("text", item.get("label", item.get("message", ""))))
        prompt_run = {"text": f"{prompt} ", "color": _color(theme, "accent"),
                      "bold": True, "font": ctx.font_mono, "break": False}
        stamp_run = {"text": f"[{stamp}] ", "color": soft, "font": ctx.font_mono,
                     "break": False}
        speaker_run = {"text": f"{speaker}: ", "color": line_color, "bold": True,
                       "font": ctx.font_mono, "break": False}
        body_run = {"text": body, "color": base, "font": ctx.font_mono, "break": False}
        if variant == "chat":
            parts = [speaker_run] if speaker else []
            parts += [body_run]
            if stamp:
                parts.append(stamp_run)
        elif variant == "log":
            parts = ([stamp_run] if stamp else []) + [prompt_run]
            if speaker:
                parts.append(speaker_run)
            parts.append(body_run)
        else:
            parts = [prompt_run]
            if stamp:
                parts.append(stamp_run)
            if speaker:
                parts.append(speaker_run)
            parts.append(body_run)
        shape = ctx.text(line_role, f"Line {i + 1}",
                         (wx + 0.22, ly, ww - 0.44, row_h - 0.06),
                         parts, size=fit_size(["".join(_s(p.get("text", "")) for p in parts)],
                                              ww - 0.44, row_h - 0.06,
                                              max_pt=25, min_pt=11),
                         anchor=MSO_ANCHOR.MIDDLE)
        for alias in ("transcript", "lines"):
            if alias in roles and alias != line_role:
                ctx.record(alias, shape)
    line_rect = (wx, body_y, ww, row_h * len(lines))
    if lines:
        for alias in ("transcript", "lines"):
            if alias in roles or alias == line_role:
                ctx.region(alias, line_rect)
        cursor_y = body_y + len(lines) * row_h + 0.03
        cursor = ctx.box("cursor", "Cursor",
                         (wx + 0.24, min(cursor_y, wy + wh - 0.18), 0.07, 0.13),
                         fill=_color(theme, "accent"), line=None)
        ctx.metadata["prompt_shape"] = cursor.name
    headline_rect = tuple(round(value, 4) for value in headline_rect)
    line_rect = tuple(round(value, 4) for value in line_rect)
    ctx.metadata.update({
        "line_count": len(lines),
        "status_colors": resolved,
        "prompt": prompt,
        "annotation_targets": {"window": window_rect, "headline": headline_rect,
                               "lines": line_rect},
        "variant": variant,
        "glow": round(glow, 3),
        "scanline_count": scan_count,
        "window_rect": window_rect,
        "window_dots": tuple(dot_names),
        "headline_rect": headline_rect,
        "transcript_max_pt": 25,
        "line_rect": line_rect,
    })
    return ctx


# --------------------------------------------------------------------------- #
# 6. negative_space — single statement, generous quiet
# --------------------------------------------------------------------------- #
def _statement_lines(text, options):
    """Return the two display lines of a quiet statement."""
    explicit = options.get("lines")
    if isinstance(explicit, (list, tuple)) and len(explicit) >= 2:
        return [_s(_plain_text(value)) for value in explicit[:2]]
    pieces = [piece.strip() for piece in re.split(r"[\r\n]+", text) if piece.strip()]
    if len(pieces) >= 2:
        return [pieces[0], " ".join(pieces[1:])]
    words = text.split()
    if len(words) < 2:
        return [text, ""]
    midpoint = len(words) / 2.0
    breaks = [i for i in range(1, len(words))
              if words[i - 1].rstrip().endswith((",", ";", ":", ".", "—", "–"))]
    pivot = min(breaks, key=lambda i: abs(i - midpoint)) if breaks else int(midpoint)
    return [" ".join(words[:pivot]), " ".join(words[pivot:])]


def _two_line_width(text, lines, size_pt, max_w):
    """Width that wraps *text* into the two prepared display lines."""
    plain = " ".join(text.split())
    if not plain:
        return max_w
    wanted = max(len(line) for line in lines) + 1
    choices = [count for count in range(2, len(plain) + 2)
               if _wrapped_lines(plain, count) == 2]
    if not choices:
        return max_w
    count = min(choices, key=lambda value: abs(value - wanted))
    return min(max_w, count * size_pt * CHAR_W_EM / 72.0 + 0.24)



def _negative_space(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    W, H = ctx.W, ctx.H
    variant = _s(opts.get("variant") or "center").strip().lower()
    if variant not in ("center", "corner", "edge"):
        variant = "center"
    fallback_anchor = {"center": "center", "corner": "left", "edge": "right"}[variant]
    anchor = _s(opts.get("anchor") or fallback_anchor).lower()
    focus = _s(opts.get("focus") or roles.get("focus") or "")

    source_role = next(
        (role for role in ("statement", "headline", "title", "body", "detail")
         if _has(_role_value(roles, role))), "")
    raw_statement = (_role_value(roles, source_role) if source_role
                     else opts.get("statement", opts.get("headline")))
    statement = _s(_plain_text(raw_statement))
    display = " ".join(statement.split())
    lines = _statement_lines(display, opts)

    # One accent disc, high and right.  Its diameter is a fifth of the slide
    # height; only a trace of seed drift is allowed so the field stays quiet.
    disc_token = _s(opts.get("disc_color") or opts.get("disc_token") or "accent")
    disc_fill = _color(theme, disc_token, "accent")
    diameter = min(H * 0.20, W * 0.24) * (0.96 + ctx.jitter[3] * 0.08)
    disc_x = W * (0.945 + (ctx.jitter[4] - 0.5) * 0.012) - diameter
    disc_y = H * (0.10 + (ctx.jitter[5] - 0.5) * 0.02)
    disc_rect = _bbox(W, H, disc_x, disc_y, diameter, diameter)
    disc = ctx.box("disc", "Red Disc", disc_rect, kind=MSO_SHAPE.OVAL,
                   fill=disc_fill, line=None)
    ctx.record("accent", disc)
    ctx.region("disc", disc_rect)
    for alias in ("accent",):
        if alias in roles:
            ctx.region(alias, disc_rect)

    # The statement is deliberately alone in the lower-left: a serif face
    # fitted to wrap into two lines, with optional inline focus emphasis.
    sx = x + w * (0.22 if anchor == "right" else 0.04)
    sy = H * (0.53 if variant == "corner" else
              0.56 if variant == "edge" else 0.55)
    max_sw = min(w * 0.72, 8.8) * (0.96 + ctx.jitter[2] * 0.06)
    sh = min(H * 0.28, 2.15)
    sx += (ctx.jitter[0] - 0.5) * min(0.40, w * 0.03)
    sy += (ctx.jitter[1] - 0.5) * 0.20
    serif = _s(opts.get("statement_font") or opts.get("font") or "Georgia")
    max_pt = min(float(getattr(ctx.style, "cover_max_pt", 48)), 44)
    min_pt = max(20.0, float(getattr(ctx.style, "cover_min_pt", 28)) - 8)
    statement_size = fit_size(
        lines, max(1.0, max_sw - 0.16),
        max(0.6, sh - 0.10), max_pt=max_pt, min_pt=min_pt)
    sw = _two_line_width(display, lines, statement_size, max_sw)
    statement_rect = _bbox(W, H, sx, sy, sw, sh)
    focus_color = _color(theme, "accent")
    needle = focus.strip()
    start = display.lower().find(needle.lower()) if needle else -1
    if start >= 0:
        parts = [display[:start],
                 {"text": display[start:start + len(needle)],
                  "color": focus_color, "bold": True, "break": False},
                 display[start + len(needle):]]
    else:
        parts = display
    statement_shape = ctx.text(
        "statement", "Statement", statement_rect, parts, size=statement_size,
        color=theme.c("ink"), font=serif, anchor=MSO_ANCHOR.MIDDLE)
    for alias in ("statement", source_role, "headline", "title", "body"):
        if not alias:
            continue
        if alias != "statement" and alias in roles:
            ctx.record(alias, statement_shape)
        ctx.region(alias, statement_rect)

    # A caption is optional; when present it sits just below the disc, never
    # competing with the statement for the reader's attention.
    caption_role = ""
    caption_value = _role_value(roles, "caption", "detail")
    if _has(caption_value):
        caption_role = _role_key(roles, "caption", "detail")
    if not _has(caption_value) and _has(opts.get("caption", opts.get("detail"))):
        caption_value = opts.get("caption", opts.get("detail"))
        caption_role = "caption" if "caption" in opts else "detail"
    if not _has(caption_value):
        caption_value = _role_value(roles, "kicker", "eyebrow")
        if _has(caption_value):
            caption_role = _role_key(roles, "kicker", "eyebrow")
    caption = _s(_plain_text(caption_value)) if _has(caption_value) else ""
    if caption.strip().casefold() == statement.strip().casefold():
        if caption_role and caption_role != "caption":
            ctx.record(caption_role, statement_shape)
            ctx.region(caption_role, statement_rect)
        caption, caption_role = "", ""
    cap_w = min(diameter * 1.9, W * 0.30)
    cap_h = 0.30
    cap_x = disc_rect[0] + disc_rect[2] - cap_w
    cap_y = disc_rect[1] + disc_rect[3] + 0.12
    caption_rect = _bbox(W, H, cap_x, cap_y, cap_w, cap_h)
    if caption:
        caption_shape = ctx.text(
            "caption", "Caption", caption_rect, caption,
            size=fit_size([caption], max(0.4, cap_w - 0.12), cap_h - 0.04,
                          max_pt=11, min_pt=8.5),
            color=theme.c("ink"), font=ctx.font_body,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        if caption_role and caption_role != "caption":
            ctx.record(caption_role, caption_shape)
        for alias in ("caption", caption_role):
            if alias:
                ctx.region(alias, caption_rect)

    used = (disc_rect[2] * disc_rect[3]
            + statement_rect[2] * statement_rect[3]
            + (cap_w * cap_h if caption else 0.0))
    ctx.metadata.update({
        "anchor": anchor,
        "focus": focus,
        "negative_ratio": round(1.0 - min(used / max(W * H, 0.01), 0.9), 4),
        "annotation_targets": {"statement": statement_rect, "disc": disc_rect,
                               "caption": caption_rect if caption else None},
        "variant": variant,
        "statement_rect": statement_rect,
        "statement_text": display,
        "statement_role": source_role or "statement",
        "statement_lines": lines,
        "statement_font": serif,
        "disc_diameter_in": round(diameter, 4),
        "disc_rect": disc_rect,
        "disc_color": str(disc_fill),
        "disc_upper_right": True,
        "motif": "red_disc",
        "statement_serif": True,
        "caption_rect": caption_rect if caption else None,
        "caption": caption,
    })
    return ctx


# --------------------------------------------------------------------------- #
# 7. narrative_transit — main route + optional branch
# --------------------------------------------------------------------------- #
def _transit_colors(ctx):
    main_token = _s(ctx.options.get("main_color") or "accent")
    branch_token = _s(ctx.options.get("branch_color") or "accent2")
    main = _hex_token(ctx.theme, main_token)
    branch = _hex_token(ctx.theme, branch_token)
    if main == branch:
        palette = [_s(c) for c in getattr(ctx.theme, "chart_palette", [])]
        for candidate in [*_palette_hexes(ctx.theme), *palette]:
            if candidate.upper() != main.upper():
                branch = candidate.upper()
                break
        else:
            branch = "#B33A2E"
    return main, branch


def _palette_hexes(theme):
    out = []
    for name in ("accent", "accent2", "ok", "warn", "tint", "tint2", "bg_alt"):
        out.append(_hex_token(theme, name))
    return out


def _narrative_transit(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    stops = _items(roles.get("stops") or opts.get("stops"))[:6]
    branch_option = opts.get("branch")
    branch_treatment = (_s(branch_option).strip().lower()
                        if isinstance(branch_option, str) else "alternate")
    if branch_treatment not in ("none", "alternate", "nested"):
        branch_treatment = "alternate"
    branch_raw = roles.get("branch")
    if branch_raw is None and not isinstance(branch_option, str):
        branch_raw = branch_option
    if branch_treatment == "none":
        branch_raw = None
    branch = _items(branch_raw)[:4]
    branch_detail = (_s(branch_raw.get("detail") or branch_raw.get("text"))
                     if isinstance(branch_raw, dict) else "")
    if not stops:
        stops = [{"label": "Start"}, {"label": "End"}]
    legend_value = _role_value(roles, "legend", "detail")
    if not _has(legend_value):
        legend_value = opts.get("legend", opts.get("detail"))
        legend_role = "legend" if "legend" in opts else "detail"
    else:
        legend_role = _role_key(roles, "legend", "detail")
    legend_text = _s(_plain_text(legend_value))
    vertical = _s(opts.get("direction") or "horizontal").lower() in ("vertical", "down")
    variant = _s(opts.get("variant") or "line").strip().lower()
    if variant not in ("line", "loop", "spoke"):
        variant = "line"
    main_hex, branch_hex = _transit_colors(ctx)
    main_color = theme_color(main_hex)
    branch_color = theme_color(branch_hex)
    # The default line route sits in the lower half, leaving the upper field
    # for station names and details above each node.
    line_y = (y + h * 0.64 if not vertical and variant == "line" else y + 0.52)
    line_y += (ctx.jitter[0] - 0.5) * 0.08

    row_h = min(0.92, h / max(2, len(stops) + len(branch) + 1))
    step = 0.0
    if variant == "spoke":
        hub_x = x + w * (0.48 + ctx.jitter[1] * 0.06)
        hub_y = y + h * 0.42
        rx = min(w * 0.32, 2.8)
        ry = min(h * 0.24, 1.15)
        centers = []
        for i in range(len(stops)):
            angle = -math.pi + i * (2 * math.pi / max(1, len(stops)))
            angle += (ctx.jitter[(i + 2) % len(ctx.jitter)] - 0.5) * 0.10
            centers.append((hub_x + rx * math.cos(angle), hub_y + ry * math.sin(angle)))
        for i, (cx, cy) in enumerate(centers):
            ctx.line("main_line", f"Main Segment {i + 1}", (hub_x, hub_y, cx, cy),
                     main_color, width=2.6, arrow=True)
        label_w = min(1.85, w * 0.20)
    elif variant == "loop":
        left, right = x + 0.62, x + w - 0.62
        top = y + 0.48
        bottom = min(y + h * 0.66, y + h - 0.62)
        top_count = max(1, math.ceil(len(stops) / 2))
        top_centers = [(left + i * (right - left) / max(1, top_count - 1), top)
                       for i in range(min(top_count, len(stops)))]
        bottom_centers = [(right - i * (right - left) / max(1, len(stops) - top_count - 1), bottom)
                          for i in range(len(stops) - len(top_centers))]
        centers = top_centers + bottom_centers
        for i, (cx, cy) in enumerate(centers):
            nx, ny = centers[(i + 1) % len(centers)]
            ctx.line("main_line", f"Main Segment {i + 1}", (cx, cy, nx, ny),
                     main_color, width=2.8, arrow=True)
        label_w = min(2.05, max(1.05, w / max(2, top_count)))
    elif vertical:
        start_y = y + 0.18
        centers = [(x + 0.62 + (ctx.jitter[(i + 1) % len(ctx.jitter)] - 0.5) * 0.10,
                    start_y + i * row_h) for i in range(len(stops))]
        label_w = min(w - 1.4, 4.6)
        for i, (cx, cy) in enumerate(centers[:-1]):
            ctx.line("main_line", f"Main Segment {i + 1}",
                     (cx, cy, centers[i + 1][0], centers[i + 1][1]), main_color,
                     width=3.0, arrow=True)
    else:
        usable = w - 0.8
        step = usable / max(1, len(stops) - 1) if len(stops) > 1 else 0
        centers = [(x + 0.4 + i * step + (0 if i in (0, len(stops) - 1)
                                         else (ctx.jitter[(i + 2) % len(ctx.jitter)] - 0.5)
                                         * min(0.14, step * 0.12)), line_y)
                   for i in range(len(stops))]
        label_w = min(2.05, max(1.05, step * 0.86)) if len(stops) > 1 else 2.05
        for i in range(len(centers) - 1):
            ctx.line("main_line", f"Main Segment {i + 1}",
                     (centers[i][0] + 0.16, line_y,
                      centers[i + 1][0] - 0.16, line_y),
                     main_color, width=3.0, arrow=True)

    for i, (item, (cx, cy)) in enumerate(zip(stops, centers), 1):
        node = ctx.box("stops", f"Stop {i}",
                       (cx - 0.16, cy - 0.16, 0.32, 0.32),
                       kind=MSO_SHAPE.OVAL,
                       fill=_color(theme, item.get("token", "accent")),
                       line=_color(theme, "bg"), line_w=1.2)
        label = _s(item.get("label", item.get("title", f"Stop {i}")))
        detail = _s(item.get("detail", item.get("text", "")))
        detail_h = 0.32 if variant == "line" else 0.52
        if vertical:
            lx, ly, lw = cx + 0.35, cy - 0.15, min(label_w, w - cx - 0.45)
        elif variant == "line":
            lw = min(2.05, max(1.05, step * 0.86)) if len(stops) > 1 else 2.05
            lx = min(max(cx - lw / 2, x + 0.04), x + w - lw - 0.04)
            ly = max(y + 0.04, cy - (0.86 if detail else 0.58))
        else:
            lw = label_w
            lx = min(max(cx - lw / 2, x + 0.04), x + w - lw - 0.04)
            ly = cy + 0.22 if cy < y + h * 0.46 else cy - 0.86
        ctx.text("stops", f"Stop {i} Label", (lx, ly, lw, 0.34), label,
                 size=fit_size([label], lw, 0.34, max_pt=12.5, min_pt=9.5),
                 color=theme.c("ink"), bold=True, font=ctx.font_heading,
                 align=PP_ALIGN.LEFT if vertical else PP_ALIGN.CENTER)
        if detail:
            dy = ly + (0.36 if variant == "line" else 0.32)
            ctx.text("stops", f"Stop {i} Detail", (lx, dy, lw, detail_h), detail,
                     size=fit_size([detail], lw, detail_h, max_pt=10.5, min_pt=8),
                     color=theme.c("ink_soft"), font=ctx.font_body,
                     align=PP_ALIGN.LEFT if vertical else PP_ALIGN.CENTER)
        ctx.metadata.setdefault("stop_targets", {})[node.name] = (round(cx, 4), round(cy, 4))
    if stops:
        xs = [c[0] for c in centers]
        ys = [c[1] for c in centers]
        ctx.region("stops", (min(xs) - 0.2, min(ys) - 0.2,
                             max(0.4, max(xs) - min(xs) + 0.4),
                             max(0.4, max(ys) - min(ys) + 0.4)))

    branch_from = None
    legend_rect = _bbox(ctx.W, ctx.H, x, y + h - 0.30, w, 0.26) if legend_text else None
    if branch:
        raw_from = opts.get("branch_from", opts.get(
            "branch_at", roles.get("branch_from", roles.get("branch_at"))))
        if raw_from is None:
            proof_index = next((i for i, stop in enumerate(stops)
                                if "proof" in _s(stop.get("label", stop.get("title", ""))).casefold()),
                               None)
            from_index = proof_index if proof_index is not None else min(2, len(centers) - 1)
        else:
            try:
                from_index = int(raw_from)
            except (TypeError, ValueError):
                from_index = min(2, len(centers) - 1)
        from_index = min(max(from_index, 0), len(centers) - 1)
        branch_from = from_index
        bx, by = centers[from_index]
        branch_cap = y + h - (1.02 if legend_rect else 0.72)
        if vertical:
            branch_y = min(by + row_h * 0.55, branch_cap)
            branch_y = max(branch_y, min(by + 0.42, branch_cap))
            branch_points = [(min(x + w - 0.25, bx + 1.5 + i * row_h), branch_y)
                             for i in range(len(branch))]
            ctx.line("branch_line", "Branch Stem", (bx + 0.16, by + 0.18,
                                                    branch_points[0][0], branch_y),
                     branch_color, width=2.0, arrow=True)
        else:
            spacing = 1.25 if branch_treatment == "nested" else 1.75
            anchor_y = by if variant != "line" else line_y
            branch_y = min(anchor_y + (1.30 if branch_treatment == "nested" else 1.65),
                           branch_cap)
            branch_y = max(branch_y, min(by + 0.42, branch_cap))
            branch_points = [(min(x + w - 0.25, bx + 0.45 + i * spacing), branch_y)
                             for i in range(len(branch))]
            ctx.line("branch_line", "Branch Stem", (bx, by + 0.16, bx, branch_y),
                     branch_color, width=2.0)
        for i in range(len(branch_points) - 1):
            ctx.line("branch_line", f"Branch Segment {i + 1}",
                     (branch_points[i][0] + 0.12, branch_y,
                      branch_points[i + 1][0] - 0.12, branch_y),
                     branch_color, width=2.0, arrow=True)
        label_h = min(0.38, max(0.24, y + h - branch_y - 0.44))
        detail_h = min(0.34, max(0.20, y + h - branch_y - 0.82))
        for i, (item, (cx, cy)) in enumerate(zip(branch, branch_points), 1):
            ctx.box("branch_stops", f"Branch Stop {i}",
                    (cx - 0.11, cy - 0.11, 0.22, 0.22),
                    kind=MSO_SHAPE.OVAL, fill=branch_color,
                    line=_color(theme, "bg"), line_w=1.0)
            label = _s(item.get("label", item.get("title", f"Branch {i}")))
            detail = (_s(item.get("detail", item.get("text", "")))
                      or (branch_detail if i == 1 else ""))
            ctx.text("branch_stops", f"Branch Stop {i} Label",
                     (cx - 0.78, cy + 0.14, 1.56, label_h), label,
                     size=fit_size([label], 1.56, label_h, max_pt=11, min_pt=8.5),
                     color=theme.c("ink_soft"), font=ctx.font_body,
                     align=PP_ALIGN.CENTER)
            if detail and detail.strip().casefold() != label.strip().casefold():
                ctx.text("branch_stops", f"Branch Stop {i} Detail",
                         (cx - 0.78, cy + 0.52, 1.56, detail_h), detail,
                         size=fit_size([detail], 1.56, detail_h, max_pt=10, min_pt=8),
                         color=theme.c("ink_soft"), font=ctx.font_body,
                         align=PP_ALIGN.CENTER)
        ctx.region("branch", (x, branch_y - 0.18, w, min(0.95, y + h - branch_y)))
        if _has(roles.get("branch_label")):
            ctx.region("branch_label", (x, branch_y - 0.48, w, 0.28))
    if legend_rect:
        ctx.text(legend_role or "legend", "Legend", legend_rect, legend_text,
                 size=fit_size([legend_text], legend_rect[2], legend_rect[3],
                               max_pt=11, min_pt=9),
                 color=theme.c("ink_soft"), font=ctx.font_mono,
                 anchor=MSO_ANCHOR.MIDDLE)
        for alias in ("legend", "detail"):
            if alias == legend_role or alias in roles:
                ctx.region(alias, legend_rect)
    ctx.metadata.update({
        "main_line_color": main_hex,
        "branch_line_color": branch_hex if branch else "",
        "stop_count": len(stops),
        "branch_count": len(branch),
        "direction": "vertical" if vertical else "horizontal",
        "annotation_targets": dict(ctx.metadata.get("stop_targets", {})),
        "variant": variant,
        "branch_treatment": branch_treatment,
        "branch_from": branch_from,
        "route_y": round(line_y, 4),
        "route_fraction": 0.64 if not vertical and variant == "line" else None,
        "legend": legend_text,
        "legend_rect": legend_rect,
    })
    return ctx


# --------------------------------------------------------------------------- #
# 8. periodic_taxonomy — indexed item cards
# --------------------------------------------------------------------------- #
def _periodic_taxonomy(ctx):
    theme, roles, opts = ctx.theme, ctx.roles, ctx.options
    x, y, w, h = ctx.area
    items = _items(roles.get("items") or opts.get("items"))[:12]
    if not items:
        items = [{"index": "01", "label": "Item"}]
    variant = _s(opts.get("variant") or "grid").strip().lower()
    if variant not in ("grid", "rows", "stack"):
        variant = "grid"
    bright_row = variant == "rows" and len(items) == 4
    if bright_row:
        cols, rows = 4, 1
    else:
        try:
            cols = int(opts.get("columns", math.ceil(math.sqrt(len(items)))))
            explicit_cols = "columns" in opts
        except (TypeError, ValueError):
            cols = math.ceil(math.sqrt(len(items)))
            explicit_cols = False
        if not explicit_cols:
            if variant == "stack":
                cols = 1
            elif variant == "rows":
                cols = min(len(items), max(2, math.ceil(len(items) / 2)))
            elif ctx.jitter[0] > 0.78 and len(items) > 2:
                cols = math.ceil(math.sqrt(len(items))) + 1
    cols = max(1, min(5, cols, len(items)))
    rows = 1 if bright_row else math.ceil(len(items) / cols)
    gap = (0.18 + ctx.jitter[1] * 0.08 if bright_row else 0.13 + ctx.jitter[1] * 0.08)
    repeat = _clamp_count(opts.get("repeat", 2), 2, 1, 6)
    group_values = _items(_role_value(roles, "groups") or opts.get("groups"))
    group_count = math.ceil(len(items) / repeat) if group_values or "repeat" in opts else 0
    if bright_row and not group_values:
        group_count = 0
    band_h = 0.22 if group_count else 0.0
    trick_value = _role_value(roles, "trick", "detail", "legend")
    if not _has(trick_value):
        trick_value = opts.get("trick", opts.get("detail", opts.get("legend")))
    trick_text = _s(_plain_text(trick_value))
    if bright_row and not trick_text:
        details = [_s(item.get("detail", item.get("text", ""))) for item in items]
        trick_text = "  ·  ".join(dict.fromkeys(text for text in details if text))
    if bright_row:
        trick_role = _role_key(roles, "trick", "detail", "legend")
        if not trick_role:
            trick_role = next((key for key in ("trick", "detail", "legend") if key in opts),
                              "trick")
    else:
        trick_role = "legend"
    footer_h = 0.34 if bright_row and trick_text else 0.0
    card_w = (w - gap * (cols - 1)) / cols
    if bright_row:
        card_h = min(3.60, max(1.80, h - band_h - footer_h - 0.32))
        grid_h = card_h
        gy = y + band_h + max(0.0, (h - band_h - footer_h - card_h) / 2)
    else:
        card_h = min(1.62, (h - band_h - gap * (rows - 1)) / rows)
        grid_h = card_h * rows + gap * (rows - 1)
        gy = y + band_h + max(0.0, (h - band_h - grid_h) / 2)
    if group_count:
        slot = w / group_count
        for g in range(group_count):
            source = group_values[g] if g < len(group_values) else {}
            label = _s(source.get("label", source.get("text", f"GROUP {g + 1:02d}")))
            gx = x + g * slot
            ctx.text("item_groups", f"Group {g + 1}", (gx, y, slot, band_h), label,
                     size=9.5, color=theme.c("accent2"), bold=True,
                     font=ctx.font_mono, anchor=MSO_ANCHOR.MIDDLE)
        for alias in ("groups", "item_groups"):
            ctx.region(alias, (x, y, w, band_h))
    palette = [_s(token) for token in (getattr(theme, "chart_palette", None) or ())][:4]
    if len(palette) < 4:
        palette = ["accent", "accent2", "ok", "warn"]
    palette_offset = int(ctx.jitter[0] * len(palette))
    card_tokens = [palette[(palette_offset + i) % len(palette)] for i in range(4)]
    for i, item in enumerate(items):
        row, col = divmod(i, cols)
        cx = x + col * (card_w + gap)
        cy = gy + row * (card_h + gap)
        rect = (cx, cy, card_w, card_h)
        index = _s(item.get("index", f"{i + 1:02d}"))
        if bright_row:
            token = _s(item.get("token", card_tokens[i]))
            on_fill = _best_text_on(theme, token)
            ctx.box("items", f"Item Card {i + 1}", rect,
                    fill=_color(theme, token, "accent"), line=_color(theme, "bg"),
                    line_w=1.0, radius=getattr(ctx.style, "card_radius", 0.02))
            ctx.text("items", f"Item Index {i + 1}",
                     (cx + 0.14, cy + 0.10, card_w - 0.28, 0.24), index,
                     size=10.5, color=on_fill, bold=True, font=ctx.font_mono)
            symbol = _s(item.get("symbol", item.get("label", index)))
            ctx.text("items", f"Item Symbol {i + 1}",
                     (cx + 0.12, cy + 0.40, card_w - 0.24, 1.30), symbol,
                     size=fit_size([symbol], card_w - 0.24, 1.30, max_pt=46, min_pt=26),
                     color=on_fill, bold=True, font=ctx.font_heading,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            caption = _s(item.get("detail", item.get("text", "")))
            if caption.strip().casefold() != symbol.strip().casefold():
                ctx.text("items", f"Item Label {i + 1}",
                         (cx + 0.12, cy + 1.86, card_w - 0.24, 0.58), caption,
                         size=fit_size([caption], card_w - 0.24, 0.58,
                                       max_pt=17, min_pt=11),
                         color=on_fill, bold=True, font=ctx.font_body,
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            ctx.line("card_rules", f"Card Rule {i + 1}",
                     (cx + 0.14, cy + card_h - 0.34,
                      cx + card_w - 0.14, cy + card_h - 0.34), on_fill, width=1.1)
            continue
        token = _s(item.get("token", "tint" if i % 2 == 0 else "tint2"))
        ctx.box("items", f"Item Card {i + 1}", rect,
                fill=_color(theme, token, "tint"),
                line=_color(theme, "ink_soft"), line_w=0.7,
                radius=getattr(ctx.style, "card_radius", 0.02))
        ctx.text("items", f"Item Index {i + 1}",
                 (cx + 0.10, cy + 0.07, card_w - 0.20, 0.28), index,
                 size=10.5, color=theme.c("accent2"), bold=True,
                 font=ctx.font_mono)
        label = _s(item.get("label", item.get("title", "")))
        ctx.text("items", f"Item Label {i + 1}",
                 (cx + 0.10, cy + 0.37, card_w - 0.20, 0.48), label,
                 size=fit_size([label], card_w - 0.20, 0.48, max_pt=14, min_pt=9.5),
                 color=theme.c("ink"), bold=True, font=ctx.font_heading,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        detail = _s(item.get("detail", item.get("text", "")))
        if detail:
            ctx.text("items", f"Item Detail {i + 1}",
                     (cx + 0.10, cy + 0.90, card_w - 0.20,
                      max(0.25, card_h - 1.0)), detail,
                     size=fit_size([detail], card_w - 0.20,
                                   max(0.25, card_h - 1.0), max_pt=10.5, min_pt=8),
                     color=theme.c("ink_soft"), font=ctx.font_body,
                     align=PP_ALIGN.CENTER)
    ctx.region("items", (x, gy, w, grid_h))
    trick_rect = None
    if bright_row:
        if trick_text:
            trick_rect = _bbox(ctx.W, ctx.H, x, gy + grid_h + 0.10, w, 0.26)
            ctx.text(trick_role, "Trick Line", trick_rect, trick_text,
                     size=fit_size([trick_text], trick_rect[2], trick_rect[3],
                                   max_pt=12, min_pt=9),
                     color=theme.c("ink_soft"), font=ctx.font_mono)
            for alias in ("trick", "detail", "legend"):
                if alias == trick_role or alias in roles:
                    ctx.region(alias, trick_rect)
    elif _has(roles.get("legend") or opts.get("legend")):
        ly = min(ctx.H - 0.36, gy + grid_h + 0.10)
        legend = roles.get("legend") or opts.get("legend")
        ctx.text("legend", "Legend", (x, ly, w, 0.26), legend,
                 size=10, color=theme.c("ink_soft"), font=ctx.font_mono)
        ctx.region("legend", (x, ly, w, 0.26))
    ctx.metadata.update({
        "item_count": len(items),
        "grid": (cols, rows),
        "annotation_targets": {"items": (x, gy, w, grid_h)},
        "variant": variant,
        "repeat": repeat,
        "group_count": group_count,
        "card_style": "bright" if bright_row else "indexed",
        "card_tokens": tuple(card_tokens) if bright_row else (),
        "trick": trick_text if bright_row else "",
        "trick_rect": trick_rect,
    })
    return ctx


_BUILDERS = {
    "editorial_redline": _editorial_redline,
    "data_spotlight": _data_spotlight,
    "newspaper_pastiche": _newspaper_pastiche,
    "meta_infographic": _meta_infographic,
    "terminal_transcript": _terminal_transcript,
    "negative_space": _negative_space,
    "narrative_transit": _narrative_transit,
    "periodic_taxonomy": _periodic_taxonomy,
}


def build_editorial_layout(slide, theme, style, concept_name, roles, options,
                           *, seed=""):
    """Draw one editorial/narrative/data concept and return its layout plan.

    ``roles`` maps role names to text (or structured) content and ``options``
    carries concept-specific data. Neither is modified. Unknown concepts raise
    ``ValueError`` with the supported list; all geometry stays inside the slide.
    """
    concept = _s(concept_name).strip().lower()
    if concept not in _BUILDERS:
        raise ValueError(f"Unknown editorial concept {concept_name!r}. "
                         f"Valid: {', '.join(CONCEPTS)}.")
    role_map = _roles_map(roles)
    opts = copy.deepcopy(dict(options)) if isinstance(options, dict) else {}
    W, H = _slide_size(slide)
    area = _area(opts, W, H)
    ctx = _Ctx(slide, theme, style, role_map, opts, area, seed, concept)
    ctx.metadata.setdefault("annotation_targets", {})
    _generic_regions(ctx)
    ctx = _BUILDERS[concept](ctx)
    ctx.metadata["concept"] = concept
    ctx.metadata["seed"] = ctx.seed
    ctx.metadata["shape_names"] = tuple(dict.fromkeys(
        name for names in ctx.rec.names.values() for name in names))
    return _make_plan(concept, ctx.regions, ctx.rec.freeze(), ctx.metadata, ctx.seed)


__all__ = ["CONCEPTS", "build_editorial_layout"]
