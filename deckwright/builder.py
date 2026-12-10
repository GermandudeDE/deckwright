"""The slide builder: intent in, geometry out.

An agent never touches coordinates here. It says "a KPI slide with these
numbers" or "a split slide, text left, photo right, query 'wind turbine'",
and this module owns every inch: margins, title bands, accent rules, auto-fit
type, card grids, cover-cropped pictures, credit lines and page numbers.

Every method returns the raw ``slide`` so a caller can post-edit, and every
method takes an optional ``note`` that lands in the speaker notes.
"""

from __future__ import annotations

from contextlib import contextmanager
import copy
import math
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from . import charts as charts_mod
from . import images as images_mod
from . import maps as maps_mod
from . import visuals as visuals_mod
from .fit import fit_size
from .diagrams import draw_process
from .theme import Theme, get_theme, rgb
from .styles import DeckStyle, customize_style, get_style
from .motion import (apply_animation, apply_transition, normalize_animation,
                     normalize_transition)
from .structure import (SectionTracker, add_structured_slide,
                        configure_layouts)

W16, H9 = 13.333, 7.5          # widescreen inches
M = 0.62                       # page margin
CW = W16 - 2 * M               # content width
GAP = 0.35


class BuilderError(ValueError):
    """Raised with a message an agent can act on."""


def _in(x: float):
    return Inches(x)


class DeckBuilder:
    """Builds one deck, one archetype per call."""

    def __init__(self, theme: str | Theme | None = None, footer: str = "",
                 widescreen: bool = True, deck_title: str = "",
                 author: str = "", language: str = "en-US",
                 style: str | DeckStyle | None = None,
                 style_options: dict | None = None,
                 transition=None, animation=None):
        self.theme = theme if isinstance(theme, Theme) else get_theme(theme)
        try:
            self.style = customize_style(style or self.theme.default_style,
                                         style_options)
            self.transition = normalize_transition(transition)
            self.animation = normalize_animation(animation)
        except ValueError as exc:
            raise BuilderError(str(exc)) from exc
        self.footer_text = footer
        self.deck_title = deck_title
        self.language = (language or "en-US").strip() or "en-US"
        self.prs = Presentation()
        if not widescreen:
            raise BuilderError(
                "This layout engine targets 16:9 only. The 'widescreen': false "
                "(4:3) path placed content outside a 10-inch slide, so it is "
                "rejected rather than emitted broken. Remove the key (or set "
                "it true) to build a 16:9 deck.")
        self.prs.slide_width, self.prs.slide_height = _in(W16), _in(H9)
        self.W, self.H = W16, H9
        self._n = 0
        self._section = 0
        self._footers = []
        self._inject_theme()
        configure_layouts(self.prs)
        self.sections = SectionTracker(self.prs)
        self.section_tracker = self.sections
        cp = self.prs.core_properties
        if deck_title:
            cp.title = deck_title
        if author:
            cp.author = author

    @contextmanager
    def theme_context(self, theme=None):
        """Temporarily apply a per-slide theme; always restore the deck theme."""
        previous = self.theme
        if theme is not None:
            try:
                self.theme = theme if isinstance(theme, Theme) else get_theme(theme)
            except (ValueError, TypeError, AttributeError) as exc:
                raise BuilderError(str(exc)) from exc
        try:
            yield self.theme
        finally:
            self.theme = previous

    @contextmanager
    def style_context(self, style=None, options=None):
        """Temporarily apply a per-slide style; always restore the deck style."""
        previous = self.style
        if style is not None or options is not None:
            try:
                self.style = customize_style(style if style is not None else previous,
                                             options)
            except ValueError as exc:
                raise BuilderError(str(exc)) from exc
        try:
            yield self.style
        finally:
            self.style = previous

    def apply_motion(self, slide, transition=None, animation=None) -> None:
        """Apply native motion to a finished slide (library API)."""
        try:
            apply_transition(slide, transition)
            apply_animation(slide, animation)
        except ValueError as exc:
            raise BuilderError(str(exc)) from exc

    def request_sections(self):
        """Explicitly emit a section list even without a divider slide."""
        self.sections.request()
        return self

    # ------------------------------------------------------------------ #
    # primitives
    # ------------------------------------------------------------------ #

    @property
    def slide_count(self) -> int:
        return self._n

    def _inject_theme(self) -> None:
        """Write the deck's palette and fonts into the presentation theme.

        After this the Design tab, the color pickers and any text the user
        types inherit the deck's look, and slides added by hand in
        PowerPoint match the deck (theme colors + master background).
        """
        import re

        from pptx.opc.constants import RELATIONSHIP_TYPE as RT

        master = self.prs.slide_masters[0]
        try:
            theme_part = master.part.part_related_by(RT.THEME)
        except (KeyError, ValueError):
            return
        t = self.theme
        accents = [t.accent, t.accent2, *t.chart_palette]
        scheme = (
            '<a:clrScheme name="Deckwright ' + t.name + ' ' + self.style.name + '">'
            f'<a:dk1><a:srgbClr val="{t.ink[1:]}"/></a:dk1>'
            f'<a:lt1><a:srgbClr val="{t.bg[1:]}"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{t.ink_soft[1:]}"/></a:dk2>'
            f'<a:lt2><a:srgbClr val="{t.tint[1:]}"/></a:lt2>'
            + "".join(
                f'<a:accent{i}><a:srgbClr val="{c[1:]}"/></a:accent{i}>'
                for i, c in enumerate(accents[:6], 1))
            + f'<a:hlink><a:srgbClr val="{t.accent[1:]}"/></a:hlink>'
              f'<a:folHlink><a:srgbClr val="{t.ink_soft[1:]}"/></a:folHlink>'
            + '</a:clrScheme>')
        xml = theme_part.blob.decode("utf-8")
        xml = re.sub(r"<a:clrScheme.*?</a:clrScheme>", scheme, xml,
                     flags=re.S)
        xml = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*(")',
                     rf"\g<1>{t.font_heading}\2", xml)
        xml = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*(")',
                     rf"\g<1>{t.font_body}\2", xml)
        try:
            theme_part._blob = xml.encode("utf-8")
        except AttributeError:  # pragma: no cover - XmlPart variants
            return
        # the master's ground too, so hand-added slides match the deck
        try:
            master.background.fill.solid()
            master.background.fill.fore_color.rgb = self.theme.c("bg")
        except (AttributeError, ValueError):
            pass

    def _blank(self, bg: str = "bg", variant: str = "content",
               frame=None, section=None):
        slide = add_structured_slide(self.prs, frame or "content")
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = self.theme.c(bg)
        visuals_mod.apply_background(slide, self.theme, self.style, variant)
        self._n += 1
        self.sections.track(slide, frame=frame, name=section)
        return slide

    def _notes(self, slide, note: str) -> None:
        if note:
            slide.notes_slide.notes_text_frame.text = str(note)

    def _tb(self, slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, name=""):
        tb = slide.shapes.add_textbox(_in(x), _in(y), _in(w), _in(h))
        if name:
            tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        return tf

    def _tag_lang(self, run) -> None:
        """Stamp the document language on a run.

        PowerPoint's spell-check and screen readers both key off this; without
        it a deck inherits whatever locale built it.
        """
        run._r.get_or_add_rPr().set("lang", self.language)

    @staticmethod
    def _set_alt(shape, text: str) -> None:
        """Give a picture, chart or table a real description.

        Screen readers announce cNvPr/@descr as the object's alt text; a deck
        built without it is unreadable to anyone using assistive technology.
        """
        c_nv_pr = shape._element.find(".//" + qn("p:cNvPr"))
        if c_nv_pr is None:
            return
        c_nv_pr.set("descr", text[:250])
        if not c_nv_pr.get("name"):
            c_nv_pr.set("name", text[:60])

    def _alt_text(self, spec, hit: dict | None) -> str:
        """Description for a placed picture: explicit alt wins, else the
        subject from the search hit, else the credit line."""
        if isinstance(spec, dict):
            given = str(spec.get("alt") or "").strip()
            if given:
                return given
        title = str((hit or {}).get("title") or "").strip()
        if title.lower().startswith("file:"):
            title = title[5:].strip()
        title = title.rsplit(".", 1)[0].replace("_", " ").strip()
        if not title and isinstance(spec, dict):
            title = str(spec.get("query") or "").strip()
        credit = self._last_credit
        if title and credit:
            return f"{title} — {credit}"
        return title or credit or "Illustration"

    @staticmethod
    def _chart_alt(chart_type: str, series) -> str:
        """A spoken description of a native chart for screen readers."""
        names = [str(s.get("name") or "") for s in (series or [])
                 if isinstance(s, dict)]
        names = [n for n in names if n]
        label = str(chart_type).replace("_", " ")
        if names:
            return f"{label} chart: {', '.join(names[:4])}"[:200]
        return f"{label} chart"

    def _para(self, tf, text, *, font=None, size=14.0, color="ink",
              bold=False, italic=False, align=PP_ALIGN.LEFT,
              space_before=0.0, space_after=0.0, first=False):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = align
        if space_before:
            p.space_before = Pt(space_before)
        if space_after:
            p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = str(text)
        self._tag_lang(run)
        f = run.font
        f.name = font or self.theme.font_body
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = (rgb(color) if str(color).startswith("#")
                       else self.theme.c(color))
        return p

    def _bullet(self, tf, text, level=0, size=14.0, first=False,
                space_before=8.0, ground="bg"):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        if space_before and not first:
            p.space_before = Pt(space_before)
        marker = "•  " if level == 0 else "    –  "
        mk = p.add_run()
        mk.text = marker
        mk.font.name = self.theme.font_body
        mk.font.size = Pt(size)
        mk.font.color.rgb = self.theme.c(self._legible("accent", ground))
        self._tag_lang(mk)
        run = p.add_run()
        run.text = str(text)
        run.font.name = self.theme.font_body
        run.font.size = Pt(size)
        run.font.color.rgb = self.theme.c("ink")
        self._tag_lang(run)
        return p

    def _rule(self, slide, x, y, w, h, color="accent"):
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _in(x), _in(y),
                                    _in(w), _in(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = (
            rgb(color) if str(color).startswith("#") else self.theme.c(color))
        sh.line.fill.background()
        sh.shadow.inherit = False
        return sh

    @staticmethod
    def _lum(hex_str: str) -> float:
        r, g, b = (int(hex_str[i:i + 2], 16) for i in (1, 3, 5))
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    def _dark_token(self) -> str:
        """The darker of bg/ink: the right scrim color for any theme."""
        return "bg" if self._lum(self.theme.bg) < self._lum(self.theme.ink) \
            else "ink"


    @staticmethod
    def _contrast(a: str, b: str) -> float:
        """WCAG contrast ratio between two ``#RRGGBB`` strings."""
        def lum(h: str) -> float:
            def ch(v: int) -> float:
                x = v / 255.0
                return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4
            r, g, b_ = (int(h[i:i + 2], 16) for i in (1, 3, 5))
            return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b_)

        hi, lo = max(lum(a), lum(b)), min(lum(a), lum(b))
        return (hi + 0.05) / (lo + 0.05)

    def _legible(self, token: str, ground: str) -> str:
        """*token*, or 'ink' when it would fail WCAG AA on *ground*."""
        hexes = self.theme.hexes()
        if self._contrast(hexes[token], hexes[ground]) < 4.5:
            return "ink"
        return token

    def _on_hex(self, ground_hex: str) -> str:
        """Readable hex color: theme ink/ground, or black/white when both miss AA."""
        hexes = self.theme.hexes()
        ink, bg = hexes["ink"], hexes["bg"]
        value = ink if self._contrast(ink, ground_hex) >= \
            self._contrast(bg, ground_hex) else bg
        if self._contrast(value, ground_hex) >= 4.5:
            return value
        return "#000000" if self._contrast("#000000", ground_hex) >= \
            self._contrast("#FFFFFF", ground_hex) else "#FFFFFF"

    def _scrim(self, slide, x, y, w, h, color=None, opacity: float = 70):
        """A translucent rectangle: darkens a photo without hiding it."""
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _in(x), _in(y),
                                    _in(w), _in(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = self.theme.c(color or self._dark_token())
        sh.line.fill.background()
        sh.shadow.inherit = False
        from lxml import etree
        from pptx.oxml.ns import qn
        srgb = sh._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", str(int(opacity * 1000)))
        return sh

    def _panel(self, slide, x, y, w, h, fill="bg_alt", radius=None):
        radius = self.style.panel_radius if radius is None else radius
        shape_type = MSO_SHAPE.RECTANGLE if radius == 0 else \
            MSO_SHAPE.ROUNDED_RECTANGLE
        sh = slide.shapes.add_shape(shape_type, _in(x), _in(y), _in(w), _in(h))
        if radius:
            try:
                sh.adjustments[0] = radius
            except (IndexError, ValueError):
                pass
        sh.fill.solid()
        sh.fill.fore_color.rgb = self.theme.c(fill)
        sh.line.fill.background()
        sh.shadow.inherit = False
        return sh

    def _display(self, text) -> str:
        value = str(text)
        return value.upper() if self.style.title_upper else value

    @staticmethod
    def _align(name: str):
        return PP_ALIGN.CENTER if name == "center" else PP_ALIGN.LEFT

    def _font(self, role: str) -> str:
        return getattr(self.theme, f"font_{role}")

    def _kicker(self, text) -> str:
        return (f"{self.style.kicker_prefix}{str(text).upper()}"
                f"{self.style.kicker_suffix}")

    def _head(self, slide, title, kicker: str | None = None) -> float:
        """Style-aware title band; returns the y where body content starts."""
        st, align = self.style, self._align(self.style.head_align)
        y = st.title_y
        if kicker:
            self._para(self._tb(slide, M, y, CW, 0.32,
                                name="Deckwright Kicker"), self._kicker(kicker),
                       font=self.theme.font_mono, size=self.style.kicker_pt, color="accent",
                       bold=True, align=align, first=True)
            y += st.kicker_gap
        shown = self._display(title)
        inset = 0.18 if st.head_rule in {"brackets", "frame"} else 0.0
        title_x, title_w = M + inset, CW - 2 * inset
        size = fit_size([shown], title_w, st.title_box_h, max_pt=st.title_max_pt,
                        min_pt=st.title_min_pt)
        title_h = min(st.title_box_h, size / 72 * 1.32)
        if st.head_rule == "frame":
            band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _in(M),
                                          _in(y - 0.08), _in(CW),
                                          _in(title_h + 0.20))
            band.fill.background()
            band.line.color.rgb = self.theme.c("accent")
            band.line.width = Pt(1.25)
            band.shadow.inherit = False
        self._para(self._tb(slide, title_x, y, title_w,
                            max(0.9, st.title_box_h),
                            name="Deckwright Title"), shown,
                   font=self._font(st.title_font), size=size, bold=True,
                   align=align, first=True)
        rule_y = y + title_h
        if st.head_rule == "hairline":
            self._rule(slide, M, rule_y + 0.10, CW, 0.022, color="bg_alt")
            accent_x = M + (CW - 0.72) / 2 if align == PP_ALIGN.CENTER else M
            self._rule(slide, accent_x, rule_y + 0.075, 0.72, 0.045)
        elif st.head_rule == "thick":
            self._rule(slide, M, rule_y + 0.08, CW, 0.09)
        elif st.head_rule == "double":
            self._rule(slide, M, rule_y + 0.075, CW, 0.022)
            self._rule(slide, M, rule_y + 0.125, CW, 0.022, color="bg_alt")
        elif st.head_rule == "brackets":
            self._rule(slide, M, y, 0.045, title_h)
            self._rule(slide, M + CW - 0.045, y, 0.045, title_h)
            self._rule(slide, M, rule_y + 0.08, CW, 0.022, color="bg_alt")
        elif st.head_rule == "offset":
            self._rule(slide, M, rule_y + 0.08, CW, 0.025, color="bg_alt")
            self._rule(slide, M + 0.18, rule_y + 0.135, CW * 0.62, 0.07,
                       color="accent2")
        return rule_y + st.head_gap

    def _footer(self, slide):
        mode = self.style.footer_mode
        if mode == "none":
            return
        width = 1.6 if mode == "technical" else 1.2
        tf = self._tb(slide, self.W - M - width, self.style.footer_y,
                      width, 0.28, name="Deckwright Footer")
        p = self._para(tf, f"{self._n:02d}", font=self.theme.font_mono,
                       size=self.style.footer_pt, color="ink_soft", align=PP_ALIGN.RIGHT,
                       first=True)
        self._footers.append((p.runs[0], self._n, mode))
        if self.footer_text:
            tf = self._tb(slide, M, self.style.footer_y,
                          self.W - 2 * M - width - 0.2, 0.42,
                          name="Deckwright Footer Text")
            self._para(tf, self.footer_text, size=self.style.footer_pt, color="ink_soft",
                       first=True)

    def _image(self, slide, spec, x, y, w, h, credit: bool = True,
               centering=(0.5, 0.5)) -> str:
        """Resolve *spec*, cover-crop, place at x/y/w/h. Returns credit text."""
        try:
            path, hit = images_mod.resolve(spec)
            cropped = images_mod.cover_crop(path, w, h, centering=centering)
            cropped = images_mod.treat_image(cropped, self.style.image_treatment,
                                             self.theme)
            pic = slide.shapes.add_picture(str(cropped), _in(x), _in(y),
                                           _in(w), _in(h))
            self._last_credit = self._credit_text(hit)
            self._set_alt(pic, self._alt_text(spec, hit))
            return self._last_credit
        except images_mod.ImageError as exc:
            fb = spec.get("fallback") if isinstance(spec, dict) else None
            if fb != "placeholder":
                raise
            self._panel(slide, x, y, w, h, fill="bg_alt")
            query = str(spec.get("query", "image") if isinstance(spec, dict) else spec)
            tf = self._tb(slide, x + 0.3, y + h / 2 - 0.55, w - 0.6, 1.1)
            self._para(tf, query, font=self.theme.font_mono, size=13,
                       color="ink", first=True)
            self._para(tf, f"image unavailable: {exc}"[:110], size=9,
                       color=self._legible("ink_soft", "bg_alt"))
            self._last_credit = ""
            return ""

    def _credit_text(self, hit: dict) -> str:
        parts = []
        if hit.get("artist"):
            parts.append(f"Photo: {hit['artist']}")
        if hit.get("license"):
            parts.append(str(hit["license"]))
        src = hit.get("source", "")
        if src in ("wikimedia",):
            parts.append("via Wikimedia Commons")
        elif src in ("pexels",):
            parts.append("via Pexels")
        return "  ·  ".join(parts)[:160]

    def _credit_line(self, slide, text: str, x, y, w):
        if not text:
            return
        tf = self._tb(slide, x, y, w, 0.38)
        self._para(tf, text, font=self.theme.font_mono, size=9,
                    color="ink_soft", first=True)

    @staticmethod
    def _as_items(body) -> list:
        """Normalize a 'body' argument to a list of (text, level) items."""
        if isinstance(body, str):
            return [(body, 0)]
        out = []
        for item in body:
            out.append(tuple(item) if isinstance(item, (list, tuple)) else (item, 0))
        return out

    # ------------------------------------------------------------------ #
    # slide archetypes
    # ------------------------------------------------------------------ #
    def title_slide(self, title: str, subtitle: str = "", kicker: str = "",
                    image=None, image_style: str = "side", note: str = ""):
        slide = self._blank(variant="cover", frame="title")
        st, shown = self.style, self._display(title)
        if st.cover_layout != "classic":
            return self._identity_title_slide(slide, title, subtitle, kicker,
                                              image, image_style, note)
        st, shown = self.style, self._display(title)
        font, align = self._font(st.title_font), self._align(st.cover_align)
        light = "bg" if self._dark_token() == "ink" else "ink"

        def rule(x, width, y, rule_w):
            if align == PP_ALIGN.CENTER:
                x += max(0.0, (width - rule_w) / 2)
            self._rule(slide, x, y, rule_w, 0.05)

        if image and str(image_style).strip().lower() == "full":
            self._image(slide, image, 0, 0, self.W, self.H, credit=False)
            self._scrim(slide, 0, 0, self.W, self.H, opacity=74)
            self._rule(slide, 0, 0, 0.22, self.H)
            x, width, y = M + 0.25, CW - 1.2, 2.15
            if kicker:
                self._para(self._tb(slide, x, y, width, 0.34,
                                    name="Deckwright Kicker"),
                           self._kicker(kicker), font=self.theme.font_mono,
                           size=st.kicker_pt, color=light, bold=True, align=align,
                           first=True)
                y += 0.52
            size = fit_size([shown], width, 2.2, max_pt=st.cover_max_pt,
                            min_pt=st.cover_min_pt)
            self._para(self._tb(slide, x, y, width, 2.2,
                                name="Deckwright Title"), shown, font=font,
                       size=size, bold=True, color=light, align=align,
                       first=True)
            y += size / 72 * 1.3 * max(1, math.ceil(
                len(shown) / (width * 72 / (size * 0.52)))) + 0.22
            rule(x, width, min(y, 5.7), st.cover_rule_w)
            if subtitle:
                self._para(self._tb(slide, x, min(y + 0.32, 5.9),
                                    width if align == PP_ALIGN.CENTER else width - 0.8,
                                    1.0), subtitle, size=16,
                           color=light, align=align, first=True)
        elif image:
            iw = 5.7
            self._image(slide, image, self.W - iw, 0, iw, self.H, credit=False)
            width, y = self.W - iw - 2 * M - 0.2, 1.7
            if kicker:
                self._para(self._tb(slide, M, y, width, 0.32,
                                    name="Deckwright Kicker"),
                           self._kicker(kicker), font=self.theme.font_mono,
                           size=st.kicker_pt - .5, color="accent", bold=True, align=align,
                           first=True)
                y += 0.44
            size = fit_size([shown], width, 2.6,
                            max_pt=st.cover_side_max_pt or st.cover_max_pt,
                            min_pt=st.cover_min_pt)
            self._para(self._tb(slide, M, y, width, 2.4,
                                name="Deckwright Title"), shown, font=font,
                       size=size, bold=True, align=align, first=True)
            y += size / 72 * 1.3 * max(1, math.ceil(
                len(shown) / (width * 72 / (size * 0.52)))) + 0.18
            rule(M, width, min(y, 5.6), min(0.72, st.cover_rule_w))
            if subtitle:
                self._para(self._tb(slide, M, min(y + 0.3, 5.8), width, 1.1),
                           subtitle, size=15.5, color="ink_soft", align=align,
                           first=True)
        else:
            width, y = (CW if align == PP_ALIGN.CENTER else CW - 1.0), 2.35
            if kicker:
                self._para(self._tb(slide, M, y, CW, 0.34,
                                    name="Deckwright Kicker"),
                           self._kicker(kicker), font=self.theme.font_mono,
                           size=st.kicker_pt, color="accent", bold=True, align=align,
                           first=True)
                y += 0.52
            size = fit_size([shown], width, 1.9,
                            max_pt=st.cover_plain_max_pt or st.cover_max_pt,
                            min_pt=st.cover_min_pt)
            self._para(self._tb(slide, M, y, width, 1.9,
                                name="Deckwright Title"), shown, font=font,
                       size=size, bold=True, align=align, first=True)
            y += size / 72 * 1.3 * max(1, math.ceil(
                len(shown) / (width * 72 / (size * 0.52)))) + 0.2
            rule(M, width, min(y, 5.4), st.cover_rule_w)
            if subtitle:
                self._para(self._tb(slide, M, min(y + 0.32, 5.7),
                                    width if align == PP_ALIGN.CENTER else width - 0.5,
                                    1.0), subtitle, size=16,
                           color="ink_soft", align=align, first=True)
        self._notes(slide, note)
        return slide

    def section_slide(self, title: str, subtitle: str = "", note: str = ""):
        slide = self._blank(variant="section", frame="section", section=title)
        self._section += 1
        st, shown = self.style, self._display(title)
        font = self._font(st.title_font)
        if st.section_mode == "block":
            width = st.section_width
            self._rule(slide, 0, 0, width, self.H)
            tf = self._tb(slide, 0.6, 2.45, max(1.0, width - 1.1), 1.6)
            self._para(tf, f"{self._section:02d}", font=self.theme.font_mono,
                       size=72, color=self._on_hex(self.theme.accent),
                       bold=True, first=True)
            title_x = width + 0.7
            title_w = self.W - title_x - M
            size = fit_size([shown], title_w, 1.7, max_pt=st.title_max_pt,
                            min_pt=st.title_min_pt)
            tf = self._tb(slide, title_x, 2.5, title_w, 1.6,
                          name="Deckwright Title")
            self._para(tf, shown, font=font, size=size, bold=True, first=True)
            if subtitle:
                tf = self._tb(slide, title_x, 2.5 + size / 72 * 1.35 + 0.18,
                              title_w, 1.0)
                self._para(tf, subtitle, size=16, color="ink_soft", first=True)
        elif st.section_mode == "line":
            self._rule(slide, M, 1.72, CW, 0.045)
            tf = self._tb(slide, M, 1.98, 1.2, 0.5)
            self._para(tf, f"{self._section:02d}", font=self.theme.font_mono,
                       size=26, color="accent", bold=True, first=True)
            size = fit_size([shown], CW, 1.5, max_pt=st.title_max_pt,
                            min_pt=st.title_min_pt)
            tf = self._tb(slide, M, 2.62, CW, 1.5, name="Deckwright Title")
            self._para(tf, shown, font=font, size=size, bold=True, first=True)
            if subtitle:
                tf = self._tb(slide, M, 2.62 + size / 72 * 1.35 + 0.22,
                              CW, 0.8)
                self._para(tf, subtitle, size=16, color="ink_soft", first=True)
        else:
            tf = self._tb(slide, M, 1.86, 1.2, 0.5)
            self._para(tf, f"{self._section:02d}", font=self.theme.font_mono,
                       size=24, color="accent", bold=True, first=True)
            size = fit_size([shown], CW, 1.5, max_pt=st.title_max_pt,
                            min_pt=st.title_min_pt)
            tf = self._tb(slide, M, 2.52, CW, 1.5, name="Deckwright Title")
            self._para(tf, shown, font=font, size=size, bold=True, first=True)
            if subtitle:
                tf = self._tb(slide, M, 2.52 + size / 72 * 1.35 + 0.22,
                              CW, 0.8)
                self._para(tf, subtitle, size=16, color="ink_soft", first=True)
        self._notes(slide, note)
        return slide

    def bullets_slide(self, title: str, bullets, note: str = ""):
        slide = self._blank(frame="bullets")
        top = self._head(slide, title)
        items = self._as_items(bullets)
        size = fit_size(items, CW - 0.4, self.style.body_bottom - top,
                        max_pt=self.style.bullets_max_pt, min_pt=13)
        tf = self._tb(slide, M, top, CW - 0.4, self.style.body_bottom - top)
        for i, (text, level) in enumerate(items):
            self._bullet(tf, text, level=int(level), size=size, first=(i == 0))
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def cards_slide(self, title: str, cards, note: str = ""):
        """2-3 header-striped cards: the dominant content idiom when a
        slide contrasts two or three facets of one thing."""
        slide = self._blank(frame="cards")
        top = self._head(slide, title)
        if not isinstance(cards, (list, tuple)) or not 2 <= len(cards) <= 3:
            raise BuilderError("cards needs 2-3 cards: "
                               "[{'title': str, 'items': [str | ['str', 1]]}].")
        n = len(cards)
        card_w = (CW - GAP * (n - 1)) / n
        card_h = self.style.body_bottom - top
        header_h = self.style.card_header_h
        for i, card in enumerate(cards):
            if not isinstance(card, dict) or "title" not in card:
                raise BuilderError(
                    f"card[{i}] must be a dict with 'title' and 'items'.")
            x = M + i * (card_w + GAP)
            self._panel(slide, x, top, card_w, card_h,
                        fill="tint" if i % 2 == 0 else "tint2",
                        radius=self.style.card_radius)
            header_color = self.theme.series_color(i)
            if self.style.card_radius:
                header = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, _in(x), _in(top),
                    _in(card_w), _in(header_h))
                header.adjustments[0] = self.style.card_radius
                header.fill.solid()
                header.fill.fore_color.rgb = rgb(header_color)
                header.line.fill.background()
                header.shadow.inherit = False
                self._rule(slide, x, top + header_h / 2, card_w,
                           header_h / 2, color=header_color)
            else:
                self._rule(slide, x, top, card_w, header_h,
                           color=header_color)
            pad = self.style.card_pad
            title_h = min(0.44, max(0.36, header_h - 0.10))
            title_y = top + max(0.06, min(0.10, header_h - title_h - 0.04))
            title_size = fit_size([(str(card["title"]), 0)],
                                  card_w - 2 * pad, title_h,
                                  max_pt=16.5, min_pt=11)
            tf = self._tb(slide, x + pad, title_y, card_w - 2 * pad, title_h)
            self._para(tf, card["title"], font=self.theme.font_heading,
                       size=title_size, bold=True,
                       color=self._on_hex(self.theme.series_color(i)),
                       first=True)
            items = self._as_items(card.get("items", []))
            gap = self.style.card_body_gap
            body_top = top + header_h + gap
            body_h = card_h - header_h - gap - 0.25
            size = fit_size(items, card_w - 2 * pad, body_h,
                            max_pt=16.5, min_pt=12)
            tf = self._tb(slide, x + pad, body_top, card_w - 2 * pad, body_h)
            for j, (text, level) in enumerate(items):
                self._bullet(tf, text, level=int(level), size=size,
                             space_before=10, first=(j == 0),
                             ground="tint" if i % 2 == 0 else "tint2")
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def split_image_slide(self, title: str, body, image, image_side: str = "right",
                          note: str = "", credit: bool = True):
        slide = self._blank(frame="split")
        top = self._head(slide, title)
        iw = min(6.1, CW * 0.52)
        tw = CW - iw - GAP
        img_x = self.W - M - iw if image_side == "right" else M
        txt_x = M if image_side == "right" else M + iw + GAP
        ih = self.style.body_bottom - top - (0.40 if credit else 0.0)
        self._image(slide, image, img_x, top, iw, ih)
        if credit:
            self._credit_line(slide, self._last_credit, img_x,
                              top + ih + 0.04, iw)
        items = self._as_items(body)
        size = fit_size(items, tw, self.style.body_bottom - top, max_pt=19, min_pt=12.5)
        tf = self._tb(slide, txt_x, top, tw, self.style.body_bottom - top)
        for i, (text, level) in enumerate(items):
            self._bullet(tf, text, level=int(level), size=size, first=(i == 0))
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def gallery_slide(self, title: str, images, captions=None, note: str = ""):
        slide = self._blank(frame="gallery")
        top = self._head(slide, title)
        if not isinstance(images, (list, tuple)) or not 1 <= len(images) <= 4:
            raise BuilderError("gallery needs 1-4 images (a list of specs).")
        n = len(images)
        cols = n if n <= 3 else 2
        rows = math.ceil(n / cols)
        cap_h = 0.52
        area_h = self.style.body_bottom - top
        gh = GAP * 0.5
        cell_w = (CW - gh * (cols - 1)) / cols
        cell_h = (area_h - cap_h * rows - gh * (rows - 1)) / rows
        for i, spec in enumerate(images):
            r, c = divmod(i, cols)
            x = M + c * (cell_w + gh)
            y = top + r * (cell_h + cap_h + gh)
            cap = ""
            if isinstance(spec, dict):
                # .get, never .pop: the caller's spec must survive a build
                cap = str(spec.get("caption", "") or "")
            elif captions and i < len(captions):
                cap = str(captions[i])
            self._image(slide, spec, x, y, cell_w, cell_h)
            if cap:
                tf = self._tb(slide, x, y + cell_h + 0.05, cell_w, 0.50)
                self._para(tf, cap, size=12.5, color="ink_soft", first=True)
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def kpi_slide(self, title: str, kpis, note: str = ""):
        slide = self._blank(frame="kpi")
        top = self._head(slide, title)
        if not isinstance(kpis, (list, tuple)) or not 1 <= len(kpis) <= 4:
            raise BuilderError("kpi needs 1-4 items: "
                               "[{'value': '72%', 'label': '...', 'delta': '+9'}].")
        n = len(kpis)
        gap = 0.3
        card_w = (CW - gap * (n - 1)) / n
        card_h = min(2.9, self.style.body_bottom - top - 0.4)
        for i, kpi in enumerate(kpis):
            if not isinstance(kpi, dict) or "value" not in kpi:
                raise BuilderError(
                    f"kpi[{i}] must be a dict with 'value' and 'label'. Got: {kpi!r}")
            x = M + i * (card_w + gap)
            y = top + 0.35
            self._panel(slide, x, y, card_w, card_h,
                        fill="tint" if i % 2 == 0 else "tint2")
            pad = 0.24
            value = str(kpi["value"])
            vsize = (self.style.kpi_max_pt if len(value) <= 6 else
                     self.style.kpi_max_pt * .8 if len(value) <= 9 else
                     self.style.kpi_max_pt * .6)
            tf = self._tb(slide, x + pad, y + 0.26, card_w - 2 * pad, 0.95)
            self._para(tf, value, font=self.theme.font_mono, size=vsize,
                       color="accent", bold=True, first=True)
            label = str(kpi.get("label", ""))
            tf = self._tb(slide, x + pad, y + 1.22, card_w - 2 * pad, 1.0)
            self._para(tf, label, size=14.5, color="ink", first=True)
            delta = kpi.get("delta")
            if delta is not None:
                s = str(delta)
                ground = "tint" if i % 2 == 0 else "tint2"
                col = ("ok" if s.lstrip().startswith("+")
                       else "warn" if s.lstrip().startswith("-")
                       else "ink_soft")
                tf = self._tb(slide, x + pad, y + card_h - 0.54,
                              card_w - 2 * pad, 0.50)
                self._para(tf, s, font=self.theme.font_mono, size=12.5,
                           color=self._legible(col, ground), first=True)
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def chart_slide(self, title: str, chart_type: str, categories=None,
                    series=None, value_suffix: str = "", takeaways=None,
                    legend: bool | None = None, note: str = ""):
        slide = self._blank(frame="chart")
        top = self._head(slide, title)
        h = self.style.body_bottom - top
        if takeaways:
            tw = 3.55
            cw = CW - tw - GAP
            shape = charts_mod.add_chart(slide, self.theme, chart_type, M, top,
                                         cw, h, categories=categories,
                                         series=series,
                                         value_suffix=value_suffix, legend=legend)
            if shape is not None:
                self._set_alt(shape, self._chart_alt(chart_type, series))
            panel_x = M + cw + GAP
            painted = self.style.background_motif != "none" or self.style.gradient_kind != "none"
            pad = .22 if painted else 0.0
            if painted:
                self._panel(slide, panel_x, top, tw, h, fill="bg_alt",
                            radius=self.style.panel_radius)
            self._rule(slide, panel_x + pad, top + 0.05, tw - 2 * pad, 0.03,
                       color="bg_alt")
            tf = self._tb(slide, panel_x + pad, top + 0.16, tw - 2 * pad, 0.3)
            self._para(tf, "TAKEAWAYS", font=self.theme.font_mono, size=12.5,
                       color=self._legible("accent", "bg_alt") if painted else "accent",
                       bold=True, first=True)
            items = self._as_items(takeaways)
            size = fit_size(items, tw - 2 * pad, h - 0.6, max_pt=16.5, min_pt=12)
            tf = self._tb(slide, panel_x + pad, top + 0.55, tw - 2 * pad, h - 0.6)
            for i, (text, level) in enumerate(items):
                self._bullet(tf, text, level=int(level), size=size,
                             space_before=10, first=(i == 0),
                             ground="bg_alt" if painted else "bg")
        else:
            shape = charts_mod.add_chart(slide, self.theme, chart_type, M, top,
                                         CW, h, categories=categories,
                                         series=series,
                                         value_suffix=value_suffix, legend=legend)
            if shape is not None:
                self._set_alt(shape, self._chart_alt(chart_type, series))
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def comparison_slide(self, title: str, left: dict, right: dict,
                         note: str = ""):
        slide = self._blank(frame="comparison")
        top = self._head(slide, title)
        for side, spec, accent in ((0, left, "accent"), (1, right, "accent2")):
            if not isinstance(spec, dict) or "title" not in spec:
                raise BuilderError(
                    "comparison sides need {'title': str, 'items': [str]}.")
            panel_w = (CW - GAP) / 2
            x = M + side * (panel_w + GAP)
            panel_h = self.style.body_bottom - top
            self._panel(slide, x, top, panel_w, panel_h,
                        fill="tint" if side == 0 else "tint2")
            pad = 0.3
            tf = self._tb(slide, x + pad, top + 0.26, panel_w - 2 * pad, 0.42)
            self._para(tf, spec["title"], font=self.theme.font_heading,
                       size=17, bold=True, first=True)
            self._rule(slide, x + pad, top + 0.82, 0.55, 0.045, color=accent)
            items = self._as_items(spec.get("items", []))
            size = fit_size(items, panel_w - 2 * pad, panel_h - 1.3,
                            max_pt=16.5, min_pt=12)
            tf = self._tb(slide, x + pad, top + 1.0, panel_w - 2 * pad,
                          panel_h - 1.25)
            for i, (text, level) in enumerate(items):
                self._bullet(tf, text, level=int(level), size=size,
                             space_before=10, first=(i == 0),
                             ground="tint" if side == 0 else "tint2")
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def table_slide(self, title: str, headers, rows, note: str = ""):
        slide = self._blank(frame="table")
        top = self._head(slide, title)
        headers = [str(h) for h in (headers or [])]
        rows = [[str(c) for c in row] for row in (rows or [])]
        if not headers or not rows:
            raise BuilderError("table needs non-empty 'headers' and 'rows'.")
        ncols = len(headers)
        if any(len(r) != ncols for r in rows):
            raise BuilderError(
                f"Every row needs exactly {ncols} cells "
                f"(header count). Bad row: "
                f"{next(r for r in rows if len(r) != ncols)!r:.80}")
        n_rows = len(rows) + 1
        avail = self.style.body_bottom - top
        # a long table shrinks its rows and type instead of running off the
        # bottom of the slide (it used to overlap the footer at ~15 rows)
        row_h = min(self.style.table_row_h, avail / n_rows)
        if row_h < 0.2:
            raise BuilderError(
                f"table has {len(rows)} rows; at most ~24 fit on one slide. "
                f"Split it across two 'table' slides.")
        body_pt = min(12.5, max(8.0, 12.5 * row_h / 0.3))
        head_pt = min(13.5, body_pt + 1.0)
        grid = slide.shapes.add_table(n_rows, ncols, _in(M), _in(top),
                                      _in(CW), _in(row_h * n_rows))
        table = grid.table
        table.first_row = True
        table.horz_banding = False
        col_w = CW / ncols
        for c in range(ncols):
            table.columns[c].width = _in(col_w)
        for r in range(n_rows):
            table.rows[r].height = _in(row_h)
            for c in range(ncols):
                cell = table.cell(r, c)
                cell.margin_left = cell.margin_right = _in(self.style.table_pad_x)
                cell.margin_top = cell.margin_bottom = _in(self.style.table_pad_y)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                header = r == 0
                cell.fill.solid()
                header_token = self.style.table_header
                header_hex = self.theme.hexes()[header_token]
                cell.fill.solid()
                cell.fill.fore_color.rgb = (
                    rgb(header_hex) if header
                    else self.theme.c("tint" if (r % 2 == 0) else "bg"))
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = headers[c] if header else rows[r - 1][c]
                run.font.name = self.theme.font_mono if header else self.theme.font_body
                run.font.size = Pt(head_pt if header else body_pt)
                self._tag_lang(run)
                run.font.bold = header
                run.font.color.rgb = (rgb(self._on_hex(header_hex)) if header
                                      else self.theme.c("ink"))
        self._set_alt(
            grid,
            f"Table: {', '.join(str(h) for h in headers[:4])} "
            f"({len(rows)} rows)")
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def timeline_slide(self, title: str, milestones, note: str = ""):
        slide = self._blank(frame="timeline")
        top = self._head(slide, title)
        if not isinstance(milestones, (list, tuple)) or not 2 <= len(milestones) <= 6:
            raise BuilderError("timeline needs 2-6 milestones: "
                               "[{'date': 'Q1', 'label': 'First pilot'}].")
        n = len(milestones)
        for i, ms in enumerate(milestones):
            if not isinstance(ms, dict) or "label" not in ms:
                raise BuilderError(
                    f"milestone[{i}] must be a dict with 'date' and 'label'.")
        line_y = top + 1.35
        x0, x1 = M + 0.3, self.W - M - 0.3
        self._rule(slide, x0, line_y, x1 - x0, 0.025, color="ink_soft")
        step = (x1 - x0) / (n - 1)
        # Each label owns the span between the midpoints of its neighbours.
        # Spans cannot overlap (so labels never collide) and the outermost
        # ones are clipped to the margins (so nothing hangs off the page).
        bounds = [M]
        for i in range(n - 1):
            bounds.append(x0 + (i + 0.5) * step)
        bounds.append(self.W - M)
        for i, ms in enumerate(milestones):
            cx = x0 + i * step
            left, right = bounds[i], bounds[i + 1]
            box_w = max(0.8, right - left - 0.06)
            box_x = left + 0.03
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, _in(cx - 0.09),
                                        _in(line_y - 0.075), _in(0.18), _in(0.18))
            dot.fill.solid()
            dot.fill.fore_color.rgb = self.theme.c("accent")
            dot.line.color.rgb = self.theme.c("bg")
            dot.line.width = Pt(1.5)
            dot.shadow.inherit = False
            date = str(ms.get("date", ""))
            if date:
                tf = self._tb(slide, box_x, line_y - 0.68, box_w, 0.44)
                self._para(tf, date, font=self.theme.font_mono, size=14,
                           color="accent", bold=True, align=PP_ALIGN.CENTER,
                           first=True)
            label = str(ms["label"])
            size = fit_size([(label, 0)], box_w, 2.3, max_pt=15, min_pt=11)
            tf = self._tb(slide, box_x, line_y + 0.22, box_w, 2.2)
            self._para(tf, label, size=size, color="ink",
                       align=PP_ALIGN.CENTER, first=True)
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def quote_slide(self, text: str, attribution: str = "", note: str = ""):
        slide = self._blank(frame="quote")
        st, align = self.style, self._align(self.style.quote_align)
        left = M + 1.1 if st.quote_mark else M
        width = CW - 2.4 if st.quote_mark else CW
        if st.quote_mark:
            tf = self._tb(slide, M, 0.9, 3.0, 2.1)
            self._para(tf, "\u201c", font=self._font(st.title_font), size=110,
                       color="accent", bold=True, first=True)
        size = fit_size([str(text)], width, 3.2, max_pt=st.quote_max_pt,
                        min_pt=st.quote_min_pt)
        tf = self._tb(slide, left, 2.35, width, 3.2, anchor=MSO_ANCHOR.TOP,
                      name="Deckwright Title")
        self._para(tf, text, font=self._font(st.title_font), size=size,
                   italic=True, align=align, first=True)
        if attribution:
            tf = self._tb(slide, left, 5.7, width, 0.5)
            self._para(tf, f"— {attribution}", font=self.theme.font_mono,
                       size=14, color="ink_soft", align=align, first=True)
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def image_full_slide(self, image, caption: str = "", note: str = "",
                          credit: bool = True):
        slide = self._blank(frame="image_full")
        strip_h = 0.82 if (caption and credit) else 0.62 if (caption or credit) else 0.0
        self._image(slide, image, 0, 0, self.W, self.H - strip_h)
        if strip_h:
            # translucent band: the photo keeps showing through
            light = "bg" if self._dark_token() == "ink" else "ink"
            self._scrim(slide, 0, self.H - strip_h, self.W, strip_h,
                        opacity=80)
            if caption:
                tf = self._tb(slide, M, self.H - strip_h + 0.10,
                              self.W - 2 * M, 0.30)
                self._para(tf, caption, size=12.5, color=light, first=True)
            if credit:
                tf = self._tb(slide, M, self.H - 0.38, self.W - 2 * M, 0.38)
                self._para(tf, self._last_credit, font=self.theme.font_mono,
                           size=9, color=light, align=PP_ALIGN.RIGHT,
                           first=True)
        self._notes(slide, note)
        return slide

    def end_slide(self, text: str = "Thank you", detail: str = "",
                  note: str = ""):
        slide = self._blank("bg_alt", variant="cover", frame="end")
        visuals_mod.cover_structure(slide, self.theme, self.style)
        visuals_mod.cover_text_ground(
            slide, self.theme, self.style,
            {"x": M, "y": 2.82, "w": CW, "h": 2.2}, bottom=5.1)
        align = self._align(self.style.cover_align)
        tf = self._tb(slide, M, 3.0, CW, 1.3, name="Deckwright Title")
        self._para(tf, self._display(text), font=self._font(self.style.title_font),
                   size=self.style.end_max_pt or min(52, self.style.cover_max_pt),
                   bold=True, align=align, first=True)
        if detail:
            tf = self._tb(slide, M, 4.3, CW, 0.6)
            self._para(tf, detail, font=self.theme.font_mono, size=14.5,
                       color=self._legible("ink_soft", "bg_alt"),
                       align=align, first=True)
        self._notes(slide, note)
        return slide

    def _identity_title_slide(self, slide, title, subtitle, kicker,
                              image, image_style, note):
        """Compose a non-classic cover from its own layout and visual system."""
        st, shown = self.style, self._display(title)
        full = bool(image and str(image_style).strip().lower() == "full")
        if image and not full:
            layout = st.cover_layout
            ix, iw = (8.25, W16 - 8.25) if layout == "split" else \
                     (8.52, W16 - 8.52) if layout == "poster" else \
                     (8.15, W16 - 8.15)
            self._image(slide, image, ix, 0, iw, self.H, credit=False)
        elif full:
            self._image(slide, image, 0, 0, self.W, self.H, credit=False)
        visuals_mod.cover_structure(slide, self.theme, st)
        geo = visuals_mod.cover_geometry(st, has_image=bool(image and not full),
                                         image_style=image_style)
        if image and not full and st.cover_align == "center":
            geo.update(x=.92, y=2.0, w=6.85, h=2.6, align="left")
        if full:
            self._scrim(slide, 0, 0, self.W, self.H, opacity=68)
        x, y, width, height = geo["x"], geo["y"], geo["w"], geo["h"]
        align = self._align(geo["align"])
        light = "bg" if self._dark_token() == "ink" else "ink"
        color = light if full else "ink"
        title_y = y + .48 if kicker else y
        cap = (st.cover_side_max_pt or st.cover_max_pt) if image and not full \
            else (st.cover_plain_max_pt or st.cover_max_pt)
        cover_char_w = .72 if st.title_upper else .60
        size = fit_size([shown], width, max(1.2, height - .55),
                        max_pt=cap, min_pt=st.cover_min_pt,
                        char_w_em=cover_char_w)
        lines = max(1, math.ceil(len(shown) / max(8, width * 72 / (size * cover_char_w))))
        rule_y = min(6.15, title_y + size / 72 * 1.22 * lines + .12)
        rule_w = min(st.cover_rule_w, width)
        rule_x = x + max(0, (width - rule_w) / 2) if align == PP_ALIGN.CENTER else x
        subtitle_y = min(rule_y + .28, 6.25) if subtitle else None
        ground_bottom = min(self.H, (subtitle_y + .92 if subtitle else rule_y + .05) + .18)
        visuals_mod.cover_text_ground(slide, self.theme, st, geo, bottom=ground_bottom)
        if kicker:
            self._para(self._tb(slide, x, y, width, .34,
                                name="Deckwright Kicker"), self._kicker(kicker),
                       font=self.theme.font_mono, size=st.kicker_pt,
                       color="accent" if not full else light, bold=True,
                       align=align, first=True)
        self._para(self._tb(slide, x, title_y, width, max(1.25, height - .55),
                            name="Deckwright Title"), shown,
                   font=self._font(st.title_font), size=size, bold=True,
                   color=color, align=align, first=True)
        self._rule(slide, rule_x, rule_y, rule_w, .05,
                   color="accent" if not full else light)
        if subtitle:
            self._para(self._tb(slide, x, subtitle_y, width, .92),
                       subtitle, size=15.5, color=color if full else "ink_soft",
                       align=align, first=True)
        self._notes(slide, note)
        return slide

    def map_sequence(self, title: str, countries=None, regions=None, *,
                     projection: str = "flat", camera: str = "pan", zoom: float = 2.0,
                     highlight_mode: str = "morph", highlight_color: str = "#22C55E",
                     land_color: str | None = None, ocean_color: str | None = None,
                     border_color: str | None = None, duration_ms: int = 1100,
                     advance_on_click: bool = True, show_labels: bool = True,
                     subtitle: str = "", note: str = ""):
        """Build a click-through country sequence with native map motion."""
        if not isinstance(title, str) or not title.strip():
            raise BuilderError("map title must be a non-empty string.")
        if not isinstance(subtitle, str) or not isinstance(note, str):
            raise BuilderError("map subtitle and note must be strings.")
        try:
            options = maps_mod.normalize_map_options({
                "projection": projection, "camera": camera, "zoom": zoom,
                "highlight_mode": highlight_mode, "highlight_color": highlight_color,
                "land_color": land_color, "ocean_color": ocean_color,
                "border_color": border_color, "duration_ms": duration_ms,
                "advance_on_click": advance_on_click, "show_labels": show_labels,
            })
            stops = maps_mod.expand_selection(countries, regions)
        except maps_mod.MapError as exc:
            raise BuilderError(str(exc)) from exc
        projection, camera = options["projection"], options["camera"]
        slides = []
        for index, stop in enumerate(stops):
            slide = self._blank("bg", frame="map")
            try:
                base, overlay = maps_mod.render_map_frame(
                    stop, stops[:index], options=options, theme=self.theme)
            except (maps_mod.MapError, OSError) as exc:
                raise BuilderError(f"could not render map stop {index + 1}: {exc}") from exc
            picture = slide.shapes.add_picture(str(base) if isinstance(base, Path) else base,
                                               0, 0, _in(self.W), _in(self.H))
            picture.name = "Deckwright World Map"
            self._set_alt(picture, f"World map highlighting {stop['label']}. "
                           f"{projection} projection, {camera} camera.")
            if overlay is not None:
                highlight = slide.shapes.add_picture(
                    str(overlay) if isinstance(overlay, Path) else overlay,
                    0, 0, _in(self.W), _in(self.H))
                highlight.name = f"Deckwright Map Highlight {index + 1:02d}"
                self._set_alt(highlight, f"Highlight overlay for {stop['label']}.")
            self._panel(slide, 0, 0, self.W, .94, fill="bg", radius=0)
            shown_title = self._display(title)
            title_size = fit_size([(shown_title, 0)], 8.7, .48,
                                  max_pt=min(24, self.style.title_max_pt), min_pt=14)
            tf = self._tb(slide, M, .24, 8.7, .48, name="Deckwright Title")
            self._para(tf, shown_title, font=self._font(self.style.title_font),
                       size=title_size, bold=True, color="ink", first=True)
            tf = self._tb(slide, 9.15, .18, self.W - 9.15 - M, .26,
                          name="Deckwright Kicker")
            self._para(tf, f"{projection.upper()} / {camera.upper()}",
                       font=self.theme.font_mono, size=10.5, color="accent",
                       bold=True, align=PP_ALIGN.RIGHT, first=True)
            tf = self._tb(slide, 9.15, .52, self.W - 9.15 - M, .24,
                          name="Deckwright Footer")
            self._para(tf, f"{index + 1:02d} / {len(stops):02d}",
                       font=self.theme.font_mono, size=10,
                       color=self._legible("ink_soft", "bg"),
                       align=PP_ALIGN.RIGHT, first=True)
            if self.footer_text:
                fx, fy, fw = 6.65, 7.08, self.W - 6.65 - M
                self._panel(slide, fx, fy, fw, .34, fill="bg", radius=0)
                footer_size = fit_size([(self.footer_text, 0)], fw - .24, .22,
                                       max_pt=10, min_pt=9)
                tf = self._tb(slide, fx + .12, fy + .06, fw - .24, .22,
                              name="Deckwright Footer Text")
                self._para(tf, self.footer_text, font=self.theme.font_mono,
                           size=footer_size, color=self._legible("ink_soft", "bg"),
                           align=PP_ALIGN.RIGHT, first=True)
            if options["show_labels"]:
                x, y, w, h = M, 5.28, 5.65, 1.52
                self._panel(slide, x, y, w, h, fill="bg_alt",
                            radius=max(.08, self.style.panel_radius))
                label_size = fit_size([(stop["label"], 0)], w - .56, .52,
                                      max_pt=30, min_pt=18)
                tf = self._tb(slide, x + .28, y + .20, w - .56, .52,
                              name="Deckwright Map Label")
                self._para(tf, stop["label"], font=self.theme.font_heading,
                           size=label_size, bold=True, color="ink", first=True)
                detail = stop["detail"] or subtitle
                if detail:
                    detail_size = fit_size([(detail, 0)], w - .56, .38,
                                           max_pt=13, min_pt=10)
                    tf = self._tb(slide, x + .28, y + .80, w - .56, .38,
                                  name="Deckwright Map Detail")
                    self._para(tf, detail, size=detail_size,
                               color=self._legible("ink_soft", "bg_alt"), first=True)
                country = stop["countries"][0]
                meta = f"{country['iso3']} · {country['continent']}"
                if len(stop["countries"]) > 1:
                    region = stop.get("region_name") or country["continent"]
                    meta = f"{len(stop['countries'])} countries · {region}"
                tf = self._tb(slide, x + .28, y + 1.20, w - .56, .22,
                              name="Deckwright Map Meta")
                self._para(tf, meta, font=self.theme.font_mono, size=9.5,
                           color=self._legible("ink_soft", "bg_alt"), first=True)

            self._notes(slide, note)
            transition = {"type": "fade" if index == 0 else "morph",
                          "duration_ms": min(450, options["duration_ms"])
                          if index == 0 else options["duration_ms"],
                          "advance_on_click": options["advance_on_click"]}
            animation = None
            if options["highlight_mode"] == "fade":
                animation = {"effect": "fade",
                             "target": [f"Deckwright Map Highlight {index + 1:02d}"],
                             "duration_ms": 350, "sequence": "together"}
            self.apply_motion(slide, transition, animation)
            slides.append(slide)
        return slides

    def process_slide(self, title: str, steps, layout=None, note: str = ""):
        slide = self._blank(frame="process")
        top = self._head(slide, title)
        draw_process(slide, self.theme, self.style, steps,
                     layout or self.style.diagram_style, language=self.language,
                     area=(M, top, CW, self.style.body_bottom - top))
        self._footer(slide)
        self._notes(slide, note)
        return slide

    def visual_slide(self, spec: dict):
        """Compile a concept/program/layout visual spec into editable shapes.

        A layout is lowered to a Visual IR program before the visual compiler
        sees it; roles, options, seed and note stay untouched and the caller's
        spec is never mutated.  The compiler is imported only when a visual
        slide is actually built, so classic decks never pay for (or depend on)
        the visual pipeline.
        """
        try:
            from .visual_compiler import build_visual_slide
        except ImportError as exc:
            raise BuilderError(
                f"visual slides require deckwright.visual_compiler: {exc}") from exc
        payload = copy.deepcopy(spec) if isinstance(spec, dict) else spec
        if isinstance(payload, dict) and payload.get("layout") not in (None, "", [], {}):
            try:
                from .composition import CompositionError, compile_layout
            except ImportError as exc:
                raise BuilderError(
                    f"layout slides require deckwright.composition: {exc}") from exc
            try:
                compiled = compile_layout(payload["layout"], payload.get("roles"),
                                          payload.get("options"),
                                          payload.get("seed", 0))
            except CompositionError as exc:
                raise BuilderError(f"invalid visual layout: {exc}") from exc
            payload.pop("layout")
            payload.pop("concept", None)
            payload["program"] = compiled["program"]
        slide = build_visual_slide(self, payload)
        # The slide schema's 'note' is the speaker-note key; the compiler may
        # look for a differently named field, so stamp it here as well.
        if isinstance(spec, dict) and spec.get("note"):
            self._notes(slide, str(spec["note"]))
        return slide
    # ------------------------------------------------------------------ #

    def save(self, path: str | Path) -> Path:
        # Footers are finalized only when the total slide count is known.
        for run, page, mode in self._footers:
            run.text = (f"{page:02d}" if mode == "index"
                        else f"{page:02d} // {self._n:02d}"
                        if mode == "technical" else f"{page:02d} / {self._n:02d}")
        self.sections.finalize()
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(path))
        return path

    # _image stores the latest credit here so callers can request a line
    _last_credit = ""
