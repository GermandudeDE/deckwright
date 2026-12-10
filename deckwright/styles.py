"""Composition styles for Deckwright.

Themes own color and type. Styles own geometry and hierarchy. Presets are
immutable; ``customize_style`` creates a validated derivative for a whole
deck or one slide, so overrides never mutate the catalog.
"""

from __future__ import annotations

from dataclasses import dataclass, fields, replace
import math


@dataclass(frozen=True)
class DeckStyle:
    name: str
    description: str
    title_max_pt: float = 32.0
    title_min_pt: float = 21.0
    title_font: str = "heading"
    title_upper: bool = False
    head_align: str = "left"
    head_rule: str = "hairline"
    title_box_h: float = 0.84
    title_y: float = 0.46
    kicker_gap: float = 0.36
    kicker_pt: float = 13.0
    head_gap: float = 0.34
    body_bottom: float = 6.92
    kicker_prefix: str = ""
    kicker_suffix: str = ""
    panel_radius: float = 0.055
    card_header_h: float = 0.70
    card_body_gap: float = 0.30
    card_radius: float = 0.0
    card_pad: float = 0.30
    section_mode: str = "block"
    section_width: float = 4.10
    footer_mode: str = "page"
    footer_y: float = 7.06
    footer_pt: float = 10.0
    table_header: str = "accent"
    table_row_h: float = 0.40
    table_pad_x: float = 0.10
    table_pad_y: float = 0.03
    cover_max_pt: float = 48.0
    cover_min_pt: float = 28.0
    cover_align: str = "left"
    cover_rule_w: float = 0.90
    cover_side_max_pt: float | None = None
    cover_plain_max_pt: float | None = None
    end_max_pt: float | None = None
    quote_mark: bool = True
    quote_align: str = "left"
    quote_max_pt: float = 29.0
    quote_min_pt: float = 17.0
    kpi_max_pt: float = 40.0
    bullets_max_pt: float = 21.0
    cover_layout: str = "classic"
    background_motif: str = "none"
    gradient_kind: str = "none"
    gradient_from: str = "accent"
    gradient_to: str = "accent2"
    gradient_angle: float = 0.0
    motif_token: str = "accent"
    motif_opacity: float = .18
    image_treatment: str = "none"
    diagram_style: str = "linear"
    recommended_themes: tuple[str, ...] = ()


CLASSIC = DeckStyle(
    name="classic",
    description="Original Deckwright composition: left title, hairline rule, tinted cards and numbered footer.",
    cover_side_max_pt=38, cover_plain_max_pt=44, end_max_pt=36,
    recommended_themes=("blueprint", "gallery", "graphite", "nightwatch"),
)
MINIMAL = DeckStyle(
    name="minimal", description="Quiet square-cornered layout with no title rule and an index-only footer.",
    title_max_pt=30, title_min_pt=20, head_rule="none", panel_radius=0,
    card_header_h=.52, section_mode="plain", footer_mode="index",
    cover_max_pt=44, cover_min_pt=26, cover_rule_w=.55, quote_mark=False,
    recommended_themes=("gallery", "matcha", "tundra"),
)
EDITORIAL = DeckStyle(
    name="editorial", description="Report-like bracketed title, serif-friendly scale and taller card headers.",
    title_max_pt=34, title_min_pt=22, head_rule="brackets", panel_radius=.02,
    card_radius=.02, card_header_h=.78, section_mode="line", cover_max_pt=48, cover_min_pt=28,
    cover_rule_w=1.2, recommended_themes=("orchard", "clay", "rose"),
)
SWISS = DeckStyle(
    name="swiss", description="Poster-scale uppercase titles, heavy underline, hard corners and index footer.",
    title_max_pt=38, title_min_pt=24, title_upper=True, head_rule="thick",
    panel_radius=0, card_header_h=.62, section_mode="line", footer_mode="index",
    cover_max_pt=54, cover_min_pt=30, cover_rule_w=1.4,
    recommended_themes=("cobalt", "citrus", "blueprint"),
)
TERMINAL = DeckStyle(
    name="terminal", description="Monospaced console titles, double rules, slash kickers and technical footers.",
    title_max_pt=30, title_min_pt=20, title_font="mono", title_upper=True,
    head_rule="double", kicker_prefix="// ", panel_radius=0, card_header_h=.50,
    section_mode="plain", footer_mode="technical", table_header="ink",
    cover_max_pt=42, cover_min_pt=26, cover_rule_w=.75, quote_mark=False,
    recommended_themes=("signal", "ember", "graphite"),
)
FRAME = DeckStyle(
    name="frame", description="Thin title outline, centered cover and softer corners for presentation plates.",
    head_align="center", head_rule="frame", kicker_prefix="[ ", kicker_suffix=" ]",
    panel_radius=.08, card_radius=.08, section_mode="plain", cover_max_pt=46, cover_min_pt=28,
    cover_align="center", cover_rule_w=.8,
    recommended_themes=("lavender", "orchard", "rose"),
)
CINEMATIC = DeckStyle(
    name="cinematic", description="Large display titles, little furniture, tall card bands and no footer.",
    title_max_pt=40, title_min_pt=24, head_rule="none", panel_radius=.02,
    card_radius=.02, card_header_h=.82, section_width=4.6, footer_mode="none", cover_max_pt=56,
    cover_min_pt=30, cover_rule_w=1.1,
    recommended_themes=("nightwatch", "plum", "gallery"),
)

CYPHERPHUNK = DeckStyle(
    name="cypherphunk", description="Cipherpunk and privacy briefings: mono type, offset rules, hard corners and console footers.",
    title_max_pt=34, title_min_pt=21, title_font="mono", title_upper=True,
    head_rule="offset", kicker_prefix=":: ", kicker_suffix=" ::", panel_radius=0,
    card_header_h=.54, section_mode="line", footer_mode="technical",
    table_header="ink", cover_max_pt=50, cover_min_pt=28, cover_rule_w=1.25,
    quote_mark=False, recommended_themes=("signal", "ember", "graphite"),
)
CORPORATE = DeckStyle(
    name="corporate", description="Boardrooms and quarterly reviews: compact hierarchy, restrained rules and dense tables.",
    title_max_pt=28, title_min_pt=19, head_rule="hairline", panel_radius=.02,
    card_radius=.02, card_header_h=.56, section_width=3.55, footer_mode="page", table_header="ink",
    table_row_h=.36, cover_max_pt=42, cover_min_pt=26, cover_rule_w=.72,
    recommended_themes=("graphite", "cobalt", "blueprint"),
)
EVIL = DeckStyle(
    name="evil", description="Threat briefings and antagonist pitches: severe uppercase type, heavy rules and no friendly furniture.",
    title_max_pt=44, title_min_pt=26, title_upper=True, head_rule="thick",
    panel_radius=0, card_header_h=.58, section_width=3.25, footer_mode="technical",
    table_header="ink", cover_max_pt=64, cover_min_pt=34, cover_rule_w=1.65,
    quote_mark=False, recommended_themes=("nightwatch", "ember", "plum"),
)
GOOD = DeckStyle(
    name="good", description="Community and humanitarian reports: open centered covers, soft cards and readable page numbers.",
    title_max_pt=34, title_min_pt=22, head_rule="brackets", panel_radius=.10,
    card_radius=.10, card_header_h=.68, section_mode="line", footer_mode="index", table_header="bg_alt",
    cover_max_pt=50, cover_min_pt=28, cover_align="center", cover_rule_w=1.0,
    recommended_themes=("orchard", "rose", "matcha"),
)
MEGA = DeckStyle(
    name="mega", description="Launch-keynote scale: oversized titles and covers, thick underline, hard cards and no footer.",
    title_max_pt=58, title_min_pt=32, title_box_h=1.55, title_upper=True,
    head_rule="thick", panel_radius=0, card_header_h=.56, section_mode="line",
    footer_mode="none", cover_max_pt=74, cover_min_pt=40, cover_rule_w=2.0,
    quote_max_pt=36, recommended_themes=("cobalt", "citrus", "gallery"),
)
BORING = DeckStyle(
    name="boring", description="Deliberately plain administrative decks: small type, no rule, square panels and page-count footer.",
    title_max_pt=24, title_min_pt=18, head_rule="none", panel_radius=0,
    card_header_h=.46, section_mode="plain", footer_mode="page", table_header="bg_alt",
    cover_max_pt=34, cover_min_pt=24, cover_rule_w=.45, quote_mark=False,
    recommended_themes=("graphite", "blueprint", "matcha"),
)
DOSSIER = DeckStyle(
    name="dossier", description="Investigations and case files: monospaced labels, bracketed titles and technical page references.",
    title_max_pt=30, title_min_pt=20, title_font="mono", head_rule="brackets",
    kicker_prefix="FILE / ", panel_radius=0, card_header_h=.50,
    section_width=3.15, footer_mode="technical", table_header="ink",
    cover_max_pt=44, cover_min_pt=26, quote_mark=False,
    recommended_themes=("graphite", "blueprint", "nightwatch"),
)
RISOGRAPH = DeckStyle(
    name="risograph", description="Workshop and zine decks: playful offset rules, rounded cards and print-shop kickers.",
    title_max_pt=36, title_min_pt=22, head_rule="offset", kicker_prefix="RISO / ",
    panel_radius=.12, card_radius=.12, card_header_h=.64, section_mode="line", footer_mode="index",
    cover_max_pt=52, cover_min_pt=30, cover_rule_w=1.15,
    recommended_themes=("lavender", "rose", "orchard"),
)
NEWSROOM = DeckStyle(
    name="newsroom", description="Briefings and live updates: large headlines, heavy rules and compact evidence cards.",
    title_max_pt=40, title_min_pt=24, title_upper=True, head_rule="thick",
    kicker_prefix="BRIEF / ", panel_radius=0, card_header_h=.54,
    section_mode="line", footer_mode="technical", cover_max_pt=58,
    cover_min_pt=32, cover_rule_w=1.5, quote_mark=False,
    recommended_themes=("gallery", "cobalt", "graphite"),
)
OBSERVATORY = DeckStyle(
    name="observatory", description="Scientific field notes: mono titles, double rules and instrument-like annotations.",
    title_max_pt=30, title_min_pt=20, title_font="mono", head_rule="double",
    kicker_prefix="OBS / ", panel_radius=0, card_header_h=.50,
    section_mode="plain", footer_mode="technical", table_header="ink",
    cover_max_pt=46, cover_min_pt=27, quote_mark=False,
    recommended_themes=("tundra", "nightwatch", "blueprint"),
)
CARNIVAL = DeckStyle(
    name="carnival", description="Events and community launches: centered framed titles, soft cards and exuberant cover scale.",
    title_max_pt=38, title_min_pt=23, head_align="center", head_rule="frame",
    panel_radius=.14, card_radius=.14, card_header_h=.66,
    section_mode="line", footer_mode="index", cover_max_pt=56, cover_min_pt=30,
    cover_align="center", cover_rule_w=1.3,
    recommended_themes=("citrus", "rose", "lavender"),
)
LEGAL = DeckStyle(
    name="legal", description="Contracts and compliance: compact mono headings, ruled tables and precise folios.",
    title_max_pt=27, title_min_pt=18, title_font="mono", head_rule="double",
    kicker_prefix="REF / ", panel_radius=0, card_header_h=.48,
    section_width=3.4, footer_mode="technical", table_header="ink",
    table_row_h=.34, cover_max_pt=40, cover_min_pt=25, quote_mark=False,
    recommended_themes=("graphite", "blueprint", "clay"),
)
CLASSROOM = DeckStyle(
    name="classroom", description="Teaching and training: friendly bracketed titles, generous cards and plain-language hierarchy.",
    title_max_pt=32, title_min_pt=21, head_rule="brackets", kicker_prefix="LESSON / ",
    panel_radius=.08, card_radius=.08, card_header_h=.66, section_mode="line", footer_mode="page",
    table_header="bg_alt", cover_max_pt=46, cover_min_pt=27,
    recommended_themes=("matcha", "orchard", "lavender"),
)
MUSEUM = DeckStyle(
    name="museum", description="Exhibitions and portfolio walks: quiet centered titles, hard panels and index-only captions.",
    title_max_pt=30, title_min_pt=20, head_align="center", head_rule="none",
    panel_radius=0, card_header_h=.50, section_mode="plain", footer_mode="index",
    table_header="bg_alt", cover_max_pt=50, cover_min_pt=28, cover_align="center",
    cover_rule_w=.65, quote_mark=False,
    recommended_themes=("gallery", "rose", "tundra"),
)

CIVIC_HEARING = DeckStyle(
    name="civic-hearing", description="Public hearings: open centered covers, bracketed titles and roomy evidence cards.",
    title_max_pt=32, title_min_pt=21, title_box_h=1.02, title_y=.58,
    head_rule="brackets", kicker_prefix="PUBLIC RECORD / ", kicker_gap=.42, head_gap=.40,
    panel_radius=.04, card_radius=.04, card_header_h=.70, card_pad=.40,
    section_mode="line", section_width=4.5, footer_mode="technical", table_header="bg_alt",
    table_row_h=.44, cover_max_pt=48, cover_min_pt=28, cover_align="center", cover_rule_w=1.05,
    cover_side_max_pt=36, cover_plain_max_pt=44, end_max_pt=40,
    quote_mark=False, quote_align="center", quote_max_pt=28, bullets_max_pt=22,
    recommended_themes=("blueprint", "graphite", "clay"),
)
INDUSTRIAL_SAFETY = DeckStyle(
    name="industrial-safety", description="Safety briefings: high-contrast uppercase commands, thick alert rules and compact hazard panels.",
    title_max_pt=34, title_min_pt=22, title_upper=True, title_box_h=1.05, title_y=.38,
    head_rule="thick", kicker_prefix="SAFETY / ", kicker_gap=.28, head_gap=.42,
    panel_radius=0, card_radius=0, card_header_h=.58, card_pad=.28,
    section_mode="plain", section_width=3.2, footer_mode="technical", table_header="ink",
    table_row_h=.34, cover_max_pt=52, cover_min_pt=30, cover_rule_w=1.35,
    quote_mark=False, quote_max_pt=26, kpi_max_pt=44, bullets_max_pt=20,
    recommended_themes=("signal", "citrus", "graphite"),
)
CULINARY_WORKSHOP = DeckStyle(
    name="culinary-workshop", description="Cooking workshops: offset print rules, soft rounded cards and generous ingredient-card spacing.",
    title_max_pt=34, title_min_pt=22, title_box_h=.96, title_y=.56,
    head_rule="offset", kicker_prefix="TASTING / ", kicker_gap=.36, head_gap=.40,
    panel_radius=.14, card_radius=.14, card_header_h=.76, card_pad=.42,
    section_mode="line", section_width=4.35, footer_mode="page", table_header="bg_alt",
    table_row_h=.46, cover_max_pt=50, cover_min_pt=28, cover_rule_w=1.10,
    quote_align="center", quote_max_pt=28, bullets_max_pt=22,
    recommended_themes=("orchard", "clay", "rose"),
)
FASHION_LOOKBOOK = DeckStyle(
    name="fashion-lookbook", description="Fashion lookbooks: quiet centered titles, oversized covers, wide image-like cards and no folios.",
    title_max_pt=28, title_min_pt=20, head_align="center", head_rule="none",
    title_box_h=.75, title_y=.50, panel_radius=0, card_radius=0,
    card_header_h=.44, card_pad=.22, section_mode="plain", section_width=5.4,
    footer_mode="none", table_header="bg_alt", table_row_h=.34,
    cover_max_pt=60, cover_min_pt=34, cover_align="center", cover_rule_w=.45,
    cover_side_max_pt=44, cover_plain_max_pt=52, end_max_pt=46,
    quote_mark=False, quote_align="center", quote_max_pt=25, bullets_max_pt=19,
    recommended_themes=("gallery", "plum", "rose"),
)

FIELD_NOTES = DeckStyle(
    name="field-notes", description="Ecology and expedition reports: instrument-style labels, disciplined double rules and compact field panels.",
    title_max_pt=30, title_min_pt=20, title_font="body", title_box_h=.72, title_y=.38,
    head_rule="double", kicker_prefix="FIELD / ", kicker_gap=.28, head_gap=.32,
    panel_radius=0, card_header_h=.46, card_radius=0, card_pad=.24,
    section_mode="block", section_width=2.85, footer_mode="technical",
    table_header="ink", table_row_h=.36, cover_max_pt=46, cover_min_pt=27,
    cover_rule_w=.70, cover_side_max_pt=36, cover_plain_max_pt=42, end_max_pt=34,
    quote_mark=False, quote_max_pt=26, kpi_max_pt=38, bullets_max_pt=20,
    recommended_themes=("tundra", "matcha", "graphite"),
)
ARCADE = DeckStyle(
    name="arcade", description="Game-design pitches: readable uppercase mono titles, framed compositions and compact hard-edged cards.",
    title_max_pt=34, title_min_pt=22, title_font="mono", title_upper=True,
    title_box_h=.70, title_y=.46, head_align="left", head_rule="frame",
    kicker_prefix="PLAY / ", kicker_gap=.26, head_gap=.30,
    panel_radius=0, card_header_h=.46, card_radius=0, card_pad=.22,
    section_mode="block", section_width=3.6, footer_mode="index",
    table_header="ink", table_row_h=.34, cover_max_pt=52, cover_min_pt=29,
    cover_align="left", cover_rule_w=1.35, cover_side_max_pt=38,
    cover_plain_max_pt=48, end_max_pt=40, quote_mark=False, quote_max_pt=27,
    kpi_max_pt=44, bullets_max_pt=20,
    recommended_themes=("cobalt", "citrus", "signal"),
)
HOTEL_CONCIERGE = DeckStyle(
    name="hotel-concierge", description="Premium hospitality briefings: serif-friendly centered titles, quiet rules and generous rounded cards.",
    title_max_pt=30, title_min_pt=20, title_font="heading", title_box_h=.86, title_y=.54,
    head_align="center", head_rule="hairline", kicker_gap=.38, head_gap=.36,
    panel_radius=.18, card_header_h=.68, card_radius=.18, card_pad=.48,
    section_mode="line", section_width=4.7, footer_mode="page",
    table_header="bg_alt", table_row_h=.44, cover_max_pt=48, cover_min_pt=28,
    cover_align="center", cover_rule_w=.90, cover_side_max_pt=36,
    cover_plain_max_pt=44, end_max_pt=36, quote_mark=False, quote_align="center",
    quote_max_pt=26, kpi_max_pt=38, bullets_max_pt=21,
    recommended_themes=("plum", "clay", "rose"),
)
REPAIR_CAFE = DeckStyle(
    name="repair-cafe", description="Community repair workshops: friendly offset rules, warm rounded panels and lesson-style kickers.",
    title_max_pt=32, title_min_pt=21, title_font="heading", title_box_h=.82, title_y=.48,
    head_rule="offset", kicker_prefix="REPAIR / ", kicker_gap=.32, head_gap=.38,
    panel_radius=.18, card_header_h=.60, card_radius=.18, card_pad=.36,
    section_mode="plain", section_width=3.85, footer_mode="page",
    table_header="bg_alt", table_row_h=.40, cover_max_pt=48, cover_min_pt=28,
    cover_rule_w=1.15, cover_side_max_pt=36, cover_plain_max_pt=44, end_max_pt=34,
    quote_align="left", quote_max_pt=27, kpi_max_pt=38, bullets_max_pt=20,
    recommended_themes=("matcha", "orchard", "clay"),
)
TRANSIT_MAP = DeckStyle(
    name="transit-map", description="Public transport and wayfinding: route-scale mono titles, strong route rules and compact hard-edged diagrams.",
    title_max_pt=34, title_min_pt=22, title_font="mono", title_upper=True,
    title_box_h=.74, title_y=.40, head_rule="thick", kicker_prefix="ROUTE / ",
    kicker_gap=.28, head_gap=.32, panel_radius=0, card_header_h=.42,
    card_radius=0, card_pad=.20, section_mode="block", section_width=3.35,
    footer_mode="technical", footer_y=6.84, table_header="ink", table_row_h=.34,
    cover_max_pt=52, cover_min_pt=29, cover_rule_w=1.55,
    cover_side_max_pt=38, cover_plain_max_pt=50, end_max_pt=42,
    quote_mark=False, quote_max_pt=26, kpi_max_pt=44, bullets_max_pt=20,
    recommended_themes=("blueprint", "cobalt", "tundra"),
)
TYPE_SPECIMEN = DeckStyle(
    name="type-specimen", description="Typography and design workshops: very large display type, no title rule, minimal furniture and compact square panels.",
    title_max_pt=60, title_min_pt=34, title_box_h=1.40, title_y=.34,
    head_rule="none", kicker_gap=.30, head_gap=.30, panel_radius=0,
    card_header_h=.40, card_radius=0, card_pad=.18, section_mode="plain",
    section_width=4.85, footer_mode="index", table_header="bg_alt", table_row_h=.32,
    cover_max_pt=90, cover_min_pt=48, cover_rule_w=.30,
    cover_side_max_pt=66, cover_plain_max_pt=88, end_max_pt=58,
    quote_mark=False, quote_max_pt=30, kpi_max_pt=46, bullets_max_pt=20,
    recommended_themes=("gallery", "lavender", "plum"),
)
FLIGHT_DECK = DeckStyle(
    name="flight-deck", description="Aviation and mission operations: framed mono system headings, compact hazard cards, technical folios and dense data tables.",
    title_max_pt=32, title_min_pt=21, title_font="mono", title_upper=True,
    title_box_h=.70, title_y=.42, head_rule="frame", kicker_prefix="SYS / ",
    kicker_suffix=" //", kicker_gap=.24, head_gap=.28, panel_radius=0,
    card_header_h=.38, card_radius=0, card_pad=.18, section_mode="plain",
    section_width=3.10, footer_mode="technical", footer_y=6.78,
    table_header="ink", table_row_h=.28, cover_max_pt=48, cover_min_pt=28,
    cover_rule_w=.90, cover_side_max_pt=36, cover_plain_max_pt=44, end_max_pt=38,
    quote_mark=False, quote_max_pt=26, kpi_max_pt=46, bullets_max_pt=19,
    recommended_themes=("signal", "graphite", "nightwatch"),
)
SEED_BANK = DeckStyle(
    name="seed-bank", description="Agriculture and conservation catalogs: serif-friendly bracketed titles, accession kickers, generous rounded cards and page folios.",
    title_max_pt=32, title_min_pt=21, title_font="heading", title_box_h=.96,
    title_y=.56, head_rule="brackets", kicker_prefix="ACC / ", kicker_gap=.38,
    head_gap=.40, panel_radius=.16, card_header_h=.74, card_radius=.22,
    card_pad=.46, section_mode="line", section_width=4.45,
    footer_mode="page", footer_y=6.94, table_header="bg_alt", table_row_h=.44,
    cover_max_pt=50, cover_min_pt=28, cover_rule_w=1.05,
    cover_side_max_pt=36, cover_plain_max_pt=48, end_max_pt=40,
    quote_mark=False, quote_max_pt=27, kpi_max_pt=40, bullets_max_pt=21,
    recommended_themes=("orchard", "clay", "rose"),
)


FLEX_MAGAZINE = DeckStyle(
    name="flex-magazine", description="Magazine mastheads, target motifs and poster-scale show-off covers.",
    title_max_pt=54, title_min_pt=30, title_upper=True, head_rule="thick",
    panel_radius=0, card_radius=0, card_header_h=.55, section_mode="line",
    footer_mode="index", cover_max_pt=80, cover_min_pt=54, cover_layout="masthead",
    cover_rule_w=1.4, quote_mark=False, kpi_max_pt=56,
)
SWISS_ASYMMETRY = DeckStyle(
    name="swiss-asymmetry", description="Strict Swiss grid interrupted by one huge off-axis circle.",
    title_max_pt=48, title_min_pt=28, head_rule="none", panel_radius=0,
    card_header_h=.50, section_mode="plain", footer_mode="index",
    cover_max_pt=88, cover_min_pt=48, cover_layout="asymmetric", cover_rule_w=.4,
    quote_mark=False,
)
NEO_BRUTALIST = DeckStyle(
    name="neo-brutalist", description="Neon fields, hard offset shadows and deliberately knocked-off-axis boxes.",
    title_max_pt=46, title_min_pt=26, title_upper=True, head_rule="thick",
    panel_radius=0, card_radius=0, card_header_h=.52, section_mode="block",
    footer_mode="technical", cover_max_pt=72, cover_min_pt=40,
    cover_layout="brutalist", cover_rule_w=1.2, quote_mark=False,
)
RED_PEN = DeckStyle(
    name="red-pen", description="Editorial before-and-after copy with visible red correction marks.",
    title_max_pt=34, title_min_pt=22, head_rule="offset", panel_radius=.02,
    card_radius=.02, card_header_h=.62, section_mode="line", footer_mode="page",
    cover_max_pt=52, cover_min_pt=30, cover_layout="markup", cover_rule_w=1.0,
)
SYNTHWAVE = DeckStyle(
    name="synthwave", description="Neon sunset, perspective grid and late-night gradient light.",
    title_max_pt=44, title_min_pt=26, head_rule="none", panel_radius=.04,
    card_radius=.04, card_header_h=.58, section_mode="plain", footer_mode="technical",
    cover_max_pt=68, cover_min_pt=38, cover_layout="synthwave", cover_align="center",
    cover_rule_w=1.2, quote_mark=False,
)
DATA_STORY = DeckStyle(
    name="data-story", description="One finding, one proof and a single decisive accent color.",
    title_max_pt=38, title_min_pt=24, head_rule="hairline", panel_radius=.02,
    card_radius=.02, card_header_h=.54, section_mode="line", footer_mode="index",
    cover_max_pt=56, cover_min_pt=32, cover_layout="data", cover_rule_w=.8,
    quote_mark=False,
)
BROADSHEET = DeckStyle(
    name="broadsheet", description="Newsprint hierarchy, masthead rules and narrow editorial columns.",
    title_max_pt=40, title_min_pt=24, head_rule="double", panel_radius=0,
    card_radius=0, card_header_h=.50, section_mode="line", footer_mode="technical",
    cover_max_pt=58, cover_min_pt=32, cover_layout="broadsheet", cover_rule_w=1.0,
    quote_mark=False,
)
BAUHAUS = DeckStyle(
    name="bauhaus", description="Primary-color geometry, playful circles and utilitarian bold type.",
    title_max_pt=50, title_min_pt=28, title_upper=True, head_rule="thick",
    panel_radius=0, card_radius=0, card_header_h=.52, section_mode="block",
    footer_mode="index", cover_max_pt=72, cover_min_pt=40, cover_layout="bauhaus",
    cover_rule_w=1.2, quote_mark=False,
)
BLUEPRINT_SPEC = DeckStyle(
    name="blueprint-spec", description="Drafting-blue technical plates with cyan linework and mono annotations.",
    title_max_pt=32, title_min_pt=20, title_font="mono", title_upper=True,
    head_rule="double", kicker_prefix="SPEC / ", panel_radius=0,
    card_header_h=.46, section_mode="plain", footer_mode="technical", table_header="ink",
    cover_max_pt=50, cover_min_pt=28, cover_layout="blueprint", cover_rule_w=.9,
    quote_mark=False,
)
ENCORE = DeckStyle(
    name="encore", description="Maximum-scale repeated typography and violet-magenta curtain energy.",
    title_max_pt=60, title_min_pt=34, title_upper=True, head_rule="none",
    panel_radius=0, card_header_h=.48, section_mode="line", footer_mode="none",
    cover_max_pt=96, cover_min_pt=52, cover_layout="repeat", cover_align="center",
    cover_rule_w=.6, quote_mark=False,
)
ART_DECO = DeckStyle(
    name="art-deco", description="Symmetrical gold sunbursts, navy evening grounds and double frames.",
    title_max_pt=38, title_min_pt=24, head_align="center", head_rule="frame",
    panel_radius=.02, card_radius=.02, card_header_h=.58, section_mode="line",
    footer_mode="index", cover_max_pt=54, cover_min_pt=30, cover_layout="deco",
    cover_align="center", cover_rule_w=1.0, quote_mark=False,
)
OVERPRINT = DeckStyle(
    name="overprint", description="Translucent risograph inks, off-register type and overlapping color circles.",
    title_max_pt=44, title_min_pt=26, title_upper=True, head_rule="offset",
    panel_radius=.12, card_radius=.12, card_header_h=.62, section_mode="line",
    footer_mode="index", cover_max_pt=62, cover_min_pt=34, cover_layout="overprint",
    cover_align="center", cover_rule_w=1.1, quote_mark=False,
)
STARBURST = DeckStyle(
    name="starburst", description="Comic-book starbursts, hard shadows and unapologetic yellow-red contrast.",
    title_max_pt=52, title_min_pt=30, title_upper=True, head_rule="thick",
    panel_radius=0, card_radius=0, card_header_h=.50, section_mode="block",
    footer_mode="technical", cover_max_pt=76, cover_min_pt=42,
    cover_layout="starburst", cover_rule_w=1.3, quote_mark=False,
)
CODE_REVIEW = DeckStyle(
    name="code-review", description="Terminal windows, traffic-light status and precise lint-style annotations.",
    title_max_pt=30, title_min_pt=19, title_font="mono", head_rule="double",
    kicker_prefix="$ ", panel_radius=0, card_header_h=.44, section_mode="plain",
    footer_mode="technical", table_header="ink", cover_max_pt=44, cover_min_pt=26,
    cover_layout="code", cover_rule_w=.7, quote_mark=False,
)
NEGATIVE_SPACE = DeckStyle(
    name="negative-space", description="One circle, one statement and a large field of intentional silence.",
    title_max_pt=34, title_min_pt=22, head_rule="none", panel_radius=0,
    card_header_h=.46, section_mode="plain", footer_mode="none",
    cover_max_pt=52, cover_min_pt=30, cover_layout="negative", cover_align="left",
    cover_rule_w=.35, quote_mark=False,
)
ROUTE_STORY = DeckStyle(
    name="route-story", description="Transit-style routes, station nodes and a clear narrative main line.",
    title_max_pt=36, title_min_pt=22, head_rule="thick", panel_radius=.08,
    card_radius=.08, card_header_h=.50, section_mode="block", footer_mode="technical",
    cover_max_pt=52, cover_min_pt=30, cover_layout="route", cover_rule_w=1.2,
    quote_mark=False,
)
TAXONOMY = DeckStyle(
    name="taxonomy", description="Four-color classification columns for structured explainers.",
    title_max_pt=38, title_min_pt=23, title_upper=True, head_rule="frame",
    panel_radius=.06, card_radius=.06, card_header_h=.56, section_mode="block",
    footer_mode="index", cover_max_pt=56, cover_min_pt=32, cover_layout="taxonomy",
    cover_rule_w=1.0, quote_mark=False,
)
BOLD_INDEX = DeckStyle(
    name="bold-index", description="Extreme scale contrast with one giant numeral and compact proof text.",
    title_max_pt=64, title_min_pt=36, title_upper=True, head_rule="none",
    panel_radius=0, card_header_h=.44, section_mode="plain", footer_mode="none",
    cover_max_pt=88, cover_min_pt=56, cover_layout="stat", cover_align="left",
    cover_rule_w=.5, quote_mark=False, kpi_max_pt=64,
)
MAXIMUM_CONFETTI = DeckStyle(
    name="maximum-confetti", description="Maximum-volume confetti, radial rays and oversized declarative type.",
    title_max_pt=72, title_min_pt=40, title_upper=True, title_box_h=1.7,
    head_rule="none", panel_radius=0, card_header_h=.46, section_mode="line",
    footer_mode="none", cover_max_pt=80, cover_min_pt=60, cover_layout="maximal",
    cover_rule_w=1.6, quote_mark=False, kpi_max_pt=72,
)
WARP_DRIVE = DeckStyle(
    name="warp-drive", description="Vanishing-point speed lines and deep-blue cinematic acceleration.",
    title_max_pt=68, title_min_pt=38, title_upper=True, head_rule="none",
    panel_radius=.02, card_header_h=.48, section_mode="plain", footer_mode="none",
    cover_max_pt=96, cover_min_pt=56, cover_layout="warp", cover_align="center",
    cover_rule_w=.8, quote_mark=False,
)
SPREADSHEET_NOIR = DeckStyle(
    name="spreadsheet-noir", description="Dark dot-matrix ledgers, warning orange and oversized spreadsheet drama.",
    title_max_pt=48, title_min_pt=28, head_rule="frame", panel_radius=0,
    card_header_h=.44, section_mode="plain", footer_mode="technical", table_header="ink",
    cover_max_pt=68, cover_min_pt=38, cover_layout="spreadsheet", cover_rule_w=1.0,
    quote_mark=False,
)
CHROME_FUTURE = DeckStyle(
    name="chrome-future", description="Chrome-blue orbital rings, centered display type and polished gradient light.",
    title_max_pt=58, title_min_pt=32, title_upper=True, head_align="center",
    head_rule="none", panel_radius=.16, card_radius=.16, card_header_h=.58,
    section_mode="line", footer_mode="none", cover_max_pt=82, cover_min_pt=46,
    cover_layout="chrome", cover_align="left", cover_rule_w=1.2, quote_mark=False,
)
SYSTEM_OVERLOAD = DeckStyle(
    name="system-overload", description="RGB-split scanlines, repeated system labels and controlled visual overload.",
    title_max_pt=46, title_min_pt=26, title_font="mono", title_upper=True,
    head_rule="double", panel_radius=0, card_header_h=.42, section_mode="plain",
    footer_mode="technical", table_header="ink", cover_max_pt=64, cover_min_pt=36,
    cover_layout="glitch", cover_rule_w=1.1, quote_mark=False,
)
NEON_FIREWORKS = DeckStyle(
    name="neon-fireworks", description="Purple-night fireworks, confetti color and celebratory poster scale.",
    title_max_pt=64, title_min_pt=36, title_upper=True, head_align="center",
    head_rule="frame", panel_radius=.12, card_radius=.12, card_header_h=.54,
    section_mode="line", footer_mode="none", cover_max_pt=92, cover_min_pt=50,
    cover_layout="fireworks", cover_align="center", cover_rule_w=1.4, quote_mark=False,
)

_REFERENCE_STYLES = (
    FLEX_MAGAZINE, SWISS_ASYMMETRY, NEO_BRUTALIST, RED_PEN, SYNTHWAVE,
    DATA_STORY, BROADSHEET, BAUHAUS, BLUEPRINT_SPEC, ENCORE, ART_DECO,
    OVERPRINT, STARBURST, CODE_REVIEW, NEGATIVE_SPACE, ROUTE_STORY,
    TAXONOMY, BOLD_INDEX, MAXIMUM_CONFETTI, WARP_DRIVE, SPREADSHEET_NOIR,
    CHROME_FUTURE, SYSTEM_OVERLOAD, NEON_FIREWORKS,
)


_VISUAL_IDENTITIES = {
    "classic": {},
    "minimal": {"cover_layout": "minimal", "recommended_themes": ("gallery", "matcha", "tundra")},
    "editorial": {"cover_layout": "frame", "background_motif": "diagonal", "gradient_kind": "linear",
                  "gradient_from": "bg_alt", "gradient_to": "tint", "gradient_angle": 32,
                  "motif_opacity": .10, "image_treatment": "soft",
                  "recommended_themes": ("clay", "orchard", "rose")},
    "swiss": {"cover_layout": "poster", "background_motif": "blocks", "gradient_kind": "none",
              "recommended_themes": ("cobalt", "citrus", "metro")},
    "terminal": {"cover_layout": "spotlight", "background_motif": "grid", "gradient_kind": "linear",
                 "gradient_from": "bg_alt", "gradient_to": "accent", "gradient_angle": 90,
                 "image_treatment": "duotone", "diagram_style": "sequential",
                 "recommended_themes": ("signal", "cipher", "graphite")},
    "frame": {"cover_layout": "frame", "background_motif": "circles", "gradient_kind": "radial",
              "gradient_angle": 0, "image_treatment": "rounded", "diagram_style": "converge",
              "recommended_themes": ("lavender", "orchard", "rose")},
    "cinematic": {"cover_layout": "spotlight", "background_motif": "waves", "gradient_kind": "radial",
                  "gradient_from": "bg_alt", "gradient_to": "accent2", "image_treatment": "gradient",
                  "diagram_style": "fanout", "recommended_themes": ("nightwatch", "plum", "gallery")},
    "cypherphunk": {"cover_layout": "spotlight", "background_motif": "hexagons", "gradient_kind": "linear",
                    "gradient_from": "bg_alt", "gradient_to": "accent2", "gradient_angle": 135,
                    "motif_token": "accent", "image_treatment": "duotone", "diagram_style": "stepped",
                    "recommended_themes": ("cipher", "graphite", "nightwatch")},
    "corporate": {"cover_layout": "minimal", "background_motif": "none", "gradient_kind": "none",
                  "image_treatment": "none", "diagram_style": "parallel",
                  "recommended_themes": ("boardroom", "graphite", "cobalt")},
    "evil": {"cover_layout": "poster", "background_motif": "chevrons", "gradient_kind": "blob",
             "gradient_from": "accent", "gradient_to": "warn", "gradient_angle": 28,
             "motif_opacity": .26, "image_treatment": "gradient", "diagram_style": "converge",
             "recommended_themes": ("inferno", "nightwatch", "ember")},
    "good": {"cover_layout": "centered", "background_motif": "circles", "gradient_kind": "radial",
             "gradient_from": "tint", "gradient_to": "accent", "motif_opacity": .14,
             "image_treatment": "soft", "diagram_style": "fanout",
             "recommended_themes": ("rose", "orchard", "matcha")},
    "mega": {"cover_layout": "poster", "background_motif": "diagonal", "gradient_kind": "linear",
             "gradient_from": "accent", "gradient_to": "accent2", "gradient_angle": 18,
             "motif_opacity": .22, "image_treatment": "gradient", "diagram_style": "linear",
             "recommended_themes": ("citrus", "cobalt", "gallery")},
    "boring": {"cover_layout": "minimal", "background_motif": "none", "gradient_kind": "none",
               "recommended_themes": ("graphite", "blueprint", "matcha")},
    "dossier": {"cover_layout": "frame", "background_motif": "grid", "gradient_kind": "linear",
                "gradient_from": "bg_alt", "gradient_to": "tint", "gradient_angle": 75,
                "motif_token": "accent2", "image_treatment": "duotone", "diagram_style": "stepped",
                "recommended_themes": ("dossier", "graphite", "nightwatch")},
    "risograph": {"cover_layout": "poster", "background_motif": "dots", "gradient_kind": "blob",
                  "gradient_from": "accent", "gradient_to": "accent2", "gradient_angle": 210,
                  "motif_opacity": .22, "image_treatment": "soft", "diagram_style": "parallel",
                  "recommended_themes": ("risograph", "lavender", "orchard")},
    "newsroom": {"cover_layout": "split", "background_motif": "blocks", "gradient_kind": "linear",
                 "gradient_from": "bg_alt", "gradient_to": "tint", "gradient_angle": 0,
                 "motif_opacity": .12, "image_treatment": "none", "diagram_style": "linear",
                 "recommended_themes": ("newsroom", "metro", "gallery")},
    "observatory": {"cover_layout": "frame", "background_motif": "grid", "gradient_kind": "radial",
                    "gradient_from": "bg_alt", "gradient_to": "accent2", "motif_token": "accent",
                    "image_treatment": "duotone", "diagram_style": "converge",
                    "recommended_themes": ("observatory", "tundra", "cockpit")},
    "carnival": {"cover_layout": "centered", "background_motif": "circles", "gradient_kind": "blob",
                 "gradient_from": "accent", "gradient_to": "accent2", "gradient_angle": 155,
                 "motif_opacity": .24, "image_treatment": "rounded", "diagram_style": "fanout",
                 "recommended_themes": ("carnival", "neon", "rose")},
    "legal": {"cover_layout": "frame", "background_motif": "diagonal", "gradient_kind": "none",
              "motif_opacity": .07, "image_treatment": "none", "diagram_style": "sequential",
              "recommended_themes": ("legal", "graphite", "clay")},
    "classroom": {"cover_layout": "centered", "background_motif": "blocks", "gradient_kind": "linear",
                  "gradient_from": "tint", "gradient_to": "accent", "gradient_angle": 45,
                  "motif_opacity": .12, "image_treatment": "soft", "diagram_style": "sequential",
                  "recommended_themes": ("botanical", "matcha", "orchard")},
    "museum": {"cover_layout": "minimal", "background_motif": "circles", "gradient_kind": "radial",
               "gradient_from": "bg_alt", "gradient_to": "tint", "motif_opacity": .09,
               "image_treatment": "rounded", "diagram_style": "stepped",
               "recommended_themes": ("museum", "monochrome", "gallery")},
    "civic-hearing": {"cover_layout": "frame", "background_motif": "triangles", "gradient_kind": "linear",
                      "gradient_from": "bg_alt", "gradient_to": "tint2", "gradient_angle": 120,
                      "motif_opacity": .11, "image_treatment": "soft", "diagram_style": "parallel",
                      "recommended_themes": ("civic", "blueprint", "clay")},
    "industrial-safety": {"cover_layout": "diagonal", "background_motif": "chevrons",
                          "gradient_kind": "linear", "gradient_from": "accent", "gradient_to": "warn",
                          "gradient_angle": 315, "motif_opacity": .28, "image_treatment": "gradient",
                          "diagram_style": "parallel", "recommended_themes": ("ember", "inferno", "signal")},
    "culinary-workshop": {"cover_layout": "centered", "background_motif": "circles",
                          "gradient_kind": "radial", "gradient_from": "tint2", "gradient_to": "accent",
                          "motif_opacity": .15, "image_treatment": "rounded", "diagram_style": "sequential",
                          "recommended_themes": ("workshop", "orchard", "clay")},
    "fashion-lookbook": {"cover_layout": "minimal", "background_motif": "diagonal",
                         "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "tint2",
                         "gradient_angle": 60, "motif_opacity": .08, "image_treatment": "soft",
                         "diagram_style": "stepped", "recommended_themes": ("plum", "monochrome", "gallery")},
    "field-notes": {"cover_layout": "split", "background_motif": "grid", "gradient_kind": "linear",
                    "gradient_from": "bg_alt", "gradient_to": "accent", "gradient_angle": 105,
                    "motif_token": "accent2", "image_treatment": "duotone", "diagram_style": "stepped",
                    "recommended_themes": ("tundra", "botanical", "matcha")},
    "arcade": {"cover_layout": "poster", "background_motif": "dots", "gradient_kind": "radial",
               "gradient_from": "accent", "gradient_to": "accent2", "motif_opacity": .25,
               "image_treatment": "gradient", "diagram_style": "fanout",
               "recommended_themes": ("neon", "cobalt", "citrus")},
    "hotel-concierge": {"cover_layout": "spotlight", "background_motif": "circles",
                        "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                        "gradient_angle": 80, "motif_opacity": .13, "image_treatment": "rounded",
                        "diagram_style": "linear", "recommended_themes": ("concierge", "plum", "clay")},
    "repair-cafe": {"cover_layout": "centered", "background_motif": "blocks", "gradient_kind": "radial",
                    "gradient_from": "tint", "gradient_to": "accent2", "motif_opacity": .13,
                    "image_treatment": "soft", "diagram_style": "parallel",
                    "recommended_themes": ("matcha", "workshop", "orchard")},
    "transit-map": {"cover_layout": "split", "background_motif": "grid", "gradient_kind": "linear",
                    "gradient_from": "bg_alt", "gradient_to": "tint", "gradient_angle": 90,
                    "motif_token": "accent2", "image_treatment": "none", "diagram_style": "linear",
                    "recommended_themes": ("metro", "cobalt", "tundra")},
    "type-specimen": {"cover_layout": "poster", "background_motif": "blocks", "gradient_kind": "none",
                      "motif_opacity": .16, "image_treatment": "none", "diagram_style": "stepped",
                      "recommended_themes": ("monochrome", "gallery", "lavender")},
    "flight-deck": {"cover_layout": "frame", "background_motif": "triangles", "gradient_kind": "linear",
                    "gradient_from": "bg_alt", "gradient_to": "accent", "gradient_angle": 150,
                    "motif_token": "accent2", "image_treatment": "duotone", "diagram_style": "converge",
                    "recommended_themes": ("cockpit", "signal", "graphite")},
    "seed-bank": {"cover_layout": "centered", "background_motif": "hexagons", "gradient_kind": "radial",
                  "gradient_from": "tint", "gradient_to": "accent", "motif_opacity": .13,
                  "image_treatment": "soft", "diagram_style": "fanout",
                  "recommended_themes": ("orchard", "botanical", "clay")},
    "flex-magazine": {"cover_layout": "masthead", "background_motif": "targets",
                      "gradient_kind": "radial", "gradient_from": "accent2", "gradient_to": "accent",
                      "motif_opacity": .20, "image_treatment": "gradient", "diagram_style": "fanout",
                      "recommended_themes": ("flex-magazine", "carnival", "gallery")},
    "swiss-asymmetry": {"cover_layout": "asymmetric", "background_motif": "grid", "gradient_kind": "none",
                        "motif_opacity": .10, "image_treatment": "none", "diagram_style": "linear",
                        "recommended_themes": ("swiss-signal", "metro", "monochrome")},
    "neo-brutalist": {"cover_layout": "brutalist", "background_motif": "blocks",
                      "gradient_kind": "linear", "gradient_from": "accent", "gradient_to": "accent2",
                      "gradient_angle": 0, "motif_opacity": .24, "image_treatment": "gradient",
                      "diagram_style": "parallel", "recommended_themes": ("brutal-signal", "cobalt", "citrus")},
    "red-pen": {"cover_layout": "markup", "background_motif": "markup", "gradient_kind": "none",
                "motif_opacity": .16, "image_treatment": "soft", "diagram_style": "sequential",
                "recommended_themes": ("redline", "newsroom", "clay")},
    "synthwave": {"cover_layout": "synthwave", "background_motif": "grid",
                  "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent2",
                  "gradient_angle": 90, "motif_opacity": .22, "image_treatment": "gradient",
                  "diagram_style": "stepped", "recommended_themes": ("synthwave", "neon", "nightwatch")},
    "data-story": {"cover_layout": "data", "background_motif": "blocks", "gradient_kind": "none",
                   "motif_opacity": .12, "image_treatment": "none", "diagram_style": "linear",
                   "recommended_themes": ("data-red", "gallery", "graphite")},
    "broadsheet": {"cover_layout": "broadsheet", "background_motif": "columns", "gradient_kind": "none",
                   "motif_opacity": .12, "image_treatment": "none", "diagram_style": "sequential",
                   "recommended_themes": ("broadsheet", "legal", "dossier")},
    "bauhaus": {"cover_layout": "bauhaus", "background_motif": "primary", "gradient_kind": "none",
                "motif_opacity": .22, "image_treatment": "rounded", "diagram_style": "parallel",
                "recommended_themes": ("bauhaus", "cobalt", "citrus")},
    "blueprint-spec": {"cover_layout": "blueprint", "background_motif": "grid",
                       "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                       "gradient_angle": 90, "motif_opacity": .16, "image_treatment": "duotone",
                       "diagram_style": "stepped", "recommended_themes": ("blueprint-spec", "cockpit", "cobalt")},
    "encore": {"cover_layout": "repeat", "background_motif": "repeat",
               "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
               "motif_opacity": .24, "image_treatment": "gradient", "diagram_style": "fanout",
               "recommended_themes": ("encore", "plum", "carnival")},
    "art-deco": {"cover_layout": "deco", "background_motif": "sunburst",
                 "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                 "gradient_angle": 0, "motif_opacity": .16, "image_treatment": "soft",
                 "diagram_style": "converge", "recommended_themes": ("art-deco", "concierge", "plum")},
    "overprint": {"cover_layout": "overprint", "background_motif": "circles",
                  "gradient_kind": "blob", "gradient_from": "accent", "gradient_to": "accent2",
                  "gradient_angle": 155, "motif_opacity": .20, "image_treatment": "soft",
                  "diagram_style": "parallel", "recommended_themes": ("overprint", "risograph", "lavender")},
    "starburst": {"cover_layout": "starburst", "background_motif": "starburst",
                  "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                  "motif_opacity": .24, "image_treatment": "gradient", "diagram_style": "fanout",
                  "recommended_themes": ("starburst", "carnival", "citrus")},
    "code-review": {"cover_layout": "code", "background_motif": "grid",
                    "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                    "gradient_angle": 90, "motif_opacity": .14, "image_treatment": "duotone",
                    "diagram_style": "sequential", "recommended_themes": ("code-review", "signal", "cipher")},
    "negative-space": {"cover_layout": "negative", "background_motif": "none", "gradient_kind": "none",
                       "motif_opacity": .06, "image_treatment": "none", "diagram_style": "linear",
                       "recommended_themes": ("negative-space", "gallery", "museum")},
    "route-story": {"cover_layout": "route", "background_motif": "routes", "gradient_kind": "none",
                    "motif_opacity": .18, "image_treatment": "rounded", "diagram_style": "linear",
                    "recommended_themes": ("route-story", "metro", "tundra")},
    "taxonomy": {"cover_layout": "taxonomy", "background_motif": "columns",
                 "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                 "gradient_angle": 45, "motif_opacity": .16, "image_treatment": "rounded",
                 "diagram_style": "parallel", "recommended_themes": ("taxonomy", "civic", "botanical")},
    "bold-index": {"cover_layout": "stat", "background_motif": "blocks",
                   "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                   "motif_opacity": .20, "image_treatment": "gradient", "diagram_style": "stepped",
                   "recommended_themes": ("bold-index", "gallery", "lavender")},
    "maximum-confetti": {"cover_layout": "maximal", "background_motif": "confetti",
                         "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                         "gradient_angle": 20, "motif_opacity": .30, "image_treatment": "gradient",
                         "diagram_style": "fanout", "recommended_themes": ("maximum-confetti", "carnival", "neon")},
    "warp-drive": {"cover_layout": "warp", "background_motif": "speedlines",
                   "gradient_kind": "linear", "gradient_from": "bg_alt", "gradient_to": "accent",
                   "gradient_angle": 90, "motif_opacity": .22, "image_treatment": "gradient",
                   "diagram_style": "sequential", "recommended_themes": ("warp-drive", "nightwatch", "cockpit")},
    "spreadsheet-noir": {"cover_layout": "spreadsheet", "background_motif": "dotmatrix",
                         "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                         "motif_opacity": .22, "image_treatment": "duotone", "diagram_style": "parallel",
                         "recommended_themes": ("spreadsheet-noir", "inferno", "dossier")},
    "chrome-future": {"cover_layout": "chrome", "background_motif": "circles",
                      "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                      "motif_opacity": .18, "image_treatment": "gradient", "diagram_style": "converge",
                      "recommended_themes": ("chrome-future", "observatory", "nightwatch")},
    "system-overload": {"cover_layout": "glitch", "background_motif": "glitch",
                        "gradient_kind": "linear", "gradient_from": "accent", "gradient_to": "accent2",
                        "gradient_angle": 0, "motif_opacity": .24, "image_treatment": "duotone",
                        "diagram_style": "stepped", "recommended_themes": ("system-overload", "cipher", "neon")},
    "neon-fireworks": {"cover_layout": "fireworks", "background_motif": "fireworks",
                       "gradient_kind": "radial", "gradient_from": "accent", "gradient_to": "accent2",
                       "gradient_angle": 30, "motif_opacity": .28, "image_treatment": "gradient",
                       "diagram_style": "fanout", "recommended_themes": ("neon-fireworks", "carnival", "neon")},
}

STYLES: dict[str, DeckStyle] = {
    s.name: replace(s, **_VISUAL_IDENTITIES.get(s.name, {}))
    for s in (CLASSIC, MINIMAL, EDITORIAL, SWISS, TERMINAL, FRAME,
              CINEMATIC, CYPHERPHUNK, CORPORATE, EVIL, GOOD, MEGA,
              BORING, DOSSIER, RISOGRAPH, NEWSROOM, OBSERVATORY,
              CARNIVAL, LEGAL, CLASSROOM, MUSEUM, CIVIC_HEARING,
              INDUSTRIAL_SAFETY, CULINARY_WORKSHOP, FASHION_LOOKBOOK,
              FIELD_NOTES, ARCADE, HOTEL_CONCIERGE, REPAIR_CAFE,
              TRANSIT_MAP, TYPE_SPECIMEN, FLIGHT_DECK, SEED_BANK, *_REFERENCE_STYLES)
}
DEFAULT_STYLE = "classic"
_ALIASES = {"modern": "minimal", "bold": "swiss", "tech": "terminal",
            "outline": "frame", "keynote": "cinematic", "cyber": "cypherphunk",
            "boardroom": "corporate", "villain": "evil", "hopeful": "good",
            "poster": "mega", "plain": "boring", "casefile": "dossier"}

_ENUMS = {
    "title_font": {"heading", "body", "mono"},
    "head_align": {"left", "center"},
    "head_rule": {"hairline", "none", "thick", "double", "frame", "brackets", "offset"},
    "section_mode": {"block", "line", "plain"},
    "footer_mode": {"page", "index", "technical", "none"},
    "table_header": {"accent", "ink", "bg_alt"},
    "cover_align": {"left", "center"},
    "quote_align": {"left", "center"},
    "cover_layout": {"classic", "centered", "split", "poster", "diagonal", "spotlight", "frame", "minimal",
                     "masthead", "asymmetric", "brutalist", "markup", "synthwave", "data", "broadsheet",
                     "bauhaus", "blueprint", "repeat", "deco", "overprint", "starburst", "code", "negative",
                     "route", "taxonomy", "stat", "maximal", "warp", "spreadsheet", "chrome", "glitch", "fireworks"},
    "background_motif": {"none", "grid", "chevrons", "triangles", "hexagons", "circles", "diagonal", "waves", "dots", "blocks",
                         "targets", "markup", "columns", "primary", "repeat", "sunburst", "starburst", "routes",
                         "confetti", "speedlines", "dotmatrix", "glitch", "fireworks"},
    "gradient_kind": {"none", "linear", "radial", "blob"},
    "gradient_from": {"bg", "bg_alt", "tint", "tint2", "ink", "ink_soft", "accent", "accent2", "ok", "warn"},
    "gradient_to": {"bg", "bg_alt", "tint", "tint2", "ink", "ink_soft", "accent", "accent2", "ok", "warn"},
    "motif_token": {"bg", "bg_alt", "tint", "tint2", "ink", "ink_soft", "accent", "accent2", "ok", "warn"},
    "image_treatment": {"none", "rounded", "soft", "duotone", "gradient"},
    "diagram_style": {"linear", "sequential", "parallel", "converge", "fanout", "stepped"},
}
_BOOLS = {"title_upper", "quote_mark"}
_STRINGS = {"kicker_prefix", "kicker_suffix"}
_RANGES = {
    "title_max_pt": (12, 96), "title_min_pt": (10, 80),
    "title_box_h": (.5, 2.8), "title_y": (.2, 1.4),
    "kicker_gap": (.2, .8), "kicker_pt": (9, 20), "head_gap": (.15, .8),
    "body_bottom": (6.3, 7.1),
    "panel_radius": (0, .35), "card_header_h": (.35, 1.4),
    "card_body_gap": (.15, .55),
    "card_radius": (0, .35), "card_pad": (.12, .6), "section_width": (2.4, 6.0),
    "footer_y": (6.6, 7.35), "footer_pt": (8, 14),
    "table_row_h": (.24, .65), "table_pad_x": (.04, .20),
    "table_pad_y": (.01, .08),
    "cover_max_pt": (18, 110), "cover_min_pt": (14, 80),
    "cover_rule_w": (0, 3.0), "cover_side_max_pt": (18, 110),
    "cover_plain_max_pt": (18, 110), "end_max_pt": (18, 90),
    "quote_max_pt": (14, 60), "quote_min_pt": (10, 40),
    "kpi_max_pt": (18, 72), "bullets_max_pt": (12, 36),
    "gradient_angle": (0, 360), "motif_opacity": (0, .5),
}
_LOCKED = {"name", "description", "recommended_themes"}


def get_style(name: str | DeckStyle | None = None) -> DeckStyle:
    """Look up a style by name, accepting a ``DeckStyle`` for library callers."""
    if isinstance(name, DeckStyle):
        return name
    key = str(name or DEFAULT_STYLE).strip().lower()
    key = _ALIASES.get(key, key)
    if key not in STYLES:
        raise ValueError(f"Unknown style {name!r}. Valid styles: {', '.join(sorted(STYLES))}.")
    return STYLES[key]


def customize_style(style: str | DeckStyle | None,
                    options: dict | None) -> DeckStyle:
    """Return a validated style derivative; never mutate a preset or caller dict."""
    base = get_style(style)
    if options is None:
        return base
    if not isinstance(options, dict):
        raise ValueError("style_options must be an object of DeckStyle field overrides.")
    valid = {f.name for f in fields(DeckStyle)} - _LOCKED
    unknown = set(options) - valid
    if unknown:
        raise ValueError(f"Unknown style_option(s): {sorted(unknown)}. Valid: {sorted(valid)}.")
    clean = {}
    for key, value in options.items():
        if key in _ENUMS:
            if not isinstance(value, str) or value not in _ENUMS[key]:
                raise ValueError(f"style_options.{key} must be one of {sorted(_ENUMS[key])}; got {value!r}.")
        elif key in _BOOLS:
            if type(value) is not bool:
                raise ValueError(f"style_options.{key} must be true or false; got {value!r}.")
        elif key in _STRINGS:
            if not isinstance(value, str) or len(value) > 24:
                raise ValueError(f"style_options.{key} must be a string of at most 24 characters.")
        elif key in _RANGES:
            if value is None and key in {"cover_side_max_pt", "cover_plain_max_pt", "end_max_pt"}:
                clean[key] = None
                continue
            lo, hi = _RANGES[key]
            if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                raise ValueError(f"style_options.{key} must be a finite number between {lo} and {hi}.")
            if not lo <= value <= hi:
                raise ValueError(f"style_options.{key} must be between {lo} and {hi}; got {value}.")
        clean[key] = value
    out = replace(base, **clean)
    for prefix in ("title", "cover", "quote"):
        if getattr(out, f"{prefix}_min_pt") > getattr(out, f"{prefix}_max_pt"):
            raise ValueError(f"style_options.{prefix}_min_pt cannot exceed {prefix}_max_pt.")
    return out


def style_option_schema() -> list[dict]:
    """Machine-readable fine-tuning contract for CLI, MCP and documentation."""
    base = CLASSIC
    out = []
    for f in fields(DeckStyle):
        if f.name in _LOCKED:
            continue
        row = {"key": f.name, "default": getattr(base, f.name)}
        if f.name in _ENUMS:
            row.update(type="choice", allowed=sorted(_ENUMS[f.name]))
        elif f.name in _BOOLS:
            row["type"] = "boolean"
        elif f.name in _STRINGS:
            row["type"] = "string"
        else:
            lo, hi = _RANGES[f.name]
            row.update(type="number", min=lo, max=hi,
                       nullable=f.name in {"cover_side_max_pt", "cover_plain_max_pt", "end_max_pt"})
        out.append(row)
    return out


def style_catalog() -> list[dict]:
    """Machine-readable style catalog for the CLI and agent contract."""
    return [
        {"name": s.name, "description": s.description,
         "title": {"max_pt": s.title_max_pt, "min_pt": s.title_min_pt,
                   "box_h": s.title_box_h, "y": s.title_y,
                   "font": s.title_font, "uppercase": s.title_upper,
                   "align": s.head_align, "rule": s.head_rule},
         "components": {"panel_radius": s.panel_radius,
                        "card_radius": s.card_radius, "card_header_h": s.card_header_h,
                        "card_body_gap": s.card_body_gap, "card_pad": s.card_pad,
                        "body_bottom": s.body_bottom,
                        "section": s.section_mode, "section_width": s.section_width,
                        "footer": s.footer_mode, "table_header": s.table_header,
                        "table_row_h": s.table_row_h,
                        "table_pad_x": s.table_pad_x, "table_pad_y": s.table_pad_y},
         "cover": {"max_pt": s.cover_max_pt, "min_pt": s.cover_min_pt,
                   "align": s.cover_align, "rule_w": s.cover_rule_w,
                   "side_max_pt": s.cover_side_max_pt,
                   "plain_max_pt": s.cover_plain_max_pt,
                   "end_max_pt": s.end_max_pt},
         "quote": {"mark": s.quote_mark, "align": s.quote_align,
                   "max_pt": s.quote_max_pt, "min_pt": s.quote_min_pt},
         "type_scale": {"kicker_pt": s.kicker_pt, "footer_pt": s.footer_pt,
                        "kpi_max_pt": s.kpi_max_pt,
                        "bullets_max_pt": s.bullets_max_pt},
         "visuals": {"cover_layout": s.cover_layout,
                     "background_motif": s.background_motif,
                     "gradient": {"kind": s.gradient_kind,
                                  "from": s.gradient_from, "to": s.gradient_to,
                                  "angle": s.gradient_angle},
                     "motif_token": s.motif_token,
                     "motif_opacity": s.motif_opacity,
                     "image_treatment": s.image_treatment,
                     "diagram_style": s.diagram_style},
         "recommended_themes": list(s.recommended_themes)}
        for s in STYLES.values()
    ]
