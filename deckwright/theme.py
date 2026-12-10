"""Design tokens for Deckwright themes.

A theme is a small, frozen set of decisions: ground, ink, one or two accents,
and the type families. Everything the builder draws reads its colors and fonts
from here, so a deck stays coherent no matter which slide archetypes an agent
picks.

The built-in themes answer real presenting situations. The original five are
kept stable; the expanded set adds material, place and audience-specific
palettes for product launches, field research, teaching, hospitality and
operational reviews. Every theme carries a default layout style, which can
be overridden independently with the deck's ``style`` key.
"""

from __future__ import annotations

from dataclasses import dataclass


def rgb(hex_str: str):
    """Hex string -> pptx RGBColor."""
    from pptx.dml.color import RGBColor

    return RGBColor.from_string(hex_str.lstrip("#").upper())


@dataclass(frozen=True)
class Theme:
    name: str
    description: str
    bg: str            # slide ground
    bg_alt: str        # panels, section and end slides
    tint: str          # accent-tinted light wash: cards, table stripes
    tint2: str         # secondary-tinted wash: alternating panels
    ink: str           # primary text
    ink_soft: str      # secondary text, captions, footers
    accent: str        # primary accent
    accent2: str       # secondary accent / second series
    chart_palette: list  # series colors beyond the first two
    ok: str            # positive delta
    warn: str          # negative delta
    font_heading: str
    font_body: str
    font_mono: str     # numerals, kickers, dates, annotations
    default_style: str = "classic"

    def c(self, attr: str):
        """PPTX color for a token name (e.g. ``theme.c("ink")``)."""
        return rgb(getattr(self, attr))

    def hexes(self) -> dict:
        return {
            "bg": self.bg, "bg_alt": self.bg_alt,
            "tint": self.tint, "tint2": self.tint2,
            "ink": self.ink,
            "ink_soft": self.ink_soft, "accent": self.accent,
            "accent2": self.accent2,
            "chart_palette": self.chart_palette, "ok": self.ok, "warn": self.warn,
        }

    def series_color(self, i: int) -> str:
        """Color for series/chart element *i* (0-based)."""
        seq = [self.accent, self.accent2, *self.chart_palette]
        return seq[i % len(seq)]


BLUEPRINT = Theme(
    name="blueprint",
    description=("Architecture and roadmap decks: pale drafting paper, "
                 "drafting-ink blue, redline orange, monospace annotations."),
    bg="#F3F6FA", bg_alt="#E5EBF3", tint="#DFE9F7", tint2="#F0E5D7",
    ink="#1D2B3A", ink_soft="#5C6C7E",
    accent="#22558C", accent2="#C2571A",
    chart_palette=["#6B7A8C", "#2E8C8A", "#B08A3E", "#8A5C8E"],
    ok="#2E7D4F", warn="#B33A2E",
    font_heading="Segoe UI", font_body="Segoe UI", font_mono="Consolas",
)

SIGNAL = Theme(
    name="signal",
    description=("Dark-room screen-share decks: near-black ground, warm "
                 "off-white ink, amber phosphor accent."),
    bg="#17181C", bg_alt="#20222A", tint="#222A3D", tint2="#1E3135",
    ink="#ECECE6", ink_soft="#A2A6AE",
    accent="#F2A93B", accent2="#7FB4D6",
    chart_palette=["#9DBF9E", "#B79CD4", "#E88A7A", "#8E97A6"],
    ok="#8FD6A0", warn="#E88A7A",
    font_heading="Segoe UI", font_body="Segoe UI", font_mono="Consolas",
)

ORCHARD = Theme(
    name="orchard",
    description=("Teaching and research decks: sun paper, moss ink, leaf "
                 "green and clay orange, serif headings."),
    bg="#FAF6EE", bg_alt="#F0EAD9", tint="#E7EBD2", tint2="#F2E1D0",
    ink="#2C3527", ink_soft="#68705F",
    accent="#3F7D4E", accent2="#B85C38",
    chart_palette=["#7A5C3E", "#5E8CA7", "#C7A23F", "#6E4E6E"],
    ok="#3F7D4E", warn="#B33A2E",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
)

GALLERY = Theme(
    name="gallery",
    description=("Photo-led decks: gallery white, huge black type, a single "
                 "red-dot accent, full-bleed images."),
    bg="#FCFCFA", bg_alt="#EFEDE6", tint="#F0E8DC", tint2="#E9EFE4",
    ink="#141414", ink_soft="#6E6E6A",
    accent="#C8102E", accent2="#2B2B2B",
    chart_palette=["#9A917F", "#24364D", "#6B6B47", "#4E4E4E"],
    ok="#2E7D4F", warn="#C8102E",
    font_heading="Segoe UI", font_body="Segoe UI", font_mono="Consolas",
)

NIGHTWATCH = Theme(
    name="nightwatch",
    description=("War, history and strategy briefings: deep navy ground, "
                 "signal-light blue, radar teal, amber highlights. Aptos "
                 "type, cinema-scrim photos."),
    bg="#1C2433", bg_alt="#26324A", tint="#263652", tint2="#1F3A3E",
    ink="#E8ECF4", ink_soft="#9BA7BD",
    accent="#7AA2FF", accent2="#4DD4C6",
    chart_palette=["#FFC766", "#8B9DC9", "#6EC6A0", "#B79CD4"],
    ok="#6EC6A0", warn="#FF8A7A",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
)

COBALT = Theme(
    name="cobalt",
    description=("Product launches and exhibition graphics: electric "
                 "ultramarine on cool white, with a signal-orange counterpoint."),
    bg="#F7F8FC", bg_alt="#E8ECFA", tint="#DDE5FF", tint2="#FCE8D8",
    ink="#101A36", ink_soft="#526079",
    accent="#2547D4", accent2="#D85B2A",
    chart_palette=["#697A9C", "#008C95", "#A66B00", "#8756A6"],
    ok="#167044", warn="#B62D35",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="swiss",
)

CLAY = Theme(
    name="clay",
    description=("Architecture and material reviews: fired clay, porcelain "
                 "and a quiet sage counterweight."),
    bg="#FBF6F0", bg_alt="#F0E3D7", tint="#F2D9C9", tint2="#E5E9DC",
    ink="#35241E", ink_soft="#69564D",
    accent="#A84228", accent2="#436A56",
    chart_palette=["#7B6557", "#C07B3F", "#667E91", "#8A5670"],
    ok="#28633F", warn="#963724",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="editorial",
)

MATCHA = Theme(
    name="matcha",
    description=("Food, agriculture and craft briefings: powdered green, "
                 "charcoal leaf and persimmon accents."),
    bg="#F6F7EC", bg_alt="#E7EAD5", tint="#DCE5C2", tint2="#F6DFC5",
    ink="#25311F", ink_soft="#58634E",
    accent="#4D6B2F", accent2="#C45D32",
    chart_palette=["#89936E", "#3F7D75", "#B1872F", "#805B7D"],
    ok="#356834", warn="#A33E27",
    font_heading="Segoe UI", font_body="Segoe UI", font_mono="Consolas",
    default_style="minimal",
)

LAVENDER = Theme(
    name="lavender",
    description=("Teaching and creative workshops: pale violet, deep ink "
                 "and a raspberry accent for annotations."),
    bg="#FAF8FD", bg_alt="#EEE8F6", tint="#E5DCF4", tint2="#FBE5E6",
    ink="#2D2340", ink_soft="#62566F",
    accent="#6B48A8", accent2="#C84E67",
    chart_palette=["#85759B", "#287F83", "#B27B22", "#4F6FA8"],
    ok="#24653F", warn="#A63343",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="frame",
)

EMBER = Theme(
    name="ember",
    description=("Energy, hardware and incident reviews: blackened brown, "
                 "hot orange and a cool mint relief line."),
    bg="#1E1815", bg_alt="#2C221C", tint="#39291F", tint2="#26312D",
    ink="#FFF1DE", ink_soft="#C4AD96",
    accent="#FF9D45", accent2="#8FD1B0",
    chart_palette=["#E9C46A", "#9DC7D8", "#D8899B", "#A99BC8"],
    ok="#8FD1B0", warn="#FF8066",
    font_heading="Consolas", font_body="Segoe UI", font_mono="Consolas",
    default_style="terminal",
)

TUNDRA = Theme(
    name="tundra",
    description=("Climate, logistics and field science: glacial cyan, deep "
                 "polar ink and a subdued violet second signal."),
    bg="#F2F8FA", bg_alt="#DFEDF1", tint="#D3E7EE", tint2="#E6E3F2",
    ink="#132F3C", ink_soft="#495F6A",
    accent="#087D8C", accent2="#5B57A6",
    chart_palette=["#68879A", "#B26A2D", "#8B5C83", "#5A7D47"],
    ok="#247248", warn="#B33C3C",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="minimal",
)

CITRUS = Theme(
    name="citrus",
    description=("Consumer campaigns and energetic pitches: citrus-paper "
                 "yellow, olive ink and a sharp tomato accent."),
    bg="#FFFBE8", bg_alt="#F3EFC8", tint="#F6E77D", tint2="#E4ECD2",
    ink="#252B16", ink_soft="#5B6241",
    accent="#667500", accent2="#D65032",
    chart_palette=["#969B54", "#2F7C78", "#A66B24", "#7C5685"],
    ok="#39703C", warn="#A93428",
    font_heading="Arial", font_body="Arial", font_mono="Consolas",
    default_style="swiss",
)

PLUM = Theme(
    name="plum",
    description=("Culture, hospitality and premium research: aubergine "
                 "darkness, blush light and a brass highlight."),
    bg="#241B2D", bg_alt="#34263F", tint="#453052", tint2="#2D3D3B",
    ink="#F9EDF5", ink_soft="#C5AFC6",
    accent="#E7A8C8", accent2="#E8C36A",
    chart_palette=["#A9C3B1", "#94B9D8", "#D88982", "#B8A4D8"],
    ok="#A9D6AE", warn="#FF958C",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="cinematic",
)

ROSE = Theme(
    name="rose",
    description=("Health, people and care reports: dusty rose, burgundy ink "
                 "and a grounded sage counterpoint."),
    bg="#FCF6F5", bg_alt="#F2E2E0", tint="#F1D7D6", tint2="#E5ECE2",
    ink="#40272B", ink_soft="#70565B",
    accent="#A9455B", accent2="#4F735C",
    chart_palette=["#92717D", "#B87A52", "#657F9C", "#84658E"],
    ok="#2E663F", warn="#963A4D",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="editorial",
)

GRAPHITE = Theme(
    name="graphite",
    description=("Finance, legal and enterprise reviews: cool graphite, "
                 "drafting blue and a safety-orange annotation."),
    bg="#F5F6F7", bg_alt="#E5E8EB", tint="#DDE2E6", tint2="#EEE6DB",
    ink="#171B20", ink_soft="#59636D",
    accent="#2B5D88", accent2="#C65C21",
    chart_palette=["#77848F", "#3F7D70", "#A37926", "#795C87"],
    ok="#2D7047", warn="#AF3832",
    font_heading="Aptos", font_body="Aptos", font_mono="Consolas",
    default_style="classic",
)

CIPHER = Theme(
    name="cipher",
    description=("Cybersecurity and cyberpunk briefings: near-black green, "
                 "terminal green and electric purple signals."),
    bg="#07120E", bg_alt="#10231A", tint="#173C2C", tint2="#2A1D3D",
    ink="#F2FFF7", ink_soft="#B1C9BA",
    accent="#59E3A2", accent2="#B995FF",
    chart_palette=["#F4D35E", "#63C5DA", "#F48FB1", "#98A6B3"],
    ok="#72E6A7", warn="#FF9287",
    font_heading="Consolas", font_body="Segoe UI", font_mono="Consolas",
    default_style="cypherphunk",
)

INFERNO = Theme(
    name="inferno",
    description=("Fire, energy and incident-response decks: blackened ground, "
                 "signal yellow and hot red with industrial clarity."),
    bg="#120B09", bg_alt="#21100B", tint="#3B1B0D", tint2="#2D1712",
    ink="#FFF5E5", ink_soft="#D7B9A5",
    accent="#FFC400", accent2="#FF5B45",
    chart_palette=["#F28E2B", "#FF8FA3", "#E9D8A6", "#A9B4BE"],
    ok="#86D99B", warn="#FF6B5E",
    font_heading="Arial", font_body="Arial", font_mono="Consolas",
    default_style="industrial-safety",
)

BOARDROOM = Theme(
    name="boardroom",
    description=("Corporate and executive reviews: clean navy, steel blue "
                 "and cool paper for concise decision-making."),
    bg="#F7F9FC", bg_alt="#E7EDF4", tint="#DCE6F0", tint2="#E9EEF3",
    ink="#12233F", ink_soft="#4E6076",
    accent="#163B6D", accent2="#46627E",
    chart_palette=["#2F6B8A", "#6B7F8F", "#8A6D3B", "#66517C"],
    ok="#276749", warn="#A33737",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="corporate",
)

NEON = Theme(
    name="neon",
    description=("Arcade and game-design pitches: deep violet, cyan glow and "
                 "magenta highlights with a crisp dark-screen palette."),
    bg="#10071F", bg_alt="#1C0C33", tint="#291343", tint2="#102E3D",
    ink="#F8F2FF", ink_soft="#C9B9DF",
    accent="#37E7F2", accent2="#FF4FD8",
    chart_palette=["#A98BFF", "#F8E16C", "#6CFF9E", "#FF8A5B"],
    ok="#72F1A7", warn="#FF7185",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="arcade",
)

BOTANICAL = Theme(
    name="botanical",
    description=("Seedbank and conservation catalogs: warm cream, forest green "
                 "and ochre labels for living collections."),
    bg="#FBF7EC", bg_alt="#EEE8D6", tint="#E1E8D2", tint2="#F1E2C4",
    ink="#1F3528", ink_soft="#4B5946",
    accent="#275B3A", accent2="#835C13",
    chart_palette=["#71854D", "#3F7D75", "#B06F3C", "#76556F"],
    ok="#2E6B3E", warn="#9D3F32",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="seed-bank",
)

COCKPIT = Theme(
    name="cockpit",
    description=("Aviation and mission operations: instrument navy, cyan "
                 "readouts and amber alerts for rapid scanning."),
    bg="#071522", bg_alt="#0E2436", tint="#123449", tint2="#302A1D",
    ink="#F2F8FC", ink_soft="#AAC0CF",
    accent="#4DD8F0", accent2="#FFC857",
    chart_palette=["#82A6FF", "#9BD6B1", "#FF9B7A", "#B5A1D6"],
    ok="#7CE0AD", warn="#FF8C7A",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="flight-deck",
)

METRO = Theme(
    name="metro",
    description=("Transit and wayfinding decks: white space, black ink and "
                 "unmistakable red and blue route signals."),
    bg="#FFFFFF", bg_alt="#F0F2F4", tint="#E7ECF1", tint2="#F7E7E8",
    ink="#111318", ink_soft="#515B68",
    accent="#C8102E", accent2="#175CD3",
    chart_palette=["#2F6B4F", "#7A5C00", "#6B4E8A", "#5E6875"],
    ok="#1F6B3E", warn="#B4232D",
    font_heading="Arial", font_body="Arial", font_mono="Consolas",
    default_style="transit-map",
)

MONOCHROME = Theme(
    name="monochrome",
    description=("Typography and design reviews: strict black, white and gray "
                 "hierarchy with a literary serif voice."),
    bg="#FFFFFF", bg_alt="#EDEDED", tint="#E3E3E3", tint2="#F2F2F2",
    ink="#000000", ink_soft="#4A4A4A",
    accent="#1A1A1A", accent2="#555555",
    chart_palette=["#262626", "#4D4D4D", "#6E6E6E", "#8A8A8A"],
    ok="#2E2E2E", warn="#5A5A5A",
    font_heading="Georgia", font_body="Georgia", font_mono="Consolas",
    default_style="type-specimen",
)

CONCIERGE = Theme(
    name="concierge",
    description=("Hospitality and guest-experience briefings: deep teal, warm "
                 "gold and cream with a quiet premium tone."),
    bg="#082A2A", bg_alt="#103B38", tint="#174A43", tint2="#403923",
    ink="#FFF8E8", ink_soft="#C5D5CC",
    accent="#E8C56A", accent2="#78C9B8",
    chart_palette=["#A6D8C7", "#9BBBD9", "#E3A28D", "#B9A6D4"],
    ok="#8EDBB2", warn="#FF9B8C",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="hotel-concierge",
)

WORKSHOP = Theme(
    name="workshop",
    description=("Repair and making workshops: warm cream, terracotta tools "
                 "and sage materials for practical instruction."),
    bg="#FAF5EA", bg_alt="#EEE3D3", tint="#E7E9D9", tint2="#F0DDD0",
    ink="#332820", ink_soft="#62564B",
    accent="#9D412B", accent2="#42624B",
    chart_palette=["#7A6655", "#BC793F", "#667F91", "#85627F"],
    ok="#356B42", warn="#9B332B",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="repair-cafe",
)

DOSSIER_THEME = Theme(
    name="dossier",
    description="Investigations and case files: manila paper, espresso ink, evidence orange and muted teal.",
    bg="#F4EFE5", bg_alt="#E5DAC7", tint="#E9DDC7", tint2="#DCE7E2",
    ink="#2B211A", ink_soft="#66584B",
    accent="#93431F", accent2="#35675F",
    chart_palette=["#756452", "#B17A35", "#58798A", "#7D5E78"],
    ok="#356B45", warn="#A2342A",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="dossier",
)

RISOGRAPH_THEME = Theme(
    name="risograph",
    description="Zines and print workshops: fluorescent coral, soy ink violet and photocopy blue on warm stock.",
    bg="#FFF7ED", bg_alt="#F3E6D8", tint="#FFD9CF", tint2="#E4DDF5",
    ink="#251D2E", ink_soft="#66586B",
    accent="#B92B50", accent2="#5946A8",
    chart_palette=["#287E9B", "#B76721", "#68833D", "#8C4E7C"],
    ok="#2F6238", warn="#B32E3A",
    font_heading="Arial", font_body="Segoe UI", font_mono="Consolas",
    default_style="risograph",
)

NEWSROOM_THEME = Theme(
    name="newsroom",
    description="Live briefings and headlines: newsprint white, black ink and a single urgent red signal.",
    bg="#FAFAF7", bg_alt="#E9E9E3", tint="#E4E6E8", tint2="#F3E1DE",
    ink="#111111", ink_soft="#555B61",
    accent="#C51F2C", accent2="#1E5A78",
    chart_palette=["#70767B", "#9A6A24", "#3F745B", "#65527D"],
    ok="#27633E", warn="#B51F2A",
    font_heading="Arial", font_body="Arial", font_mono="Consolas",
    default_style="newsroom",
)

OBSERVATORY_THEME = Theme(
    name="observatory",
    description="Scientific instruments and field data: midnight navy, ion cyan and spectral lime readouts.",
    bg="#07111F", bg_alt="#10243A", tint="#12344A", tint2="#252540",
    ink="#F0F8FF", ink_soft="#B1C7D8",
    accent="#59D8E8", accent2="#B8E35A",
    chart_palette=["#82A9FF", "#F3C969", "#F08CA2", "#9AA8BA"],
    ok="#83E0A5", warn="#FF9287",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="observatory",
)

CARNIVAL_THEME = Theme(
    name="carnival",
    description="Festivals and community launches: electric pink, marigold and turquoise on a plum night ground.",
    bg="#24102E", bg_alt="#3A1744", tint="#51204F", tint2="#123F46",
    ink="#FFF4FB", ink_soft="#D7B9D2",
    accent="#FF7CBE", accent2="#FFC83D",
    chart_palette=["#39D6C4", "#8DA9FF", "#FF8A5B", "#B8E35A"],
    ok="#75E6A6", warn="#FF7A86",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="carnival",
)

LEGAL_THEME = Theme(
    name="legal",
    description="Contracts and compliance: deep advocate green, parchment and restrained brass annotations.",
    bg="#F7F4EB", bg_alt="#E7E3D6", tint="#DDE7DC", tint2="#EEE3CC",
    ink="#172B23", ink_soft="#526258",
    accent="#245841", accent2="#77561F",
    chart_palette=["#64766A", "#4E7180", "#9A5A43", "#715A7D"],
    ok="#2D6842", warn="#9B3E32",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="legal",
)

MUSEUM_THEME = Theme(
    name="museum",
    description="Exhibitions and collections: limestone, carbon black and a single oxidized-gold accession mark.",
    bg="#F3F0E8", bg_alt="#E3DED2", tint="#E8E2D5", tint2="#DFE5E1",
    ink="#191916", ink_soft="#5E5C54",
    accent="#76551F", accent2="#3F5D5B",
    chart_palette=["#77736A", "#9B513B", "#526F86", "#6E5878"],
    ok="#3D6847", warn="#963F32",
    font_heading="Georgia", font_body="Segoe UI", font_mono="Consolas",
    default_style="museum",
)

CIVIC_THEME = Theme(
    name="civic",
    description="Public hearings and consultation: open civic blue, brick red and accessible teal on pale stone.",
    bg="#F5F8FA", bg_alt="#E2EBF0", tint="#D8E7EF", tint2="#F2E3DE",
    ink="#142B3B", ink_soft="#526875",
    accent="#1E6285", accent2="#A34335",
    chart_palette=["#5C7B8D", "#3F7A68", "#9A6C2F", "#705B83"],
    ok="#2E6B47", warn="#A33D35",
    font_heading="Aptos Display", font_body="Aptos", font_mono="Consolas",
    default_style="civic-hearing",
)


FLEX_MAGAZINE = Theme(
    name="flex-magazine",
    description=("Editorial feature layouts: warm cream, plum ink, coral "
                 "highlights and schoolbook body type."),
    bg="#FFF3E0", bg_alt="#F5E6D2", tint="#F8E2CF", tint2="#F6EBDD",
    ink="#1B1035", ink_soft="#62516B",
    accent="#2C1749", accent2="#B52A17",
    chart_palette=["#FF4B2B", "#806000", "#356B68", "#6B4E8E"],
    ok="#2E6B3E", warn="#9E2F24",
    font_heading="Arial Black", font_body="Century Schoolbook", font_mono="Courier New",
    default_style="flex-magazine",
)

SWISS_SIGNAL = Theme(
    name="swiss-signal",
    description="Swiss grid briefings: off-white space, black type and a single red signal.",
    bg="#F4F4F0", bg_alt="#E8E8E3", tint="#E4E4DF", tint2="#F5E3E1",
    ink="#111111", ink_soft="#555550",
    accent="#C80500", accent2="#2B2B2B",
    chart_palette=["#E10600", "#5E5E5B", "#28557A", "#7A5C00"],
    ok="#2E6B3E", warn="#A11B2B",
    font_heading="Arial", font_body="Arial", font_mono="Courier New",
    default_style="swiss-asymmetry",
)

BRUTAL_SIGNAL = Theme(
    name="brutal-signal",
    description="Neo-brutalist statements: acid yellow, hard black borders and hot-pink interruptions.",
    bg="#E8FF00", bg_alt="#D8EC00", tint="#F3FF9C", tint2="#FFF0F7",
    ink="#0B0B0B", ink_soft="#4A4A00",
    accent="#111111", accent2="#B90068",
    chart_palette=["#D52A8D", "#5B21B6", "#2456D6", "#4A4A4A"],
    ok="#176B3A", warn="#A11B2B",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="neo-brutalist",
)

REDLINE = Theme(
    name="redline",
    description="Manuscript and legal reviews: white paper, black text and precise red annotations.",
    bg="#FFFFFF", bg_alt="#F1F1EF", tint="#E8E8E5", tint2="#F7EAEA",
    ink="#111111", ink_soft="#555555",
    accent="#C8102E", accent2="#3A3A38",
    chart_palette=["#1A1A1A", "#9E0C24", "#777772", "#6B4F3A"],
    ok="#2E6B3E", warn="#9E1B2D",
    font_heading="Century Schoolbook", font_body="Times New Roman", font_mono="Courier New",
    default_style="red-pen",
)

SYNTHWAVE = Theme(
    name="synthwave",
    description="Retro-future launches: plum darkness, hot pink and electric cyan with screen-glow type.",
    bg="#0A0614", bg_alt="#160B26", tint="#241039", tint2="#05202A",
    ink="#F8F2FF", ink_soft="#C9B9DF",
    accent="#FF2A8A", accent2="#21E6FF",
    chart_palette=["#B86CFF", "#F8E16C", "#82A6FF", "#FF9B6A"],
    ok="#72F1A7", warn="#FF7185",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="synthwave",
)

DATA_RED = Theme(
    name="data-red",
    description="Evidence-led data stories: warm paper, black type and restrained crimson emphasis.",
    bg="#F7F5EF", bg_alt="#ECE9E1", tint="#F0DFE1", tint2="#E5E9E7",
    ink="#111111", ink_soft="#5F5F5F",
    accent="#1C1C1A", accent2="#B83246",
    chart_palette=["#D1495B", "#4F5B66", "#28557A", "#7A5C00"],
    ok="#2E6B3E", warn="#9E2B39",
    font_heading="Century Schoolbook", font_body="Arial", font_mono="Courier New",
    default_style="data-story",
)

BROADSHEET = Theme(
    name="broadsheet",
    description="News and long-form analysis: newsprint, black type and traditional dark-red headlines.",
    bg="#EFE9DC", bg_alt="#E2DBCB", tint="#E6E0D4", tint2="#F0DEDC",
    ink="#111111", ink_soft="#555555",
    accent="#8B1E1E", accent2="#3A3A38",
    chart_palette=["#B33A38", "#74716A", "#28465E", "#6B4F3A"],
    ok="#2E6B3E", warn="#A12828",
    font_heading="Times New Roman", font_body="Times New Roman", font_mono="Courier New",
    default_style="broadsheet",
)

BAUHAUS = Theme(
    name="bauhaus",
    description="Bauhaus-inspired workshops: cream paper with primary blue, red and yellow geometry.",
    bg="#EFE9DC", bg_alt="#E3DDCF", tint="#E4E9F2", tint2="#F7E7AC",
    ink="#111111", ink_soft="#4A4A47",
    accent="#1D4E9E", accent2="#B01D17",
    chart_palette=["#D7261E", "#806000", "#2B2B2B", "#2F6F6A"],
    ok="#2E6B3E", warn="#A12828",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="bauhaus",
)

BLUEPRINT_SPEC = Theme(
    name="blueprint-spec",
    description="Technical specifications: drafting navy, cyan lines, yellow callouts and monospace type.",
    bg="#0D3B66", bg_alt="#092D52", tint="#123F63", tint2="#123E3A",
    ink="#FFFFFF", ink_soft="#B8D2E5",
    accent="#7FDBFF", accent2="#F2B705",
    chart_palette=["#7AA6CF", "#E1F2FA", "#FFB35C", "#7CD9AD"],
    ok="#8AE3B1", warn="#FF9B8B",
    font_heading="Courier New", font_body="Courier New", font_mono="Courier New",
    default_style="blueprint-spec",
)

ENCORE = Theme(
    name="encore",
    description="Stage and campaign finales: saturated violet, magenta spotlights and warm orange.",
    bg="#3A0CA3", bg_alt="#2E087F", tint="#451494", tint2="#47203D",
    ink="#FFFFFF", ink_soft="#E0D2FF",
    accent="#FF83BA", accent2="#FFB08E",
    chart_palette=["#F72585", "#FF9D76", "#FFD166", "#7FDBFF"],
    ok="#7CE0AD", warn="#FF9B8B",
    font_heading="Arial Black", font_body="Century Schoolbook", font_mono="Courier New",
    default_style="encore",
)

ART_DECO = Theme(
    name="art-deco",
    description="Art-deco showcases: midnight navy, brushed gold, cream and muted teal ornament.",
    bg="#0E1A24", bg_alt="#09131B", tint="#162B35", tint2="#2E2A1D",
    ink="#F3E9D2", ink_soft="#B8C8CC",
    accent="#D4AF63", accent2="#7FB3C5",
    chart_palette=["#FFF3D6", "#8FA9C3", "#D9956C", "#D7A0A8"],
    ok="#8FD6A0", warn="#FF9B8B",
    font_heading="Century Schoolbook", font_body="Arial", font_mono="Courier New",
    default_style="art-deco",
)

OVERPRINT = Theme(
    name="overprint",
    description="Print and zine decks: lavender stock with pink, blue and yellow overprint color.",
    bg="#E8DDF5", bg_alt="#E2D8F3", tint="#E5DCF5", tint2="#F6E7F0",
    ink="#251D2E", ink_soft="#62566F",
    accent="#2456D6", accent2="#AD2856",
    chart_palette=["#E33D70", "#806000", "#6B4E8E", "#2F6F6A"],
    ok="#2E6B3E", warn="#A12845",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="overprint",
)

STARBURST = Theme(
    name="starburst",
    description="Launch events and playful pitches: sunshine yellow, red bursts and near-black type.",
    bg="#FFD400", bg_alt="#F4CB00", tint="#FFF0A6", tint2="#FFF7D6",
    ink="#11111B", ink_soft="#4A3C00",
    accent="#15151A", accent2="#AD1824",
    chart_palette=["#D92E3A", "#B52C7A", "#5B21B6", "#555555"],
    ok="#115C30", warn="#9E1B2D",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="starburst",
)

CODE_REVIEW = Theme(
    name="code-review",
    description="Engineering reviews: terminal black with orange, green, red and yellow status signals.",
    bg="#11111B", bg_alt="#191924", tint="#242018", tint2="#16291F",
    ink="#F5F7FA", ink_soft="#B8BCC6",
    accent="#FF9F1C", accent2="#27C93F",
    chart_palette=["#FF5F56", "#FFBD2E", "#58A6FF", "#B79CD4"],
    ok="#72E6A7", warn="#FF7A86",
    font_heading="Courier New", font_body="Courier New", font_mono="Courier New",
    default_style="code-review",
)

NEGATIVE_SPACE = Theme(
    name="negative-space",
    description="Minimal portfolios and keynotes: white space, black type and a brick-red marker.",
    bg="#FFFFFF", bg_alt="#F0F0EE", tint="#E7E7E4", tint2="#F6EBE9",
    ink="#111111", ink_soft="#555555",
    accent="#A93225", accent2="#2B2B2B",
    chart_palette=["#BC3A2C", "#666666", "#28465E", "#7A6A58"],
    ok="#2E6B3E", warn="#9E1B2D",
    font_heading="Arial", font_body="Arial", font_mono="Courier New",
    default_style="negative-space",
)

ROUTE_STORY = Theme(
    name="route-story",
    description="Journey maps and service design: orange milestones, teal routes and navy structure.",
    bg="#FFFFFF", bg_alt="#F0F3F4", tint="#E6F2F0", tint2="#FFF0E0",
    ink="#14213D", ink_soft="#4C5A6F",
    accent="#1B2A6B", accent2="#187A70",
    chart_palette=["#B85C00", "#2A9D8F", "#3E6FB0", "#806000"],
    ok="#2E6B3E", warn="#A93225",
    font_heading="Arial", font_body="Arial", font_mono="Courier New",
    default_style="route-story",
)

TAXONOMY = Theme(
    name="taxonomy",
    description="Information architecture: dark navy with color-coded coral, yellow, green and blue.",
    bg="#111827", bg_alt="#0B1220", tint="#1D2333", tint2="#102E2B",
    ink="#F9FAFB", ink_soft="#C1C9D6",
    accent="#FF6B6B", accent2="#FFD166",
    chart_palette=["#06D6A0", "#4CC9F0", "#B79CD4", "#FF9F1C"],
    ok="#72E6A7", warn="#FF8A7A",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="taxonomy",
)

BOLD_INDEX = Theme(
    name="bold-index",
    description="Bold indexes and creative portfolios: violet fields, yellow labels and pink highlights.",
    bg="#5B21B6", bg_alt="#45188F", tint="#3C157A", tint2="#35145F",
    ink="#FFFFFF", ink_soft="#E5D9FF",
    accent="#FACC15", accent2="#FF9AE8",
    chart_palette=["#FF4FD8", "#B79CD4", "#67E8F9", "#FFB35C"],
    ok="#7CE0AD", warn="#FFA69A",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="bold-index",
)

MAXIMUM_CONFETTI = Theme(
    name="maximum-confetti",
    description="Celebration launches: deep red-orange with confetti-bright yellow, pink, cyan and green.",
    bg="#AC1700", bg_alt="#8C1100", tint="#3A0D0A", tint2="#2A1033",
    ink="#FFFFFF", ink_soft="#FFD1C7",
    accent="#FFE600", accent2="#FFB8F0",
    chart_palette=["#00F0FF", "#FF8DE4", "#A4FF7A", "#FFAB66"],
    ok="#7CFF4D", warn="#FFC09A",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="maximum-confetti",
)

WARP_DRIVE = Theme(
    name="warp-drive",
    description="Future mobility and space briefings: near-black space, electric blue and cyan trails.",
    bg="#03040A", bg_alt="#080D20", tint="#0C1838", tint2="#082A33",
    ink="#F8FAFF", ink_soft="#B8C7E8",
    accent="#6EA0FF", accent2="#22D3EE",
    chart_palette=["#2563EB", "#A78BFA", "#DCE7FF", "#86D99B"],
    ok="#7CE0AD", warn="#FF8A7A",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="warp-drive",
)

SPREADSHEET_NOIR = Theme(
    name="spreadsheet-noir",
    description="Financial investigations: black-brown ledgers, amber figures and red-orange warnings.",
    bg="#120B08", bg_alt="#1D130D", tint="#2B1D12", tint2="#24231B",
    ink="#FFFFFF", ink_soft="#D6C4B3",
    accent="#FFD27A", accent2="#FF7A00",
    chart_palette=["#FFE7C2", "#7FDBA2", "#78B7D0", "#B79CD4"],
    ok="#86D99B", warn="#FF9B7A",
    font_heading="Arial Black", font_body="Courier New", font_mono="Courier New",
    default_style="spreadsheet-noir",
)

CHROME_FUTURE = Theme(
    name="chrome-future",
    description="Futuristic hardware concepts: deep blue, chrome cyan and electric violet.",
    bg="#0B1D51", bg_alt="#071638", tint="#102854", tint2="#231D4A",
    ink="#F4F9FF", ink_soft="#B8C9E8",
    accent="#00F0FF", accent2="#C4A7FF",
    chart_palette=["#A78BFA", "#FF7EB5", "#5B8DEF", "#E8F6FF"],
    ok="#7CE0AD", warn="#FF9B8B",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="chrome-future",
)

SYSTEM_OVERLOAD = Theme(
    name="system-overload",
    description="High-intensity tech keynotes: purple overload with cyan interfaces and hot-pink alerts.",
    bg="#22004D", bg_alt="#190038", tint="#310763", tint2="#073B3D",
    ink="#FFFFFF", ink_soft="#D7C5E8",
    accent="#00FFF0", accent2="#FF73A0",
    chart_palette=["#FF0055", "#7CFF4D", "#FF9F1C", "#B79CD4"],
    ok="#7CE0AD", warn="#FF8A7A",
    font_heading="Arial Black", font_body="Courier New", font_mono="Courier New",
    default_style="system-overload",
)

NEON_FIREWORKS = Theme(
    name="neon-fireworks",
    description="Celebration and entertainment decks: purple night skies with multicolor neon fireworks.",
    bg="#2B0B4F", bg_alt="#1F073A", tint="#3D145B", tint2="#123D46",
    ink="#FFFFFF", ink_soft="#E4D6F5",
    accent="#FFE600", accent2="#00F0FF",
    chart_palette=["#FF2BD6", "#7CFF4D", "#FF7A00", "#B79CD4"],
    ok="#8AE3B1", warn="#FF9F6E",
    font_heading="Arial Black", font_body="Arial", font_mono="Courier New",
    default_style="neon-fireworks",
)


THEMES: dict[str, Theme] = {
    t.name: t for t in (BLUEPRINT, SIGNAL, ORCHARD, GALLERY, NIGHTWATCH,
                        COBALT, CLAY, MATCHA, LAVENDER, EMBER, TUNDRA,
                        CITRUS, PLUM, ROSE, GRAPHITE, CIPHER, INFERNO,
                        BOARDROOM, NEON, BOTANICAL, COCKPIT, METRO,
                        MONOCHROME, CONCIERGE, WORKSHOP, DOSSIER_THEME,
                        RISOGRAPH_THEME, NEWSROOM_THEME, OBSERVATORY_THEME,
                        CARNIVAL_THEME, LEGAL_THEME, MUSEUM_THEME, CIVIC_THEME,
                        FLEX_MAGAZINE, SWISS_SIGNAL, BRUTAL_SIGNAL, REDLINE,
                        SYNTHWAVE, DATA_RED, BROADSHEET, BAUHAUS,
                        BLUEPRINT_SPEC, ENCORE, ART_DECO, OVERPRINT,
                        STARBURST, CODE_REVIEW, NEGATIVE_SPACE, ROUTE_STORY,
                        TAXONOMY, BOLD_INDEX, MAXIMUM_CONFETTI, WARP_DRIVE,
                        SPREADSHEET_NOIR, CHROME_FUTURE, SYSTEM_OVERLOAD,
                        NEON_FIREWORKS)}
DEFAULT_THEME = "blueprint"


def get_theme(name: str | None = None) -> Theme:
    """Look up a theme by name; the default theme when *name* is falsy."""
    key = (name or DEFAULT_THEME).strip().lower()
    if key not in THEMES:
        valid = ", ".join(sorted(THEMES))
        raise ValueError(f"Unknown theme {name!r}. Valid themes: {valid}.")
    return THEMES[key]


def theme_catalog() -> list[dict]:
    """Machine-readable catalog for agents and the CLI."""
    return [
        {"name": t.name, "description": t.description,
         "colors": {k: v for k, v in t.hexes().items() if isinstance(v, str)},
         "fonts": {"heading": t.font_heading, "body": t.font_body,
                   "mono": t.font_mono},
         "default_style": t.default_style}
        for t in THEMES.values()
    ]
