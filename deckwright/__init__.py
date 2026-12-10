"""Deckwright — agent-built PowerPoint decks from open parts.

Built on python-pptx (OOXML) and Pillow (cover-crop), with the Model
Context Protocol as the agent surface. Charts stay native and editable;
pictures arrive by query; geometry is never the agent's job.
"""

from .audit import audit_deck, audit_themes, contrast_ratio, format_report
from .builder import BuilderError, DeckBuilder
from .charts import CHART_TYPES, ChartError
from .fit import fit_size
from .chart_validation import validate_chart_data
from .images import ImageError
from .spec import SLIDE_TYPES, SpecError, build_from_spec, build_map, spec_contract
from .preflight import preflight_spec
from .theme import DEFAULT_THEME, THEMES, Theme, get_theme, theme_catalog
from .styles import (DEFAULT_STYLE, STYLES, DeckStyle, customize_style,
                     get_style, style_catalog, style_option_schema)
from .motion import (ANIMATIONS, TRANSITIONS, MotionError, apply_animation,
                     apply_transition, motion_catalog, normalize_animation,
                     normalize_transition)
from .ai import (compact_catalog, motion_advisor, quick_contract,
                 repair_guide, spec_examples, style_advisor, visual_contract)
from .maps import (CAMERA_MODES, HIGHLIGHT_MODES, PROJECTIONS, MapError,
                   country_catalog, expand_selection, map_catalog,
                   normalize_map_options, region_catalog, render_map_frame)
from .chart_ooxml import validate_chart_parts
from .content import audit_content, extract_deck_text
from .ooxml import validate_ooxml
from .qa import qa_deck, validate_deck
from .render import RenderError, render_deck
from .concepts import (CONCEPTS, ConceptError, VisualConcept, concept_advisor,
                       concept_catalog, get_concept, validate_concept)
from .visual_ir import (SCENE_LIBRARY_NAMES, LayoutPlan, Rect, VisualError,
                        VisualNode, normalize_visual_spec, validate_visual_spec)
from .procedural_scenes import (SCENE_LIBRARY, SceneError, render_scene,
                                scene_catalog)
from .visual_compiler import VisualCompilerError, build_visual_slide

__version__ = "0.1.0"
__all__ = [
    "DeckBuilder", "build_from_spec", "build_map", "spec_contract", "SLIDE_TYPES",
    "CHART_TYPES", "validate_chart_data", "get_theme", "theme_catalog", "THEMES", "Theme",
    "DEFAULT_THEME", "DEFAULT_STYLE", "STYLES", "DeckStyle", "get_style",
    "customize_style", "style_catalog", "style_option_schema",
    "TRANSITIONS", "ANIMATIONS", "MotionError", "apply_transition",
    "apply_animation", "normalize_transition", "normalize_animation",
    "motion_catalog", "quick_contract", "compact_catalog", "visual_contract",
    "style_advisor", "motion_advisor", "spec_examples", "repair_guide", "fit_size",
    "PROJECTIONS", "CAMERA_MODES", "HIGHLIGHT_MODES", "MapError", "map_catalog",
    "country_catalog", "region_catalog", "expand_selection", "normalize_map_options",
    "render_map_frame", "SpecError", "BuilderError", "ChartError", "ImageError",
    "preflight_spec", "audit_deck", "audit_themes", "contrast_ratio", "format_report",
    "__version__",
    "validate_ooxml", "validate_chart_parts", "validate_deck", "qa_deck",
    "extract_deck_text", "audit_content", "render_deck", "RenderError",
    "CONCEPTS", "VisualConcept", "ConceptError", "concept_catalog", "get_concept",
    "validate_concept", "concept_advisor", "VisualError", "normalize_visual_spec",
    "validate_visual_spec", "Rect", "LayoutPlan", "VisualNode", "SCENE_LIBRARY_NAMES",
    "SceneError", "SCENE_LIBRARY", "scene_catalog", "render_scene",
    "VisualCompilerError", "build_visual_slide",
]
