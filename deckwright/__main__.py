"""CLI: ``python -m deckwright <command>``.

Commands:
  build SPEC.json [-o OUT.pptx] [--theme NAME] [--style NAME]
         [--style-option KEY=VALUE] [--transition NAME] [--animation NAME]
  themes [--compact]              list palettes
  styles [--compact]              list composition styles
  motions [--compact]             list transitions and animations
  maps [--full] [--pretty]       list map countries, regions and options
  map [COUNTRIES...] [--region NAME] [--group] [-o OUT.pptx]
         [--projection flat|globe] [--camera overview|pan|zoom]
         [--highlight-mode morph|fade|trail] [--stop JSON]
  schema [--compact]              print the contract
  check SPEC.json [--pretty]      offline validation; '-' reads stdin
  contract                        minimal AI contract
  visual-contract [--compact] [--pretty]  semantic layout grammar
  catalog                         compact AI catalog
  advise-style TASK [--pretty]   recommend theme/style
  advise-motion GOAL [--pretty]  recommend native motion
  concepts [--compact] [--pretty]   list visual concepts (full detail by default)
  advise-concept TASK [--audience TEXT] [--tone TEXT] [--pretty]
         recommend a visual concept or bounded program
  scenes [--compact] [--pretty]   list procedural scenes
  examples [NAME] [--pretty]     print buildable specs
  repair ERROR [--pretty]        turn an error into exact fixes
  audit DECK.pptx [--json]        contrast, alt text, fit
  validate DECK.pptx [--original SRC] [--json]  package + chart XML
  qa DECK.pptx [--json]           structural + accessibility + content QA
  text DECK.pptx                  extract slide text, charts, alt text and notes
  content-check DECK.pptx [--require-notes] [--json]
  render DECK.pptx [-o DIR] [--backend auto|powerpoint|libreoffice]
         [--width N] [--no-contact-sheet] [--json]
  serve                           run the MCP server
  demo [-o OUT.pptx]              build the example deck
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .ai import (compact_catalog, motion_advisor, quick_contract,
                 repair_guide, spec_examples, style_advisor, visual_contract)
from .preflight import preflight_spec
from .motion import motion_catalog
from .maps import CAMERA_MODES, HIGHLIGHT_MODES, PROJECTIONS, map_catalog
from .procedural_scenes import scene_catalog as scene_catalog_data
from .spec import build_from_spec, build_map, spec_contract
from .styles import style_catalog
from .theme import theme_catalog

_DEMO_SPEC = Path(__file__).parent.parent / "examples" / "demo_spec.json"


def _jsonish(value: str):
    try:
        return json.loads(value)
    except json.JSONDecodeError:
        return value


def _style_options(values) -> dict:
    out = {}
    for item in values or []:
        if "=" not in item:
            raise ValueError(f"--style-option needs KEY=VALUE; got {item!r}.")
        key, value = item.split("=", 1)
        key = key.strip()
        if not key:
            raise ValueError("--style-option key cannot be empty.")
        out[key] = _jsonish(value.strip())
    return out


def _cmd_build(args) -> int:
    spec_path = Path(args.spec)
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except OSError as exc:
        print(f"error: cannot read spec {spec_path}: {exc}", file=sys.stderr)
        return 1
    except json.JSONDecodeError as exc:
        print(f"error: {spec_path} is not valid JSON: {exc}", file=sys.stderr)
        return 1
    if not isinstance(spec, dict):
        print(f"error: spec must be a JSON object, got {type(spec).__name__}.",
              file=sys.stderr)
        return 1
    if args.theme:
        spec["theme"] = args.theme
    out = args.output or spec_path.with_suffix(".pptx")
    try:
        if args.style:
            spec["style"] = args.style
        if args.style_option:
            spec["style_options"] = _style_options(args.style_option)
        if args.transition:
            spec["transition"] = _jsonish(args.transition)
        if args.animation:
            spec["animation"] = _jsonish(args.animation)
        result = build_from_spec(spec, out)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: {exc}", file=sys.stderr)
        return 1
    for warning in result["warnings"]:
        print(f"warning: {warning}", file=sys.stderr)
    print(f"built {result['slides']} slides -> {result['output']} "
          f"(theme: {result['theme']}, style: {result['style']})")
    return 0


def _cmd_maps(args) -> int:
    _emit_json(map_catalog(compact=not args.full), args.pretty)
    return 0


def _cmd_map(args) -> int:
    if args.list_regions:
        _cmd_maps(args)
        return 0
    countries = list(args.countries)
    for raw in args.stop:
        try:
            stop = json.loads(raw)
        except json.JSONDecodeError as exc:
            print(f"error: --stop is not valid JSON: {exc}", file=sys.stderr)
            return 1
        if not isinstance(stop, dict):
            print("error: each --stop must be a JSON object.", file=sys.stderr)
            return 1
        countries.append(stop)
    if args.group and not args.region:
        print("error: --group requires at least one --region.", file=sys.stderr)
        return 1
    if not countries and not args.region:
        print("error: provide countries, --region, or --stop. "
              "Use 'python -m deckwright maps' to list regions.", file=sys.stderr)
        return 1
    try:
        result = build_map(
            countries=countries or None, regions=args.region or None,
            output_path=args.output, title=args.title, theme=args.theme or None,
            style=args.style or None, style_options=_style_options(args.style_option),
            projection=args.projection, camera=args.camera, zoom=args.zoom,
            highlight_mode=args.highlight_mode, highlight_color=args.highlight_color,
            land_color=args.land_color, ocean_color=args.ocean_color,
            border_color=args.border_color, duration_ms=args.duration_ms,
            advance_on_click=args.advance_on_click, show_labels=args.show_labels,
            subtitle=args.subtitle, note=args.note, footer=args.footer,
            author=args.author, language=args.language, group_regions=args.group,
            transition=_jsonish(args.transition) if args.transition else None,
            animation=_jsonish(args.animation) if args.animation else None)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: {exc}", file=sys.stderr)
        return 1
    for warning in result["warnings"]:
        print(f"warning: {warning}", file=sys.stderr)
    print(f"built {result['slides']} map slides -> {result['output']} "
          f"(theme: {result['theme']}, style: {result['style']})")
    return 0



def _cmd_styles(args) -> int:
    for style in style_catalog():
        if args.compact:
            print(f"{style['name']}: {style['description']} "
                  f"[{', '.join(style['recommended_themes'])}]")
        else:
            print(f"{style['name']:<12} {style['description']}")
            print(f"{'':<12} rule {style['title']['rule']} · "
                  f"title {style['title']['min_pt']:g}-{style['title']['max_pt']:g}pt · "
                  f"themes {', '.join(style['recommended_themes'])}")
    return 0


def _cmd_motions(args) -> int:
    catalog = motion_catalog(compact=args.compact)
    if args.compact:
        print(json.dumps(catalog, ensure_ascii=False, separators=(",", ":")))
        return 0
    print("transitions:", ", ".join(catalog["transitions"]))
    print("animations: ", ", ".join(catalog["animations"]))
    print("directions: ", ", ".join(catalog["directions"]))
    print("targets:    ", ", ".join(catalog["targets"]))
    print("sequences:  ", ", ".join(catalog["sequences"]))
    print("example transition:", json.dumps(catalog["example"]["transition"]))
    print("example animation: ", json.dumps(catalog["example"]["animation"]))
    return 0


def _cmd_themes(args) -> int:
    if args.compact:
        for theme in theme_catalog():
            print(f"{theme['name']}: {theme['description']} "
                  f"(style={theme['default_style']})")
        return 0
    from .audit import audit_themes

    contrast = {row["theme"]: row for row in audit_themes()}
    for theme in theme_catalog():
        row = contrast.get(theme["name"], {})
        print(f"{theme['name']:<10} {theme['description']}")
        print(f"{'':<10} ink on ground  {row.get('ink_on_bg', '?')}:1"
              f"  ·  secondary {row.get('soft_on_bg', '?')}:1"
              f"  ·  accent {row.get('accent_on_bg', '?')}:1")
        print(f"{'':<10} {theme['colors']['accent']} on {theme['colors']['bg']}"
              f"  ·  fonts {theme['fonts']['heading']}/{theme['fonts']['body']}"
              f"/{theme['fonts']['mono']}")
    return 0


def _cmd_schema(args) -> int:
    print(json.dumps(spec_contract(compact=args.compact),
                     indent=None if args.compact else 2,
                     separators=(",", ":") if args.compact else None))
    return 0


def _cmd_audit(args) -> int:
    from .audit import audit_deck, format_report

    try:
        report = audit_deck(args.deck)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot audit {args.deck}: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(report, indent=2) if args.json else format_report(report))
    return 0 if report["ok"] else 1


def _print_qa_report(report: dict, as_json: bool) -> None:
    if as_json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
        return
    print(report.get("path", ""))
    counts = report.get("counts", {})
    print(f"  {'PASS' if report.get('ok') else 'FAIL'} · "
          f"{counts.get('error', 0)} error(s), {counts.get('warning', 0)} warning(s), "
          f"{counts.get('info', 0)} note(s)")
    for issue in report.get("issues", []):
        where = issue.get("slide") or issue.get("location") or issue.get("part") or ""
        print(f"  {issue.get('severity', 'info').upper()} {where}: {issue.get('detail', '')}")


def _cmd_validate(args) -> int:
    from .qa import validate_deck

    try:
        report = validate_deck(args.deck, original=args.original or None)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot validate {args.deck}: {exc}", file=sys.stderr)
        return 1
    _print_qa_report(report, args.json)
    return 0 if report["ok"] else 1


def _cmd_qa(args) -> int:
    from .qa import qa_deck

    try:
        report = qa_deck(args.deck, original=args.original or None,
                         require_notes=args.require_notes)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot run QA on {args.deck}: {exc}", file=sys.stderr)
        return 1
    _print_qa_report(report, args.json)
    return 0 if report["ok"] else 1


def _cmd_text(args) -> int:
    from .content import extract_deck_text

    try:
        print(extract_deck_text(args.deck))
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot extract text from {args.deck}: {exc}", file=sys.stderr)
        return 1
    return 0


def _cmd_content_check(args) -> int:
    from .content import audit_content

    try:
        report = audit_content(args.deck, require_notes=args.require_notes)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot check content in {args.deck}: {exc}", file=sys.stderr)
        return 1
    _print_qa_report(report, args.json)
    return 0 if report["ok"] else 1


def _cmd_render(args) -> int:
    from .render import render_deck

    output = args.output or str(Path(args.deck).parent / f"renders_{Path(args.deck).stem}")
    try:
        report = render_deck(args.deck, output, backend=args.backend,
                             width=args.width, contact_sheet=args.contact_sheet)
    except Exception as exc:  # noqa: BLE001 - CLI must not traceback at users
        print(f"error: cannot render {args.deck}: {exc}", file=sys.stderr)
        return 1
    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        print(f"rendered {report.get('slide_count', report.get('slides', 0))} slides -> {report.get('output_dir', output)} "
              f"({report.get('backend', args.backend)})")
        for warning in report.get("warnings", []):
            print(f"warning: {warning}")
    return 0


def _cmd_check(args) -> int:
    try:
        raw = sys.stdin.read() if args.spec == "-" else Path(args.spec).read_text(encoding="utf-8-sig")
    except OSError as exc:
        print(f"error: cannot read spec {args.spec}: {exc}", file=sys.stderr)
        return 1
    report = preflight_spec(raw)
    print(json.dumps(report, ensure_ascii=False,
                     indent=2 if args.pretty else None,
                     separators=None if args.pretty else (",", ":")))
    return 0 if report["ok"] else 1


def _cmd_demo(args) -> int:
    args.spec, args.output, args.theme = str(_DEMO_SPEC), args.output, args.theme
    return _cmd_build(args)


def _cmd_quick_contract(_args) -> int:
    print(json.dumps(quick_contract(), ensure_ascii=False, separators=(",", ":")))
    return 0


def _cmd_compact_catalog(_args) -> int:
    print(json.dumps(compact_catalog(), ensure_ascii=False, separators=(",", ":")))
    return 0


def _emit_json(payload, pretty: bool = False) -> None:
    print(json.dumps(payload, ensure_ascii=False,
                     indent=2 if pretty else None,
                     separators=None if pretty else (",", ":")))


def _cmd_visual_contract(args) -> int:
    _emit_json(visual_contract(compact=True), args.pretty)
    return 0


def _cmd_scenes(args) -> int:
    _emit_json(scene_catalog_data(compact=True), args.pretty)
    return 0


def _cmd_style_advisor(args) -> int:
    _emit_json(style_advisor(args.task, args.audience, args.tone), args.pretty)
    return 0


def _cmd_motion_advisor(args) -> int:
    _emit_json(motion_advisor(args.goal), args.pretty)
    return 0


def _cmd_spec_examples(args) -> int:
    examples = spec_examples()
    if args.name:
        if args.name not in examples:
            print(f"error: unknown example {args.name!r}. Valid: {', '.join(examples)}",
                  file=sys.stderr)
            return 1
        examples = examples[args.name]
    _emit_json(examples, args.pretty)
    return 0


def _cmd_concepts(args) -> int:
    from .concepts import concept_catalog

    _emit_json(concept_catalog(compact=args.compact), args.pretty)
    return 0


def _cmd_advise_concept(args) -> int:
    from .concepts import concept_advisor

    _emit_json(concept_advisor(args.task, args.audience, args.tone), args.pretty)
    return 0


def _cmd_repair(args) -> int:
    _emit_json(repair_guide(args.error), args.pretty)
    return 0


def _add_look_args(parser) -> None:
    parser.add_argument("--theme", default="", help="override the spec theme")
    parser.add_argument("--style", default="", help="override the spec style")
    parser.add_argument("--style-option", action="append", default=[],
                        metavar="KEY=VALUE", help="validated style override; repeatable")
    parser.add_argument("--transition", default="",
                        help="native transition name or JSON object")
    parser.add_argument("--animation", default="",
                        help="entrance animation name or JSON object")


def _cmd_serve(_args) -> int:
    from .mcp_server import main as mcp_main

    mcp_main()
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="deckwright",
                                     description="Agent-built PowerPoint decks.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    build_parser = sub.add_parser("build", help="build a deck from a JSON spec")
    build_parser.add_argument("spec", help="path to spec .json")
    build_parser.add_argument("-o", "--output", default="", help="output .pptx path")
    _add_look_args(build_parser)
    build_parser.set_defaults(fn=_cmd_build)

    maps_parser = sub.add_parser("maps", help="list countries, regions and map options")
    maps_parser.add_argument("--full", action="store_true", help="include all country metadata")
    maps_parser.add_argument("--pretty", action="store_true", help="pretty-print JSON")
    maps_parser.set_defaults(fn=_cmd_maps)

    map_parser = sub.add_parser("map", help="build a click-through country Morph tour")
    map_parser.add_argument("countries", nargs="*", help="country names or ISO codes")
    map_parser.add_argument("--region", action="append", default=[], metavar="NAME",
                            help="region to expand; repeatable (Africa, Europe, World, ...)")
    map_parser.add_argument("--stop", action="append", default=[], metavar="JSON",
                            help="custom stop object with country/region, label, detail, group or color")
    map_parser.add_argument("--group", action="store_true",
                            help="highlight each --region as one grouped stop")
    map_parser.add_argument("--list-regions", action="store_true", help="print the map catalog")
    map_parser.add_argument("--full", action="store_true", help="with --list-regions, include countries")
    map_parser.add_argument("--pretty", action="store_true", help="pretty-print catalog JSON")
    map_parser.add_argument("-o", "--output", default="country_tour.pptx", help="output .pptx path")
    map_parser.add_argument("--title", default="Country tour")
    map_parser.add_argument("--subtitle", default="")
    map_parser.add_argument("--note", default="")
    map_parser.add_argument("--footer", default="")
    map_parser.add_argument("--author", default="")
    map_parser.add_argument("--language", default="en-US")
    map_parser.add_argument("--theme", default="")
    map_parser.add_argument("--style", default="")
    map_parser.add_argument("--style-option", action="append", default=[], metavar="KEY=VALUE")
    map_parser.add_argument("--projection", choices=PROJECTIONS, default="flat")
    map_parser.add_argument("--camera", choices=CAMERA_MODES, default="pan")
    map_parser.add_argument("--zoom", type=float, default=2.0)
    map_parser.add_argument("--highlight-mode", choices=HIGHLIGHT_MODES, default="morph")
    map_parser.add_argument("--highlight-color", default="#22C55E")
    map_parser.add_argument("--land-color", default=None)
    map_parser.add_argument("--ocean-color", default=None)
    map_parser.add_argument("--border-color", default=None)
    map_parser.add_argument("--duration-ms", type=int, default=1100)
    map_parser.add_argument("--advance-on-click", action=argparse.BooleanOptionalAction, default=True)
    map_parser.add_argument("--show-labels", action=argparse.BooleanOptionalAction, default=True)
    map_parser.add_argument("--transition", default="", help="optional native transition override")
    map_parser.add_argument("--animation", default="", help="optional entrance animation override")
    map_parser.set_defaults(fn=_cmd_map)


    for name, help_text, handler in (
            ("themes", "list themes", _cmd_themes),
            ("styles", "list composition styles", _cmd_styles),
            ("motions", "list transitions and animations", _cmd_motions),
            ("schema", "print the slide contract", _cmd_schema)):
        command = sub.add_parser(name, help=help_text)
        command.add_argument("--compact", action="store_true")
        command.set_defaults(fn=handler)

    sub.add_parser("contract", help="minimal AI contract").set_defaults(fn=_cmd_quick_contract)
    sub.add_parser("catalog", help="compact AI catalog").set_defaults(fn=_cmd_compact_catalog)

    visual_contract_parser = sub.add_parser("visual-contract",
                                            help="semantic layout grammar")
    visual_contract_parser.add_argument("--compact", action="store_true",
                                        help="compact grammar (default)")
    visual_contract_parser.add_argument("--pretty", action="store_true",
                                        help="pretty-print JSON")
    visual_contract_parser.set_defaults(fn=_cmd_visual_contract)

    advisor = sub.add_parser("advise-style", help="recommend a theme/style")
    advisor.add_argument("task")
    advisor.add_argument("--audience", default="")
    advisor.add_argument("--tone", default="")
    advisor.add_argument("--pretty", action="store_true", help="pretty-print JSON")
    advisor.set_defaults(fn=_cmd_style_advisor)

    motion_advisor_parser = sub.add_parser("advise-motion", help="recommend native motion")
    motion_advisor_parser.add_argument("goal")
    motion_advisor_parser.add_argument("--pretty", action="store_true", help="pretty-print JSON")
    motion_advisor_parser.set_defaults(fn=_cmd_motion_advisor)

    concept_parser = sub.add_parser("concepts", help="list visual concepts and operators")
    concept_parser.add_argument("--compact", action="store_true")
    concept_parser.add_argument("--pretty", action="store_true")
    concept_parser.set_defaults(fn=_cmd_concepts)

    scenes_parser = sub.add_parser("scenes", help="list procedural scenes")
    scenes_parser.add_argument("--compact", action="store_true",
                               help="compact catalog (default)")
    scenes_parser.add_argument("--pretty", action="store_true",
                               help="pretty-print JSON")
    scenes_parser.set_defaults(fn=_cmd_scenes)

    concept_advisor_parser = sub.add_parser("advise-concept", help="recommend a visual concept")
    concept_advisor_parser.add_argument("task")
    concept_advisor_parser.add_argument("--audience", default="")
    concept_advisor_parser.add_argument("--tone", default="")
    concept_advisor_parser.add_argument("--pretty", action="store_true")
    concept_advisor_parser.set_defaults(fn=_cmd_advise_concept)

    examples_parser = sub.add_parser("examples", help="print buildable example specs")
    examples_parser.add_argument("name", nargs="?", default="")
    examples_parser.add_argument("--pretty", action="store_true", help="pretty-print JSON")
    examples_parser.set_defaults(fn=_cmd_spec_examples)

    repair_parser = sub.add_parser("repair", help="turn an error into exact fixes")
    repair_parser.add_argument("error")
    repair_parser.add_argument("--pretty", action="store_true", help="pretty-print JSON")
    repair_parser.set_defaults(fn=_cmd_repair)

    check_parser = sub.add_parser("check", help="validate a spec offline without building")
    check_parser.add_argument("spec", help="path to spec .json, or '-' for stdin")
    check_parser.add_argument("--pretty", action="store_true", help="pretty-print diagnostics")
    check_parser.set_defaults(fn=_cmd_check)

    audit_parser = sub.add_parser("audit", help="check contrast, alt text and fit")
    audit_parser.add_argument("deck", help="path to a .pptx")
    audit_parser.add_argument("--json", action="store_true")
    audit_parser.set_defaults(fn=_cmd_audit)

    validate_parser = sub.add_parser("validate", help="validate OOXML package and native chart XML")
    validate_parser.add_argument("deck", help="path to a .pptx or .potx")
    validate_parser.add_argument("--original", default="", help="template/source to baseline")
    validate_parser.add_argument("--json", action="store_true")
    validate_parser.set_defaults(fn=_cmd_validate)

    qa_parser = sub.add_parser("qa", help="run structural, accessibility and content QA")
    qa_parser.add_argument("deck", help="path to a .pptx or .potx")
    qa_parser.add_argument("--original", default="", help="template/source to baseline")
    qa_parser.add_argument("--require-notes", action="store_true")
    qa_parser.add_argument("--json", action="store_true")
    qa_parser.set_defaults(fn=_cmd_qa)

    text_parser = sub.add_parser("text", help="extract slide text, chart data, alt text and notes")
    text_parser.add_argument("deck", help="path to a .pptx or .potx")
    text_parser.set_defaults(fn=_cmd_text)

    content_parser = sub.add_parser("content-check", help="check placeholders and slide content")
    content_parser.add_argument("deck", help="path to a .pptx or .potx")
    content_parser.add_argument("--require-notes", action="store_true")
    content_parser.add_argument("--json", action="store_true")
    content_parser.set_defaults(fn=_cmd_content_check)

    render_parser = sub.add_parser("render", help="render slides and build visual-QA contact sheets")
    render_parser.add_argument("deck", help="path to a .pptx")
    render_parser.add_argument("-o", "--output", default="", help="output directory")
    render_parser.add_argument("--backend", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    render_parser.add_argument("--width", type=int, default=1600)
    render_parser.add_argument("--no-contact-sheet", dest="contact_sheet", action="store_false")
    render_parser.set_defaults(fn=_cmd_render, contact_sheet=True)
    render_parser.add_argument("--json", action="store_true")

    sub.add_parser("serve", help="run the MCP server (stdio)").set_defaults(fn=_cmd_serve)

    demo_parser = sub.add_parser("demo", help="build the example deck")
    demo_parser.add_argument("-o", "--output", default="deckwright_demo.pptx")
    _add_look_args(demo_parser)
    demo_parser.set_defaults(fn=_cmd_demo)

    args = parser.parse_args(argv)
    return int(args.fn(args) or 0)


if __name__ == "__main__":
    raise SystemExit(main())
