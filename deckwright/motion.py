"""Native PowerPoint transitions and entrance animations.

The builders emit standard PresentationML ``p:transition`` and ``p:timing``
parts. Nothing is rasterized or simulated with duplicate shapes, and the
module has no COM dependency. PowerPoint remains the final compatibility
oracle; tests inspect the emitted OOXML and the showcase is opened there.
"""

from __future__ import annotations

import math
from lxml import etree
from pptx.oxml.ns import qn

P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
TRANSITIONS = ("none", "cut", "fade", "push", "wipe", "split", "cover",
               "dissolve", "random", "circle", "diamond", "plus", "morph")
ANIMATIONS = ("none", "appear", "fade", "fly", "wipe", "zoom",
              "dissolve", "blinds", "checkerboard", "diamond", "random-bar", "wheel")
_PRESETS = {
    "appear": 1, "fade": 10, "fly": 2, "wipe": 22, "zoom": 23,
    "dissolve": 9, "blinds": 3, "checkerboard": 5, "diamond": 8,
    "random-bar": 14, "wheel": 21,
}
_SUBTYPES = {
    "appear": 0, "fade": 0, "fly": 4, "wipe": 4, "zoom": 16,
    "dissolve": 0, "blinds": 10, "checkerboard": 10, "diamond": 16,
    "random-bar": 10, "wheel": 1,
}
_FIXED_FILTERS = {
    "fade": "fade",
    "dissolve": "dissolve",
    "blinds": "blinds(horizontal)",
    "checkerboard": "checkerboard(across)",
    "diamond": "diamond(in)",
    "random-bar": "randombar(horizontal)",
    "wheel": "wheel(1)",
}
_DIRECTIONS = {"left": "l", "right": "r", "up": "u", "down": "d"}
_WIPE_DIRECTIONS = {
    "left": "wipe(right)", "right": "wipe(left)",
    "up": "wipe(down)", "down": "wipe(up)",
}


class MotionError(ValueError):
    """A motion setting that names an invalid effect, target or duration."""


def _number(value, key: str, lo: int, hi: int) -> int:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise MotionError(f"{key} must be a number between {lo} and {hi}; got {value!r}.")
    if not lo <= value <= hi or not math.isfinite(value) or int(value) != value:
        raise MotionError(f"{key} must be a whole number between {lo} and {hi}; got {value!r}.")
    return int(value)


def normalize_transition(spec) -> dict | None:
    """Validate a transition string/object. ``None`` and ``'none'`` emit none."""
    if spec is None:
        return None
    if isinstance(spec, str):
        spec = {"type": spec}
    if not isinstance(spec, dict):
        raise MotionError("transition must be a string or an object.")
    allowed = {"type", "duration_ms", "direction", "advance_on_click", "advance_after_s"}
    unknown = set(spec) - allowed
    if unknown:
        raise MotionError(f"Unknown transition key(s): {sorted(unknown)}. Valid: {sorted(allowed)}.")
    kind = str(spec.get("type", "fade")).strip().lower()
    if kind not in TRANSITIONS:
        raise MotionError(f"Unknown transition {kind!r}. Valid: {', '.join(TRANSITIONS)}.")
    if kind == "none":
        return None
    direction = str(spec.get("direction", "left")).strip().lower()
    if direction not in _DIRECTIONS:
        raise MotionError(f"transition.direction must be one of {sorted(_DIRECTIONS)}; got {direction!r}.")
    click = spec.get("advance_on_click", True)
    if type(click) is not bool:
        raise MotionError("transition.advance_on_click must be true or false.")
    after = spec.get("advance_after_s")
    if after is not None:
        after = _number(after, "transition.advance_after_s", 1, 120)
    return {
        "type": kind,
        "duration_ms": _number(spec.get("duration_ms", 700), "transition.duration_ms", 100, 5000),
        "direction": direction,
        "advance_on_click": click,
        "advance_after_s": after,
    }


def normalize_animation(spec) -> dict | None:
    """Validate an entrance-animation string/object."""
    if spec is None:
        return None
    if isinstance(spec, str):
        spec = {"effect": spec}
    if not isinstance(spec, dict):
        raise MotionError("animation must be a string or an object.")
    allowed = {"effect", "target", "duration_ms", "delay_ms", "stagger_ms",
               "sequence", "direction"}
    unknown = set(spec) - allowed
    if unknown:
        raise MotionError(f"Unknown animation key(s): {sorted(unknown)}. Valid: {sorted(allowed)}.")
    effect = str(spec.get("effect", "fade")).strip().lower()
    if effect not in ANIMATIONS:
        raise MotionError(f"Unknown animation {effect!r}. Valid: {', '.join(ANIMATIONS)}.")
    if effect == "none":
        return None
    target = spec.get("target", "content")
    if isinstance(target, list):
        if not target:
            raise MotionError("animation.target list cannot be empty.")
        for item in target:
            if isinstance(item, bool) or not isinstance(item, (int, str)):
                raise MotionError("animation.target entries must be 1-based shape indexes or exact shape names.")
            if isinstance(item, int) and item < 1:
                raise MotionError("animation.target shape indexes are 1-based and must be >= 1.")
    elif not isinstance(target, str) or target not in {"title", "content", "all", "kicker", "footer"}:
        raise MotionError(
            "animation.target must be 'title', 'content', 'all', 'kicker', 'footer', "
            "or a list of shape indexes/names.")
    sequence = str(spec.get("sequence", "together")).strip().lower()
    if sequence not in {"together", "sequential", "click"}:
        raise MotionError("animation.sequence must be 'together', 'sequential', or 'click'.")
    direction = str(spec.get("direction", "up")).strip().lower()
    if direction not in _DIRECTIONS:
        raise MotionError(f"animation.direction must be one of {sorted(_DIRECTIONS)}; got {direction!r}.")
    return {
        "effect": effect,
        "target": target,
        "duration_ms": _number(spec.get("duration_ms", 500), "animation.duration_ms", 100, 5000),
        "delay_ms": _number(spec.get("delay_ms", 0), "animation.delay_ms", 0, 10000),
        "stagger_ms": _number(spec.get("stagger_ms", 120), "animation.stagger_ms", 0, 2000),
        "sequence": sequence,
        "direction": direction,
    }

def _remove(slide, tag: str) -> None:
    for child in list(slide._element):
        if child.tag == qn(tag):
            slide._element.remove(child)
        elif child.tag == f"{{{MC}}}AlternateContent" and child.find(f".//{qn(tag)}") is not None:
            slide._element.remove(child)


def _transition_effect(parent, config: dict) -> None:
    kind = config["type"]
    if kind == "morph":
        etree.SubElement(parent, f"{{{P159}}}morph", option="byObject")
    elif kind in {"fade", "cut"}:
        etree.SubElement(parent, qn(f"p:{kind}"))
    elif kind == "split":
        etree.SubElement(parent, qn("p:split"),
                         orient="horz" if config["direction"] in {"up", "down"} else "vert",
                         dir="out")
    elif kind in {"dissolve", "random"}:
        etree.SubElement(parent, qn(f"p:{kind}"))
    else:
        etree.SubElement(parent, qn(f"p:{kind}"), dir=_DIRECTIONS[config["direction"]])

def apply_transition(slide, spec) -> None:
    """Replace a slide's transition with a validated native transition."""
    config = normalize_transition(spec)
    _remove(slide, "p:transition")
    if config is None:
        return
    duration = config["duration_ms"]
    speed = "fast" if duration <= 350 else "med" if duration <= 900 else "slow"
    common = {"spd": speed, "advClick": "1" if config["advance_on_click"] else "0"}
    if config["advance_after_s"] is not None:
        common["advTm"] = str(config["advance_after_s"] * 1000)

    alternate = etree.SubElement(
        slide._element, f"{{{MC}}}AlternateContent",
        nsmap={"mc": MC, "p14": P14, "p159": P159})
    choice = etree.SubElement(alternate, f"{{{MC}}}Choice",
                              Requires="p159" if config["type"] == "morph" else "p14")
    modern = etree.SubElement(choice, qn("p:transition"),
                              nsmap={"p14": P14, "p159": P159}, **common)
    modern.set(f"{{{P14}}}dur", str(duration))
    _transition_effect(modern, config)
    fallback = etree.SubElement(alternate, f"{{{MC}}}Fallback")
    legacy = etree.SubElement(fallback, qn("p:transition"), **common)
    _transition_effect(legacy, {"type": "fade"} if config["type"] == "morph" else config)

    # CT_Slide order: cSld, clrMapOvr, transition/AlternateContent, timing, extLst.
    slide._element.remove(alternate)
    index = 0
    for i, child in enumerate(slide._element):
        if child.tag in {qn("p:cSld"), qn("p:clrMapOvr")}:
            index = i + 1
    slide._element.insert(index, alternate)


def _shape_name(shape) -> str:
    return str(shape.name or "")


def _select_targets(slide, target) -> list:
    shapes = list(slide.shapes)
    if target == "all":
        return shapes
    if target == "title":
        named = [s for s in shapes if _shape_name(s).startswith("Deckwright Title")]
        if named:
            return named
        return next(([s] for s in shapes if getattr(s, "has_text_frame", False)
                     and s.text_frame.text.strip()), [])
    if target == "kicker":
        return [s for s in shapes if _shape_name(s).startswith("Deckwright Kicker")]
    if target == "footer":
        return [s for s in shapes if _shape_name(s).startswith("Deckwright Footer")]
    if target == "content":
        out = []
        for shape in shapes:
            name = _shape_name(shape)
            if name.startswith(("Deckwright Title", "Deckwright Kicker", "Deckwright Footer",
                                "Deckwright Decoration")):
                continue
            if shape.top >= int(6.6 * 914400):
                continue
            if shape.width <= int(.12 * 914400) or shape.height <= int(.12 * 914400):
                continue
            out.append(shape)
        return out
    out = []
    for item in target:
        if isinstance(item, int):
            if item > len(shapes):
                raise MotionError(f"animation.target shape {item} is out of range; slide has {len(shapes)} shapes.")
            out.append(shapes[item - 1])
        else:
            hit = next((s for s in shapes if _shape_name(s) == item), None)
            if hit is None:
                raise MotionError(f"animation.target shape {item!r} does not exist on this slide.")
            out.append(hit)
    seen, unique = set(), []
    for shape in out:
        if shape.shape_id not in seen:
            seen.add(shape.shape_id)
            unique.append(shape)
    return unique


def _sub(parent, tag: str, **attrs):
    return etree.SubElement(parent, qn(tag), **{k: str(v) for k, v in attrs.items()})


def _condition(parent, delay="0", event=None, tn=None):
    conditions = _sub(parent, "p:stCondLst")
    attrs = {"delay": str(delay)}
    if event:
        attrs["evt"] = event
    cond = _sub(conditions, "p:cond", **attrs)
    if tn is not None:
        _sub(cond, "p:tn", val=str(tn))
    return conditions


def _target(parent, shape_id: int):
    target = _sub(parent, "p:tgtEl")
    _sub(target, "p:spTgt", spid=str(shape_id))


def _visibility(children, shape_id: int, next_id: list[int]) -> None:
    setting = _sub(children, "p:set")
    behavior = _sub(setting, "p:cBhvr")
    timing = _sub(behavior, "p:cTn", id=str(next_id[0]), dur="1", fill="hold")
    next_id[0] += 1
    _condition(timing)
    _target(behavior, shape_id)
    names = _sub(behavior, "p:attrNameLst")
    _sub(names, "p:attrName").text = "style.visibility"
    to = _sub(setting, "p:to")
    _sub(to, "p:strVal", val="visible")


def _anim_behavior(parent, shape_id: int, duration: int,
                   next_id: list[int], attr: str | None = None,
                   additive: bool = False) -> None:
    behavior = _sub(parent, "p:cBhvr")
    if additive:
        behavior.set("additive", "base")
    timing = _sub(behavior, "p:cTn", id=str(next_id[0]), dur=str(duration))
    next_id[0] += 1
    _target(behavior, shape_id)
    if attr:
        names = _sub(behavior, "p:attrNameLst")
        _sub(names, "p:attrName").text = attr


def _effect(parent, shape, config: dict, node_type: str, preset: int,
            subtype: int, next_id: list[int], delay_ms: int = 0) -> None:
    par = _sub(parent, "p:par")
    timing = _sub(par, "p:cTn", id=str(next_id[0]), presetID=str(preset),
                  presetClass="entr", presetSubtype=str(subtype), fill="hold",
                  grpId="0", nodeType=node_type)
    next_id[0] += 1
    _condition(timing, str(delay_ms))
    children = _sub(timing, "p:childTnLst")
    sid, duration = shape.shape_id, config["duration_ms"]
    _visibility(children, sid, next_id)
    effect = config["effect"]
    if effect == "appear":
        return
    if effect in _FIXED_FILTERS:
        anim = _sub(children, "p:animEffect", transition="in",
                    filter=_FIXED_FILTERS[effect])
        _anim_behavior(anim, sid, duration, next_id)
        return
    if effect == "wipe":
        anim = _sub(children, "p:animEffect", transition="in",
                    filter=_WIPE_DIRECTIONS[config["direction"]])
        _anim_behavior(anim, sid, duration, next_id)
        return
    attrs = ("ppt_w", "ppt_h") if effect == "zoom" else ("ppt_x", "ppt_y")
    for attr in attrs:
        anim = _sub(children, "p:anim", calcmode="lin", valueType="num")
        _anim_behavior(anim, sid, duration, next_id, attr,
                       additive=effect == "zoom")
        values = _sub(anim, "p:tavLst")
        start = _sub(values, "p:tav", tm="0")
        end = _sub(values, "p:tav", tm="100000")
        if effect == "zoom":
            _sub(_sub(start, "p:val"), "p:fltVal", val="0")
            _sub(_sub(end, "p:val"), "p:strVal", val=f"#{attr}")
        elif attr == "ppt_x":
            start_value = ("#ppt_x" if config["direction"] in {"up", "down"}
                           else "1+#ppt_w/2" if config["direction"] == "left"
                           else "-1-#ppt_w/2")
            _sub(_sub(start, "p:val"), "p:strVal", val=start_value)
            _sub(_sub(end, "p:val"), "p:strVal", val="#ppt_x")
        else:
            start_value = ("#ppt_y" if config["direction"] in {"left", "right"}
                           else "1+#ppt_h/2" if config["direction"] == "up"
                           else "-1-#ppt_h/2")
            _sub(_sub(start, "p:val"), "p:strVal", val=start_value)
            _sub(_sub(end, "p:val"), "p:strVal", val="#ppt_y")


def apply_animation(slide, spec) -> None:
    """Replace a slide's entrance animation timeline with native effects."""
    config = normalize_animation(spec)
    _remove(slide, "p:timing")
    if config is None:
        return
    shapes = _select_targets(slide, config["target"])
    if not shapes:
        return
    timing = _sub(slide._element, "p:timing")
    tree = _sub(timing, "p:tnLst")
    root_par = _sub(tree, "p:par")
    root = _sub(root_par, "p:cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    root_children = _sub(root, "p:childTnLst")
    sequence = _sub(root_children, "p:seq", concurrent="1", nextAc="seek")
    main = _sub(sequence, "p:cTn", id="2", dur="indefinite", nodeType="mainSeq")
    main_children = _sub(main, "p:childTnLst")
    next_id = [3]
    preset = _PRESETS[config["effect"]]
    subtype = _SUBTYPES[config["effect"]]

    def outer(delay="indefinite", auto_delay=None):
        par = _sub(main_children, "p:par")
        ctn = _sub(par, "p:cTn", id=str(next_id[0]), fill="hold")
        next_id[0] += 1
        conditions = _condition(ctn, delay)
        if auto_delay is not None:
            cond = _sub(conditions, "p:cond", evt="onBegin", delay=str(auto_delay))
            _sub(cond, "p:tn", val="2")
        inner = _sub(_sub(ctn, "p:childTnLst"), "p:par")
        inner_ctn = _sub(inner, "p:cTn", id=str(next_id[0]), fill="hold")
        next_id[0] += 1
        _condition(inner_ctn)
        return _sub(inner_ctn, "p:childTnLst")

    if config["sequence"] == "together":
        children = outer(auto_delay=config["delay_ms"])
        for shape in shapes:
            _effect(children, shape, config, "withEffect", preset, subtype, next_id)
    else:
        elapsed = config["delay_ms"]
        for i, shape in enumerate(shapes):
            if config["sequence"] == "click":
                children = outer()
                node = "clickEffect"
                effect_delay = config["delay_ms"]
            else:
                children = outer(str(elapsed) if i else "indefinite",
                                 auto_delay=config["delay_ms"] if i == 0 else None)
                node = "withEffect" if i == 0 else "afterEffect"
                effect_delay = 0
                elapsed += config["duration_ms"] + config["stagger_ms"]
            _effect(children, shape, config, node, preset, subtype,
                    next_id, effect_delay)

    prev = _sub(sequence, "p:prevCondLst")
    cond = _sub(prev, "p:cond", evt="onPrev", delay="0")
    _sub(_sub(cond, "p:tgtEl"), "p:sldTgt")
    nxt = _sub(sequence, "p:nextCondLst")
    cond = _sub(nxt, "p:cond", evt="onNext", delay="0")
    _sub(_sub(cond, "p:tgtEl"), "p:sldTgt")
    builds = _sub(timing, "p:bldLst")
    for shape in shapes:
        _sub(builds, "p:bldP", spid=str(shape.shape_id), grpId="0")

    # CT_Slide order: transition/AlternateContent, timing, extLst.
    slide._element.remove(timing)
    index = len(slide._element)
    for i, child in enumerate(slide._element):
        if child.tag == qn("p:extLst"):
            index = i
            break
    slide._element.insert(index, timing)


def motion_catalog(compact: bool = False) -> dict:
    """Machine-readable motion contract for docs, CLI, MCP and agents.

    Compact mode keeps every valid choice and numeric limit but omits the
    repeated worked example. Full mode remains backward-compatible.
    """
    catalog = {
        "transitions": list(TRANSITIONS),
        "animations": list(ANIMATIONS),
        "directions": list(_DIRECTIONS),
        "targets": ["title", "content", "all", "kicker", "footer", "[1-based shape index or exact shape name]"],
        "sequences": ["together", "sequential", "click"],
        "limits": {
            "duration_ms": [100, 5000],
            "delay_ms": [0, 10000],
            "stagger_ms": [0, 2000],
            "advance_after_s": [1, 120],
        },
    }
    if not compact:
        catalog["example"] = {
            "transition": {"type": "push", "direction": "left", "duration_ms": 700,
                           "advance_on_click": True},
            "animation": {"effect": "fade", "target": "content", "duration_ms": 450,
                          "sequence": "sequential", "stagger_ms": 90},
        }
    return catalog
