# Native PowerPoint motion

Deckwright emits standard PresentationML: slide transitions in `p:transition` and entrance animation in `p:timing`. It does not duplicate shapes, bake frames, insert video or require PowerPoint at build time. PowerPoint remains the compatibility oracle.

`content` excludes title/kicker/footer furniture and shapes named `Deckwright Decoration*`. Gradient fields, blobs, geometric motifs and cover structures stay still unless explicitly targeted by exact shape name/index or `all`.

## Transition contract

Valid types are `none`, `cut`, `fade`, `push`, `wipe`, `split`, `cover`, `dissolve`, `random`, `circle`, `diamond`, `plus` and `morph`.

```json
{"type": "push", "direction": "left", "duration_ms": 700,
 "advance_on_click": true, "advance_after_s": 4}
```

| Key | Type | Default | Meaning |
| --- | --- | --- | --- |
| `type` | catalog name | `fade` for an object; the string itself for shorthand | Transition family. `none` removes the transition. |
| `direction` | `left`, `right`, `up`, `down` | `left` | Native direction. Validated even when the effect ignores it. |
| `duration_ms` | whole number, 100–5000 | `700` | Exact transition duration. |
| `advance_on_click` | boolean | `true` | Whether a presenter click advances the slide. |
| `advance_after_s` | whole number, 1–120, `null`, or omitted | not set | Automatic advance after this many seconds; can coexist with click advance. |

A string such as `"fade"` is shorthand for `{"type": "fade"}` with the defaults above. `"none"` explicitly disables an inherited transition.

Direction behavior:

- `cut`, `fade`, `dissolve`, `random` and `morph` ignore `direction`.
- `push`, `wipe`, `cover`, `circle`, `diamond` and `plus` use `left`/`right`/`up`/`down` as their native direction.
- `split` uses horizontal orientation for `up`/`down`, vertical orientation for `left`/`right`, and always emits `dir="out"`.

Exact durations use PowerPoint’s modern `p14:dur` attribute inside `mc:AlternateContent`. The legacy fallback uses `spd="fast"` through 350 ms, `spd="med"` through 900 ms and `spd="slow"` above that. Both forms carry the same advance settings and native effect child.

### Morph

`morph` emits the host-matching PowerPoint 2015 node `p159:morph option="byObject"` inside `mc:Choice Requires="p159"`, with the same `p14:dur`, click/automatic advance settings and a native `p:fade` fallback. It is a native editable transition, not a video or duplicated-slide simulation.

PowerPoint matches Morph objects most reliably when they have the same name and geometry. Country tours therefore use one full-bleed picture named `Deckwright World Map` on every stop. Labels and metadata stay as native text. In `fade` highlight mode, transparent overlays deliberately have unique names so they do not morph into one another; a native entrance fade reveals each overlay after arrival. See [docs/MAPS.md](MAPS.md) for the complete map contract.


## Entrance-animation contract

Valid effects are `none`, `appear`, `fade`, `fly`, `wipe`, `zoom`, `dissolve`, `blinds`, `checkerboard`, `diamond`, `random-bar` and `wheel`.

```json
{"effect": "fly", "target": "content", "duration_ms": 500,
 "delay_ms": 0, "stagger_ms": 90, "sequence": "sequential",
 "direction": "up"}
```

| Key | Type | Default | Meaning |
| --- | --- | --- | --- |
| `effect` | catalog name | `fade` for an object; the string itself for shorthand | Entrance effect. `none` removes the timeline. |
| `target` | role or selector list | `content` | Shapes to animate; exact rules below. |
| `duration_ms` | whole number, 100–5000 | `500` | Effect duration. `appear` is an instantaneous visibility set and does not use it. |
| `delay_ms` | whole number, 0–10000 | `0` | Initial automatic delay, or the delay applied to each click-triggered effect. |
| `stagger_ms` | whole number, 0–2000 | `120` | Additional time after each effect in `sequential`; ignored by `together` and `click`. |
| `sequence` | `together`, `sequential`, `click` | `together` | Timing model. |
| `direction` | `left`, `right`, `up`, `down` | `up` | Fly/wipe direction; validated but visually ignored by `appear`, `fade`, `zoom`, `dissolve`, `blinds`, `checkerboard`, `diamond`, `random-bar` and `wheel`. |

A string such as `"fade"` means `{"effect": "fade"}` with the defaults above. Durations and delays are whole milliseconds; booleans are not accepted as numbers.

### Exact targets

Selectors inspect the finished slide’s top-level `slide.shapes` collection. Grouped children are not recursively enumerated.

| Target | Exact selection |
| --- | --- |
| `title` | Every top-level shape whose name starts with `Deckwright Title`. If none exists, the first top-level shape with a text frame and non-blank text. |
| `content` | Shapes except those whose names start with `Deckwright Title`, `Deckwright Kicker` or `Deckwright Footer`; also excludes any shape whose top edge is at or below 6.6 inches, or whose width or height is at most 0.12 inch. |
| `kicker` | Every top-level shape whose name starts with `Deckwright Kicker`. |
| `footer` | Every top-level shape whose name starts with `Deckwright Footer`, including `Deckwright Footer Text`. |
| `all` | Every top-level shape, including decorative and footer furniture. |
| List | A non-empty ordered list of 1-based shape indexes and/or exact shape names. |

For a selector list:

- An integer is a **position in final `slide.shapes` order**, not a PowerPoint shape ID. Index `1` is the first shape.
- A string must equal a shape name exactly, including case. Stable generated names include `Deckwright Title`, `Deckwright Kicker`, `Deckwright Footer` and `Deckwright Footer Text`.
- An out-of-range index or missing exact name is an error naming that selector.
- Duplicate selections of the same `shape_id` are removed, preserving the first occurrence. The resulting order controls `sequential` and `click` order.
- If a role target resolves to no shapes, no timeline is emitted. Prefer exact names when geometry may change.

### Exact sequences

| Sequence | Timing and emitted nodes |
| --- | --- |
| `together` | One automatic start after `delay_ms`; all selected shapes emit `withEffect` nodes and share that start. Each effect still has its own `duration_ms`. |
| `sequential` | The first effect starts automatically after `delay_ms` as `withEffect`. Each later effect is an `afterEffect` and starts after the prior effect’s duration plus `stagger_ms`. Thus start time *i* is `delay_ms + (i - 1) × (duration_ms + stagger_ms)` for zero-based *i*. |
| `click` | Every selected shape emits a `clickEffect` and waits for its own presenter click. `delay_ms` is applied to each click-triggered effect; `stagger_ms` is not used. |

For `fly`, `left` enters from the right, `right` from the left, `up` from below and `down` from above. The current `wipe` effect maps to native filters as follows: `left → wipe(right)`, `right → wipe(left)`, `up → wipe(down)`, `down → wipe(up)`.

## Inheritance and replacement

Deck-level `transition` and `animation` are defaults. If a slide omits the whole key, it inherits the deck value. If a slide supplies an object, that object is normalized independently: omitted fields take the normalizer defaults above and **do not merge field-by-field** with the deck object. `"none"` explicitly disables the inherited value. The normalizers also accept `None`/JSON `null` as no motion; `"none"` is the explicit spec spelling.

```json
{
  "transition": "fade",
  "animation": {"effect": "fade", "target": "title", "duration_ms": 800},
  "slides": [
    {"type": "bullets", "title": "Inherited", "bullets": ["One"]},
    {"type": "bullets", "title": "No motion", "bullets": ["Two"],
     "transition": "none", "animation": "none"},
    {"type": "bullets", "title": "Own defaults", "bullets": ["Three"],
     "animation": {"effect": "wipe", "target": "content"}}
  ]
}
```

The third slide’s animation uses `duration_ms: 500`, not the deck’s 800 ms.

## Library use

```python
from deckwright import apply_animation, apply_transition

slide = builder.bullets_slide("Findings", ["One", "Two"])
apply_transition(slide, {"type": "wipe", "direction": "left"})
apply_animation(slide, {"effect": "fade", "target": "title"})
```

`apply_transition` replaces the slide’s existing transition, including a Deckwright modern/fallback `AlternateContent` pair. `apply_animation` replaces the existing `p:timing`; a `none` effect or an empty role selection removes/omits it. `DeckBuilder.apply_motion(slide, transition, animation)` applies both and converts motion validation failures into `BuilderError`.

## PowerPoint verification

```powershell
python tools/verify_motion.py showcase/motion_showcase.pptx
python tools/verify_motion.py showcase/motion_showcase.pptx --json
```

The verifier opens the presentation read-only in a dedicated PowerPoint COM instance and reports each slide’s `SlideShowTransition.EntryEffect`, `Duration`, `AdvanceOnClick`, and `TimeLine.MainSequence` effects with shape, `TriggerType` and duration. It does not modify the deck.

Unit tests inspect the modern transition, fallback, timing tree, target shape IDs, durations, inheritance, sequences and explicit disabling. **Neither valid OOXML nor unit tests nor a static PNG export proves that PowerPoint will play the intended slideshow motion.** Open the deck in local PowerPoint, run the verifier and inspect the timeline/transition objects; visually play the slideshow when making a compatibility claim. If PowerPoint is unavailable, mark host motion verification as unverified. `tools/render_deck.py` verifies opening/export and geometry only.

## Limits

Complex custom motion paths, interaction triggers and exit/emphasis animations are not generated. Morph is supported as the native `byObject` transition described above; the supported set remains editable and host-verifiable.
