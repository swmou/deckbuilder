# Theme Design-Language Plan & Specs

How Claude Design output flows into the deckbuilder → GPT-spec → Codex-build workflow,
plus the four distilled theme specs ready to paste into `theme.py`.

---

## The role of Claude Design here

Claude Design is a **design-language laboratory, not a slide factory.** It produces
high-fidelity renders (HTML/CSS) that let us judge *aesthetic* — color relationships, type
voice, how an accent behaves — at a fidelity python-pptx can't preview. But a mockup can use
gradients, variable fonts, and hairline rules that don't survive python-pptx + matplotlib +
LibreOffice on a State Farm machine.

So the deliverable that flows downstream is **not the mockup** — it's the distilled theme spec
below. Design proposes the language; we extract only what `deckbuilder` can build; the rest stays
as reference for judgment. **Design never produces a `.pptx` and never defines a layout the module
can't render.**

### The four phases
1. **Explore (Design):** the `theme_gallery.html` artifact — four themes × four representative
   slide faces, rendered in their real palettes. Judge the language here.
2. **Pressure-test buildability:** every face in the gallery is already deckbuilder-native (solid
   fills, real/fallback fonts, accent discipline). Design-only flourishes, if any, are marked as
   "north star" notes — and where one matters, it becomes a `deck.py` helper request.
3. **Distill to specs:** each theme → a `Theme(...)` block + a one-paragraph voice note (below).
4. **Wire into the pipeline:** specs + voice notes live in the repo. GPT picks the theme during
   scoping (reasoning audience→theme from the voice notes); Codex builds with `theme.use("...")`.
   Zero new mechanism — the multi-theme system already exists.

### Where this plugs into your existing flow
```
GPT (enterprise)            Codex                      You
─────────────────           ─────                      ───
scope the deck       →      build with deckbuilder  →  render + run the
+ pick theme by             theme.use("<picked>")      visual-critique pass
  voice-note fit                                        (vision step)
```
The theme choice becomes part of the GPT scoping output, e.g. "Audience: internal ML review →
use `meridian` (technical register)." Codex reads that and sets the theme. Nothing about the
build mechanism changes.

---

## House coherence: siblings

All four themes share the same bones — same 16:9 grid, same layout helpers, same accent-discipline
rule (accent marks one thing, never floods). Only palette, type voice, and tone change. This means
switching themes never requires re-judging layout; a deck built in one theme renders correctly in
any other with a one-line change. It also keeps every deck recognizably "yours" across registers.

---

## The four themes

### 1. Good Neighbor — `good_neighbor` (default)
**Voice:** The anchor. Responsible, plainspoken, unflashy — State Farm's "like a good neighbor"
ethos as restraint. Reach for it for anything client-, executive-, or compliance-facing. Navy
carries the weight; brand red is a disciplined accent on the one number that matters.
**Buildable:** This is today's `state_farm` theme, renamed, with a soft `FAFAF8` background instead
of pure white (adds warmth without breaking the conservative read).

### 2. Meridian — `meridian`
**Voice:** Cold, technical, precise. For internal ML reviews, methodology deep-dives, the
quantitatively serious room. Near-monochrome graphite + cool off-white with a single electric-cobalt
accent used like a laser pointer. Reads as instrumentation.
**Buildable signature:** monospace captions (matplotlib + a mono font) reinforce the technical
voice; tighter title weight.

### 3. Ember — `ember`
**Voice:** Warm but sharp and young. For innovation pitches, vision/roadmap decks, forward-looking
work where the team wants to read as fresh and not stuck. Deep aubergine base + vivid tangerine
accent, used a touch more liberally than the conservative themes allow. Warmth of momentum.
**Buildable signature:** heavier display weight (800) and larger stat sizing; accent allowed on
title-adjacent elements, still short of flooding.

### 4. Quiet — `quiet`
**Voice:** Refined, editorial, premium-minimal. For board-level or polished external decks where
understatement signals confidence. Near-monochrome, generous white, one restrained brass accent.
The dress-up option, not the daily driver.
**Buildable signature:** serif headers (Georgia, universally available); lighter weights. Keep
*body* sans — serif body at small sizes renders thin in LibreOffice.

---

## Paste-ready Theme blocks

Add these to `THEMES` in `deckbuilder/theme.py`. (Good Neighbor replaces / renames the existing
`state_farm` entry — keep a `"state_farm": THEMES["good_neighbor"]` alias if old build scripts
reference it.)

```python
"good_neighbor": Theme(
    name="Good Neighbor",
    primary="1B2A4A", secondary="A8B6CE", accent="ED1D24",
    ink="1A1A1A", muted="6B7280", bg="FAFAF8",
    on_dark_muted="C7D0E0",
    header_font="Mecherle Sans Semi Bold",
    header_fallbacks=("Mecherle Sans", "Segoe UI Semibold", "Segoe UI", "Frutiger", "Arial"),
    body_font="Mecherle Sans",
    body_fallbacks=("Segoe UI", "Frutiger", "Calibri", "Arial"),
),

"meridian": Theme(
    name="Meridian",
    primary="1E2329", secondary="6B7686", accent="2E6BFF",
    ink="10141A", muted="6B7686", bg="F4F6F8",
    on_dark_muted="9AA4B2",
    header_font="Segoe UI Semibold",
    header_fallbacks=("Segoe UI", "Helvetica Neue", "Arial"),
    body_font="Segoe UI",
    body_fallbacks=("Helvetica Neue", "Calibri", "Arial"),
    # caption_font for the mono technical touch is applied in charts; see note below
),

"ember": Theme(
    name="Ember",
    primary="2A1B2E", secondary="C9A6B8", accent="FF6A3D",
    ink="241326", muted="8A6F78", bg="FCF8F6",
    on_dark_muted="C9A6B8",
    header_font="Segoe UI Black",
    header_fallbacks=("Arial Black", "Segoe UI Semibold", "Segoe UI", "Arial"),
    body_font="Segoe UI",
    body_fallbacks=("Calibri", "Arial"),
    size_title=42, size_stat=72,
),

"quiet": Theme(
    name="Quiet",
    primary="23211E", secondary="B7B2A8", accent="9A7B4F",
    ink="1C1B19", muted="8A857C", bg="FBFBF9",
    on_dark_muted="B7B2A8",
    header_font="Georgia",
    header_fallbacks=("Cambria", "Times New Roman", "serif"),
    body_font="Calibri",
    body_fallbacks=("Segoe UI", "Arial"),
),
```

### Two small follow-ups before these are fully live
- **Meridian's mono captions** need a `caption_font` field on `Theme` (defaulting to `body_font`)
  that `charts.py` reads for axis/caption text. One-line dataclass addition + one reference in
  `_save`/labeling. Build and verify through the render loop like everything else.
- **Ember's `size_title=42` / `size_stat=72`** already work — `Theme` has those fields.

These are buildable, verified-style changes — drop them in, render the HLDI deck under each theme,
run the visual-critique pass, fix what the render shows. Same discipline as every other addition.
