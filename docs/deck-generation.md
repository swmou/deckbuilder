# Deck Generation Guide

**Purpose:** This doc is the canonical reference for an AI agent (Copilot) generating PowerPoint
decks from this repo. Keep it open as context. It encodes our conventions so the agent composes
clean calls to `deckbuilder` instead of inventing python-pptx boilerplate each time.

---

## Core principles

1. **One thesis per slide.** Each slide makes a single argument. If a slide needs two takeaways,
   it's two slides. The title should *be* the takeaway ("Drivable model delivers 4.4x lift"),
   not the topic ("Model Results").
2. **Visuals carry the argument.** No text-only slides. Every slide has a chart, table, stat
   callout, or diagram doing the persuasive work. Bullets support; they don't lead.
3. **Lead with the signal, caveats after.** Anchor to the most compelling number first;
   contextualize constraints below or on the next slide. Never open with the disclaimer.
4. **Tables and charts are SVGs from matplotlib**, generated in Python and embedded — not native
   PPT tables/shapes. See "Charts and tables" below. This is a hard convention.
5. **Orchestrate, don't hand-roll.** The agent calls `deckbuilder` helpers. If a needed layout
   doesn't exist, add a helper to the module rather than writing one-off python-pptx in a notebook.

---

## Visual system

**Dimensions:** 16:9 widescreen (13.333" x 7.5"). Set automatically from the theme.

**Margins:** 0.5" minimum on all edges. Content blocks separated by 0.3"–0.5", used consistently.

**Themes:** the whole look is driven by a named theme in `deckbuilder/theme.py`. Set it before
building; every slide and chart picks it up automatically:

```python
from deckbuilder import Deck, charts, theme
theme.use("state_farm")     # or "onyx", "atelier", "nordic"
d = Deck()
```

| Theme | Feel | Dominant | Accent | Notes |
|-------|------|----------|--------|-------|
| `state_farm` | Corporate, trustworthy | navy `1B2A4A` | SF red `ED1D24` | Brand red is the *accent only* — it carries the one figure that matters. Navy anchors the deck so red doesn't fatigue an exec audience. Uses **Mecherle Sans** (the proprietary State Farm typeface) with fallbacks. |
| `onyx` | Premium, dark-throughout | charcoal `1C1C1E` | gold `C9A227` | Dark content slides (`dark_content=True`). Light ink, gold titles. Palatino headers. |
| `atelier` | Soft, editorial, warm | ink navy `2D3142` | clay `C96F4A` | Near-white (not cream) background. Cambria headers. |
| `nordic` | Cool, minimal, modern | slate teal `1F3A3D` | mint `3DD6A0` | Lots of whitespace, crisp mint pop. Trebuchet headers. |

Each theme defines: dominant color (60–70% weight, used for title/section backgrounds), a
supporting tone, one sharp accent, ink/muted text, background, fonts, and type sizes. Add your
own by appending a `Theme(...)` to the `THEMES` dict.

**Dark-content themes (`onyx`):** charts and tables automatically restyle — base bars use the
lighter supporting tone (not the near-black dominant), gridlines and table rows go dark, header
text flips. This is handled in `charts.py`; you don't manage it per-call.

**Typography sizes (theme-driven):**
- Slide title: 36–44pt bold
- Section header: 20–24pt bold
- Body: 14–16pt
- Caption/source: 10–12pt muted

**Motif:** commit to one repeated element and carry it across the deck.

**Sandwich structure:** light themes use dark title/section slides + light content (the default
helper behavior). Onyx commits to dark throughout for a premium feel.

### Fonts and the Mecherle Sans fallback

Mecherle Sans is State Farm's proprietary typeface (Regular + Semi Bold). It's licensed and
installed only on State Farm-managed machines, so a theme can't just hardcode the name — if the
rendering machine lacks it, PowerPoint silently substitutes something wrong.

The fix: each theme has `header_font`/`body_font` plus `header_fallbacks`/`body_fallbacks`. At
deck construction, `Deck` resolves each to the first font actually installed (checked via
matplotlib's font manager). If *none* are installed, it still writes the primary name — so the
file renders correctly in Mecherle Sans on a State Farm laptop and degrades gracefully (Segoe UI
→ Frutiger → Calibri/Arial) anywhere else. You don't manage this per-slide; it's automatic.

To confirm what resolved on a given machine:

```python
from deckbuilder import theme
t = theme.use("state_farm")
print(t.resolved_header, "/", t.resolved_body)
```

If it prints `Mecherle Sans...` you're on a machine that has it (or nothing matched and it's
naming the intended font); if it prints a fallback, that machine lacks Mecherle Sans.

---

## Anti-patterns (these read as AI slop — never do them)

- **No accent lines under titles.** Hallmark of AI slides. Use whitespace instead.
- **No decorative full-width colored bars/ribbons/stripes** unless explicitly requested.
- **No cream/beige default backgrounds.** White or brand palette only.
- **No centered body text.** Left-align all paragraphs and lists; center only titles.
- **No repeated identical layouts.** Vary columns, cards, callouts across slides.
- **No text overflow.** If text doesn't fit: shrink font, split the slide, or enlarge the box.
  Overflow is the #1 user-visible defect — check it first.
- **No low-contrast text** (light on light, dark on dark).
- **No skimping on size contrast** — titles 36pt+ against 14–16pt body.

---

## Charts and tables (the matplotlib → SVG convention)

Generate every chart and table as matplotlib, export to SVG, embed in the slide. SVGs stay crisp
at any zoom and keep our visual style consistent with the rest of our reporting.

- Build the figure with our palette colors (import from `deckbuilder.theme`).
- Strip chart junk: no top/right spines, light gridlines, direct labels over legends where possible.
- For "tables," render them as a matplotlib `table` or a styled axes, export as SVG — do not use
  python-pptx table shapes.
- Save to a temp path, then `deck.add_image_slide(...)` or place via a content helper.

LibreOffice handles SVG in pptx on render. If an SVG ever fails to render in a target viewer,
fall back to a high-DPI PNG (300 dpi).

### Available chart helpers

General: `bar`, `line`, `table`. Classification-workflow charts (recur in every model deck,
pair with `binarytoolkit`):

- `waffle(pct, label=, title=)` — 10×10 prevalence block; filled cells = the rare/positive class.
- `density(scores_nonevent, scores_event, thresholds=, auc=)` — score distribution by class with
  semi-transparent overlap; optional vertical threshold cutoffs and an AUC annotation. This is the
  workhorse for showing signal + imbalance + threshold tradeoffs on one chart.
- `confusion_matrix(tn, fp, fn, tp)` — conventional 2×2 (actual-positive top row); correct cells
  color-filled, errors gray.
- `metric_strip(metrics)` — label:value rows for reporting precision/recall/lift/etc. **Use this,
  not `feature_table`, for metrics** — bars imply proportion and mislead when the values aren't
  comparable magnitudes.
- `feature_table(features)` — horizontal importance bars with a source column.

**Color convention across all of these:** the rare/positive/"event" class uses the theme accent;
the common/"non-event" class uses the neutral (primary on light themes, secondary on dark). This
keeps the important class visually hot and consistent slide-to-slide.

---

## Layout vocabulary

The single biggest "looks AI-generated" tell is **monotonous layout** — slide after slide of
title + bullets, or title + one chart. Vary the layout to match what each slide is *doing*. Every
helper takes a `takeaway` (the title = the argument) and produces one tested, overflow-checked
slide. Map each outline slide to the helper whose job matches its purpose:

| Slide's job | Helper | Shape of the input |
|-------------|--------|--------------------|
| Open the deck | `title_slide(title, subtitle)` | — |
| Mark a new section | `divider_slide(number, label, sublabel)` | big numeral + label |
| State one argument with a chart | `chart_slide(takeaway, image, caption)` | a chart/table image |
| Argument + supporting prose | `two_col_slide(takeaway, text, image, caption)` | text left, visual right |
| Land one number | `stat_slide(stat, label, support)` | one big figure |
| Land several numbers | `metric_grid_slide(takeaway, metrics)` | `[{"value","label"}]` (2–4) |
| Contrast two options | `compare_slide(takeaway, left, right, caption)` | two `{"label","points","highlight"}` |
| Show a sequence | `process_slide(takeaway, steps)` | `[{"title","desc"}]` (3–5) |
| List reasons/benefits | `icon_rows_slide(takeaway, rows)` | `[{"header","desc"}]` (3–5) |
| Deliver a framing line | `quote_slide(quote, attribution)` | a sentence |
| Two populations/scenarios, each with a visual | `split_visual_slide(takeaway, left, right)` | two `{"label","text","image"}` |
| One dominant chart + supporting sidebar | `chart_with_side_table_slide(takeaway, chart, side, callout)` | chart left (~60%), side image right |
| Phased timeline | `timeline_slide(takeaway, phases)` | `[{"date","title","desc"}]` |

**Design rules baked into these helpers (don't undo them):**
- **Accent marks, it doesn't flood.** The highlighted compare card uses an accent *top bar +
  accent label*, not a filled accent background. A fully saturated accent card reads as a warning,
  not a recommendation. Same principle anywhere: accent is for the one thing the eye should land on.
- **Section/title/quote slides are dark** (theme `primary`); content slides are light (`bg`).
  This sandwich gives the deck rhythm. Onyx is dark throughout by design.
- **Cap items per slide:** 3–5 process steps, 3–5 icon rows, 2–4 metrics, ~4 compare points. More
  than that means it's two slides.
- **No shape outlines, no manual drop shadows.** Helpers turn both off. (LibreOffice *previews*
  may show a faint shadow; real PowerPoint renders clean.)

Need a layout that isn't here? Add a helper to `deck.py` — don't hand-roll python-pptx in the
build script. That's how the vocabulary grows while staying consistent and overflow-safe.

---

## Workflow for the agent

1. **Read context:** this doc, the relevant source doc/spec in the repo, and `deckbuilder/`.
2. **Outline first:** propose a slide-by-slide outline (title = takeaway for each). Get it right
   before generating.
3. **Generate:** write a build script that imports `deckbuilder`, creates a `Deck`, and calls
   helpers. Charts/tables generated as SVGs in the same script or a sibling module.
4. **Render and inspect:** convert to images and *look* at them (the agent can't see renders, so
   this step is on the human — see below). Fix overflow/overlap/contrast.
5. **One fix cycle, then stop.** Don't chase sub-pixel nudges.

### Render-inspect loop (local)

```bash
# Requires LibreOffice + poppler installed
soffice --headless --convert-to pdf output.pptx
pdftoppm -jpeg -r 150 output.pdf slide
# open slide-*.jpg and eyeball: overflow, overlap, contrast, alignment, margins
```

Since Copilot can't see the rendered images, **you are the vision step.** Glance at the JPGs,
note defects in plain language, and feed them back to the agent as a fix list. A tight loop
closes most of the gap with a render-aware agent.

### Content QA

```bash
# if python-pptx text extraction helper exists, or open the file
grep -iE "lorem|ipsum|TODO|\[insert|xxxx" extracted_text.txt
```

Check for leftover placeholders, typos, wrong slide order before declaring done.

### Visual critique pass (run after every render)

The render-inspect loop only works if you look for the *right* things. After rendering to images,
walk this checklist per slide — it's the structured pass that makes the workflow self-correcting
instead of "looks fine to me":

1. **Overflow** — does any text spill past its box or off the slide edge? (Most common defect.)
2. **Contrast** — is every text/element readable against its background? (Watch dark themes:
   base chart bars, table rows, muted captions.)
3. **Accent restraint** — is the accent color marking *one* thing per slide, or flooding/scattered?
4. **Alignment** — do columns, cards, and badges line up on a consistent grid?
5. **Margins & gaps** — ≥0.5" from edges; consistent 0.3–0.5" between blocks; no element pairs
   nearly touching.
6. **Layout variety** — scan the deck as a filmstrip: are three+ consecutive slides the same
   shape? If so, vary one.
7. **Title = takeaway** — does each title state the argument, not just the topic?

Fix what's user-visible, re-render the affected slides, stop after one cycle. Don't chase
sub-pixel nudges. Since Copilot can't see renders, **this checklist is yours to run** — but
keeping it in the repo means anyone (or any future render-aware agent) applies the same standard.
