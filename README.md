# deckbuilder

Agent-driven, theme-consistent PowerPoint generation. A thin `python-pptx` wrapper plus a
conventions doc, designed so any coding agent (Codex, Claude Code, Copilot) can assemble
professional decks by composing tested helpers — instead of writing slide code from scratch.

The design judgment lives in the module, not the agent. Switching the model that drives it
changes execution quality, not the output's structure or look.

---

## Quickstart

```bash
pip install -e .                          # or: pip install -r requirements.txt
python examples/hldi_discovery_deck.py    # writes hldi_deck.pptx
python render.py hldi_deck.pptx           # -> slide-*.jpg for visual review
```

Minimal deck:

```python
from deckbuilder import Deck, charts, theme

theme.use("state_farm")          # or "onyx" / "atelier" / "nordic"
d = Deck()
d.title_slide("Model Feasibility", "A discovery model")
d.stat_slide("4.4x", "lift over baseline at matched recall")
bar = charts.bar(["Baseline", "Model"], [1.0, 4.4], highlight_idx=1)
d.chart_slide("The model delivers 4.4x lift", bar)
d.save("out.pptx")
```

---

## Mental model

- **`theme.py`** — named themes. Each bundles palette, fonts (with installed-or-fallback
  resolution), type sizes, and geometry. Set one with `theme.use("name")`; everything restyles.
- **`charts.py`** — matplotlib chart helpers that read the active theme. Export 300-dpi PNG
  (python-pptx embeds raster, not SVG). General: `bar`, `line`, `table`. Classification workflow:
  `waffle`, `density`, `confusion_matrix`, `metric_strip`, `feature_table`.
- **`deck.py`** — the `Deck` class. Each `*_slide` helper produces one takeaway-driven slide and
  is overflow-checked by design. The title is the argument, not the topic.

One rule underlies the whole thing: **the accent color marks one thing per slide; it never
floods.** That single discipline is most of what separates "designed" from "AI-generated."

### Slide vocabulary
`title_slide` · `section_slide` · `divider_slide` · `stat_slide` · `metric_grid_slide` ·
`chart_slide` · `two_col_slide` · `chart_with_side_table_slide` · `split_visual_slide` ·
`compare_slide` · `process_slide` · `icon_rows_slide` · `timeline_slide` · `quote_slide`

Need something not here? Add a helper to `deck.py` — don't hand-roll python-pptx in a build
script. That's how the vocabulary grows while staying consistent and overflow-safe.

---

## Driving it with an agent

The stack is a doc + module, so a stronger agent improves execution, not architecture.

1. **Make `docs/deck-generation.md` the source of truth.** Reference it (and keep `deckbuilder/`
   visible) in the agent session. The conventions only apply if the agent ingests them.
2. **Split the work by tool.** Use a text model (e.g. enterprise GPT) for *content* — outline,
   argumentation, BLUF framing, and picking a theme by its voice note. Hand the finished scope to
   the coding agent to *build*.
3. **Let the agent run `render.py`**, but know it can't see the images. It can run the render and
   read tracebacks; it cannot spot a flooded accent card or a title colliding with a chart.
4. **Run the visual-critique checklist yourself** (in `docs/deck-generation.md`). This matters
   *more* with a capable agent — good output looks plausible enough that defects only surface on
   deliberate inspection. Feed defects back as a fix list.

```
text model (scope + theme)  ->  coding agent (build w/ deckbuilder)  ->  you (render + critique)
```

---

## Themes

| key | voice | when to use |
|-----|-------|-------------|
| `state_farm` | corporate, trustworthy; navy + brand-red accent | exec / client / compliance |
| `onyx` | premium, dark throughout; charcoal + gold | high-polish internal |
| `atelier` | soft, editorial, warm; ink-navy + clay | narrative / vision |
| `nordic` | cool, minimal, modern; slate-teal + mint | clean technical |

Four additional design-language themes (Good Neighbor, Meridian, Ember, Quiet) are specced and
ready to add — see `docs/THEME_PLAN.md` and preview `gallery/theme_gallery.html` in a browser.
Charts and tables auto-restyle for dark themes; the State Farm theme uses Mecherle Sans with a
fallback chain (see the Fonts section of `docs/deck-generation.md`).

---

## Docs
- `docs/deck-generation.md` — the conventions: design rules, layout vocabulary, chart helpers,
  fonts, and the visual-critique checklist. The agent's source of truth.
- `docs/THEME_PLAN.md` — how Claude Design feeds the workflow, plus paste-ready specs for four
  more themes.
- `gallery/theme_gallery.html` — visual preview of the four proposed design-language themes.

## Notes
- python-pptx embeds raster — `charts.py` exports 300-dpi PNG by default. Pass `out="...svg"`
  to also keep a vector source copy.
- Rendering needs LibreOffice + Poppler (see `render.py` header). Generation itself does not.
- LibreOffice *previews* may show faint shadows on shapes; real PowerPoint renders flat.
