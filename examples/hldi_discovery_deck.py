"""Canonical worked example: an HLDI drivable total-loss discovery deck.

Demonstrates the full vocabulary end to end — title, BLUF stat, population split with
waffle charts, the density-plot anchor, threshold analysis, a confusion matrix with a
metric strip, wrap-up, next-steps comparison, and a timeline.

All model numbers here are SYNTHETIC stand-ins. To make it real, swap the generated
scores, the confusion-matrix counts, and the feature list for your actual outputs;
the layouts and styling don't change.

Run from the repo root:   python examples/hldi_discovery_deck.py
"""
import numpy as np
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from deckbuilder import Deck, charts, theme

np.random.seed(7)
theme.use("state_farm")   # swap for "onyx" / "atelier" / "nordic" to restyle everything
d = Deck()

# --- 1. Title (clean backdrop) ---
d.title_slide("HLDI Total Loss Modeling for Drivable Vehicles",
              "A discovery model built on newly available HLDI vehicle-spec data")

# --- 2. BLUF thesis ---
d.stat_slide("4.4x", "lift over baseline at recall matched to the nondrive workflow",
             support="The signal is there. Low prevalence (~7%) requires alternate "
                     "framing than the ~50%-prevalence nondrive population.")

# --- 3. Population split with waffle charts ---
w_drive = charts.waffle(7, label="of drivables", title=None)
w_nondrive = charts.waffle(50, label="of nondrivables", title=None)
d.split_visual_slide("Two populations, two prevalence regimes",
    left={"label": "Drivable (this model)",
          "text": "Rare total losses; HLDI specs add new signal.",
          "image": w_drive},
    right={"label": "Nondrive (existing model)",
           "text": "Roughly balanced; feeds the current expedited path.",
           "image": w_nondrive},
    caption="Filled cells = total-loss prevalence within each population.")

# --- 4. Anchor: density + AUC + feature table ---
ne = np.clip(np.random.beta(2, 5, 4000), 0, 1)
ev = np.clip(np.random.beta(5, 2.2, 600), 0, 1)
dens = charts.density(ne, ev, auc=0.883,
                      title="Score distribution by class")
feats = charts.feature_table([
    {"name": "Vehicle MSRP band", "importance": 1.00, "source": "HLDI"},
    {"name": "Repair cost ratio", "importance": 0.82, "source": "Internal"},
    {"name": "Curb weight", "importance": 0.61, "source": "HLDI"},
    {"name": "Model year", "importance": 0.48, "source": "HLDI"},
    {"name": "Damage severity code", "importance": 0.39, "source": "Claims"},
], title="Top features")
d.chart_with_side_table_slide(
    "Discovery model separates events from non-events",
    chart_image=dens, side_image=feats,
    callout="Imbalance is visible: far more blue mass than red.")

# --- 5. Threshold evaluation (one slide; reuses density with cutoffs) ---
dens_thr = charts.density(ne, ev,
    thresholds=[{"value": 0.45, "label": "T1"},
                {"value": 0.62, "label": "T2"},
                {"value": 0.78, "label": "T3"}],
    title="Three candidate thresholds")
d.chart_slide("Each threshold trades precision against volume",
              dens_thr,
              caption="T1 high volume / lower precision  -  T3 high precision / low volume.")

# --- 6. Confusion matrix for a chosen threshold (example: T2) ---
cm = charts.confusion_matrix(tn=44200, fp=1850, fn=210, tp=540,
                             title="Projected annual counts - T2")
d.chart_with_side_table_slide(
    "Threshold T2: balanced precision and reachable volume",
    chart_image=cm,
    side_image=charts.metric_strip([
        {"label": "Precision", "value": "23%"},
        {"label": "Recall", "value": "72%"},
        {"label": "Lift", "value": "4.4x"},
        {"label": "True positives / yr", "value": "540"},
        {"label": "Flagged / yr", "value": "2,390"},
    ], title="Estimated metrics"),
    callout="Per-year projection at T2.")

# --- 8. Wrap-up: challenges & considerations ---
d.icon_rows_slide("What the discovery model tells us",
    rows=[{"header": "Real, usable signal", "desc": "4.4x lift confirms HLDI specs carry predictive value."},
          {"header": "Imbalance shapes the workflow", "desc": "~7% prevalence means precision and volume trade off sharply."},
          {"header": "Framing is the decision", "desc": "The right threshold depends on the downstream process, not the model alone."}])

# --- 9. Next steps / decisions needed ---
d.compare_slide("What we need to move forward",
    left={"label": "Decisions for green light",
          "points": ["Required precision floor", "Acceptable volume / capacity",
                     "Which workflow consumes the output"]},
    right={"label": "Options to explore", "highlight": True,
           "points": ["Additional HLDI fields", "Repair-estimate features",
                      "Recalibration / threshold tuning"]})

# --- 10. Timeline ---
d.timeline_slide("Proposed path to a production decision",
    phases=[{"date": "Now", "title": "Discovery", "desc": "Model + framing reviewed with partners."},
            {"date": "Q3", "title": "Decision", "desc": "Lock precision/volume targets."},
            {"date": "Q4", "title": "Refit", "desc": "Add data sources, tune threshold."},
            {"date": "Q1", "title": "Pilot", "desc": "Shadow-run against live intake."}])

out = d.save("hldi_deck.pptx")
print(f"built {len(d.prs.slides._sldIdLst)} slides -> {out}")
