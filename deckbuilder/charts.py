"""Matplotlib chart/table helpers. Every chart exports a high-DPI PNG for embedding
(python-pptx embeds raster, not SVG). Pass out=...".svg" to also keep a vector copy.

Colors come from the ACTIVE theme at call time, so switching themes restyles charts
automatically. Import these in your build script, call them to produce image paths,
then pass the paths to Deck helpers.
"""
import tempfile
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from . import theme as _theme


def _c():
    """Current theme's matplotlib palette, resolved at call time."""
    return _theme.current().mpl


def _style(ax):
    C = _c()
    dark = _theme.current().dark_content
    grid = "#3A3A3C" if dark else "#E5E7EB"
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(C["muted"])
    ax.spines["bottom"].set_color(C["muted"])
    ax.tick_params(colors=C["ink"], labelsize=11)
    ax.grid(axis="y", color=grid, linewidth=0.8)
    ax.set_axisbelow(True)
    return ax


def _save(fig, out=None) -> str:
    """Save for embedding. Default high-DPI PNG; .svg also writes a PNG sibling and
    returns the PNG path (python-pptx embeds raster)."""
    if out and out.lower().endswith(".svg"):
        fig.savefig(out, format="svg", bbox_inches="tight", transparent=True)
        png = out[:-4] + ".png"
        fig.savefig(png, format="png", dpi=300, bbox_inches="tight", transparent=True)
        plt.close(fig)
        return png
    path = out or tempfile.mktemp(suffix=".png")
    fig.savefig(path, format="png", dpi=300, bbox_inches="tight", transparent=True)
    plt.close(fig)
    return path


def bar(labels, values, title=None, highlight_idx=None, out=None) -> str:
    """Vertical bars; optionally highlight one bar in the accent color."""
    C = _c()
    dark = _theme.current().dark_content
    base = C["secondary"] if dark else C["primary"]
    fig, ax = plt.subplots(figsize=(7, 4))
    colors = [base] * len(values)
    if highlight_idx is not None:
        colors[highlight_idx] = C["accent"]
    bars = ax.bar(labels, values, color=colors)
    for b, v in zip(bars, values):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height(),
                f"{v:g}", ha="center", va="bottom",
                color=C["ink"], fontsize=11, fontweight="bold")
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left")
    _style(ax)
    return _save(fig, out)


def line(x, series: dict, title=None, out=None) -> str:
    """series = {label: [y values]}. First series in primary, rest cycle."""
    C = _c()
    fig, ax = plt.subplots(figsize=(7, 4))
    cyc = [C["primary"], C["accent"], C["secondary"], C["muted"]]
    for i, (label, ys) in enumerate(series.items()):
        ax.plot(x, ys, color=cyc[i % len(cyc)], linewidth=2.4, label=label)
    if len(series) > 1:
        ax.legend(frameon=False, fontsize=10)
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left")
    _style(ax)
    return _save(fig, out)


def table(col_labels, rows, title=None, out=None) -> str:
    """Styled table rendered as matplotlib (NOT a python-pptx table)."""
    C = _c()
    dark = _theme.current().dark_content
    head_bg = C["secondary"] if dark else C["primary"]
    head_fg = "black" if dark else "white"
    row_a = "#1F1F22" if dark else "white"
    row_b = "#2A2A2E" if dark else "#F4F5F7"
    edge = "#3A3A3C" if dark else "#E5E7EB"
    n_rows = len(rows) + 1
    fig, ax = plt.subplots(figsize=(8, 0.5 + 0.4 * n_rows))
    ax.axis("off")
    tbl = ax.table(cellText=rows, colLabels=col_labels, cellLoc="left", loc="center")
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(11)
    tbl.scale(1, 1.5)
    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor(edge)
        if r == 0:
            cell.set_facecolor(head_bg)
            cell.set_text_props(color=head_fg, fontweight="bold")
        else:
            cell.set_facecolor(row_a if r % 2 else row_b)
            cell.set_text_props(color=C["ink"])
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left", pad=12)
    return _save(fig, out)


# --- classification-workflow charts -----------------------------------------
# Convention: "events"/positives use the ACCENT color; "non-events"/negatives use
# a neutral (primary on light themes, secondary on dark). This keeps the rare/
# important class visually hot across every chart in a model deck.

def _event_nonevent_colors():
    C = _c()
    dark = _theme.current().dark_content
    nonevent = C["secondary"] if dark else C["primary"]
    event = C["accent"]
    return nonevent, event


def waffle(pct, rows=10, cols=10, title=None, label=None, out=None) -> str:
    """10x10 (default) waffle showing a prevalence. `pct` in 0-100; filled cells
    use the accent (event) color, the rest the neutral (non-event) color."""
    import numpy as np
    nonevent, event = _event_nonevent_colors()
    C = _c()
    n_filled = int(round(pct / 100 * rows * cols))
    fig, ax = plt.subplots(figsize=(4.2, 4.6))
    # fill column-major from bottom-left so the block reads as a proportion
    order = [(r, c) for c in range(cols) for r in range(rows)]
    for i, (r, c) in enumerate(order):
        color = event if i < n_filled else nonevent
        ax.add_patch(plt.Rectangle((c, r), 0.88, 0.88, facecolor=color,
                                   edgecolor="none"))
    ax.set_xlim(-0.2, cols)
    ax.set_ylim(-0.2, rows + 0.2)
    ax.set_aspect("equal")
    ax.axis("off")
    big = f"{pct:g}%"
    ax.text(0, rows + 0.6, big, fontsize=30, fontweight="bold",
            color=event, ha="left", va="bottom")
    if label:
        ax.text(cols, rows + 0.9, label, fontsize=12, color=C["muted"],
                ha="right", va="bottom")
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left", pad=14)
    return _save(fig, out)


def density(scores_nonevent, scores_event, thresholds=None, auc=None,
            title=None, out=None) -> str:
    """Score-distribution density by class with semi-transparent overlap.
    Pass arrays of model scores for each class. `thresholds` draws vertical
    cutoff lines with labels. `auc` is annotated top-left if given."""
    import numpy as np
    nonevent, event = _event_nonevent_colors()
    C = _c()
    fig, ax = plt.subplots(figsize=(7.2, 4.4))

    def _kde(data, color, label):
        data = np.asarray(data, dtype=float)
        xs = np.linspace(0, 1, 256)
        # lightweight gaussian KDE without scipy
        bw = 0.06
        dens = np.zeros_like(xs)
        for d in data:
            dens += np.exp(-0.5 * ((xs - d) / bw) ** 2)
        if dens.max() > 0:
            dens = dens / dens.max()
        ax.fill_between(xs, dens, color=color, alpha=0.45, linewidth=0)
        ax.plot(xs, dens, color=color, linewidth=1.8, label=label)

    _kde(scores_nonevent, nonevent, "Non-events")
    _kde(scores_event, event, "Events")

    if thresholds:
        for thr in thresholds:
            val = thr["value"] if isinstance(thr, dict) else thr
            lbl = thr.get("label") if isinstance(thr, dict) else None
            ax.axvline(val, color=C["ink"], linestyle="--", linewidth=1.4)
            if lbl:
                ax.text(val, 1.02, lbl, rotation=0, fontsize=9, color=C["ink"],
                        ha="center", va="bottom", fontweight="bold")
    if auc is not None:
        ax.text(0.02, 1.06, f"AUC = {auc:.3f}", transform=ax.transAxes,
                fontsize=13, fontweight="bold", color=C["ink"])
    ax.set_xlabel("Model score", color=C["ink"], fontsize=11)
    ax.set_ylabel("Density (scaled)", color=C["ink"], fontsize=11)
    ax.set_yticks([])
    ax.set_xlim(0, 1)
    ax.legend(frameon=False, fontsize=10, loc="upper right")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.spines["bottom"].set_color(C["muted"])
    ax.tick_params(colors=C["ink"], labelsize=10)
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left")
    return _save(fig, out)


def confusion_matrix(tn, fp, fn, tp, title=None, out=None) -> str:
    """2x2 confusion matrix, conventional orientation (actual POSITIVE on top row,
    predicted POSITIVE on left col is NOT standard — we use predicted across the
    bottom, actual down the side, positives first). Correct cells (TP/TN) are
    color-filled; errors (FP/FN) are light gray. Values shown large."""
    nonevent, event = _event_nonevent_colors()
    C = _c()
    fig, ax = plt.subplots(figsize=(5.0, 4.6))
    # rows top->bottom: Actual pos, Actual neg ; cols left->right: Pred pos, Pred neg
    #   (TP top-left, FN top-right, FP bottom-left, TN bottom-right)
    cells = [[tp, fn], [fp, tn]]
    facecolors = [[event, "#E5E7EB"], ["#E5E7EB", nonevent]]
    for r in range(2):
        for c in range(2):
            ax.add_patch(plt.Rectangle((c, 1 - r), 1, 1,
                                       facecolor=facecolors[r][c], edgecolor="white",
                                       linewidth=3))
            val = cells[r][c]
            txt = f"{val:,}" if isinstance(val, int) else f"{val}"
            on_fill = (r == c)
            ax.text(c + 0.5, 1 - r + 0.5, txt, ha="center", va="center",
                    fontsize=22, fontweight="bold",
                    color="white" if on_fill else C["ink"])
    ax.set_xlim(0, 2)
    ax.set_ylim(0, 2)
    ax.set_xticks([0.5, 1.5])
    ax.set_yticks([0.5, 1.5])
    ax.set_xticklabels(["Pred. pos", "Pred. neg"], fontsize=11, color=C["ink"])
    ax.set_yticklabels(["Actual neg", "Actual pos"], fontsize=11, color=C["ink"])
    ax.tick_params(length=0)
    for spine in ax.spines.values():
        spine.set_visible(False)
    if title:
        ax.set_title(title, color=C["ink"], fontsize=13, fontweight="bold", loc="left", pad=12)
    return _save(fig, out)


def metric_strip(metrics, title=None, out=None) -> str:
    """Vertical list of label: value rows for reporting model metrics. NO bars —
    values are shown as text so nothing implies a false proportion.
    metrics = [{"label","value"}]."""
    C = _c()
    nonevent, event = _event_nonevent_colors()
    n = len(metrics)
    fig, ax = plt.subplots(figsize=(4.2, 0.5 + 0.62 * n))
    ax.axis("off")
    ax.set_xlim(0, 1)
    ax.set_ylim(0, n)
    for i, m in enumerate(metrics):
        y = n - 1 - i + 0.5
        ax.text(0.0, y, m["label"], va="center", ha="left",
                fontsize=12, color=C["muted"])
        ax.text(1.0, y, str(m["value"]), va="center", ha="right",
                fontsize=20, fontweight="bold", color=event)
        if i < n - 1:  # subtle divider
            ax.plot([0, 1], [y - 0.5, y - 0.5], color="#E5E7EB", linewidth=0.8)
    if title:
        ax.set_title(title, color=C["ink"], fontsize=12, fontweight="bold", loc="left", pad=10)
    return _save(fig, out)


def feature_table(features, title=None, out=None) -> str:
    """Horizontal-bar feature importance with a source column.
    features = [{"name","importance","source"}], importance any positive scale."""
    nonevent, event = _event_nonevent_colors()
    C = _c()
    n = len(features)
    fig, ax = plt.subplots(figsize=(6.4, 0.5 + 0.5 * n))
    names = [f["name"] for f in features]
    vals = [f["importance"] for f in features]
    sources = [f.get("source", "") for f in features]
    maxv = max(vals) if vals else 1
    y = list(range(n))[::-1]  # top feature at top
    ax.barh(y, vals, color=event, height=0.6)
    for yi, v, src in zip(y, vals, sources):
        # source label at the right edge, muted
        if src:
            ax.text(maxv * 1.02, yi, src, va="center", ha="left",
                    fontsize=9, color=C["muted"])
    ax.set_yticks(y)
    ax.set_yticklabels(names, fontsize=11, color=C["ink"])
    ax.set_xlim(0, maxv * 1.55)
    ax.set_xticks([])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["bottom"].set_visible(False)
    ax.spines["left"].set_color(C["muted"])
    ax.tick_params(length=0)
    if title:
        ax.set_title(title, color=C["ink"], fontsize=12, fontweight="bold", loc="left", pad=10)
    return _save(fig, out)
