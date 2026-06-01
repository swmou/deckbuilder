"""Deck: a thin wrapper over python-pptx. Helpers produce takeaway-driven slides.

The deck snapshots the ACTIVE theme at construction, so set the theme first:

    from deckbuilder import Deck, charts, theme
    theme.use("state_farm")          # or "onyx", "atelier", "nordic"
    d = Deck()
    d.title_slide("Drivable Total Loss Model", "Feasibility & business case")
    svg = charts.bar(["Nondrive", "Drivable"], [1, 4.4], highlight_idx=1)
    d.chart_slide("Drivable model delivers 4.4x lift", svg, caption="At matched recall.")
    d.stat_slide("4.4x", "lift over baseline at matched recall")
    d.save("out.pptx")
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE

from . import theme as _theme


class Deck:
    def __init__(self, theme=None):
        self.t = theme or _theme.current()
        self.header_font = self.t.resolved_header
        self.body_font = self.t.resolved_body
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.t.slide_w)
        self.prs.slide_height = Inches(self.t.slide_h)
        self._blank = self.prs.slide_layouts[6]

    def _rgb(self, h):
        return _theme.hex_to_rgb(h)

    # --- content-slide colors (handles dark-content themes like Onyx) --------
    @property
    def _content_bg(self):
        return self.t.bg

    @property
    def _content_ink(self):
        return self.t.ink

    # --- low-level primitives ------------------------------------------------
    def _slide(self, bg=None):
        s = self.prs.slides.add_slide(self._blank)
        if bg:
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = self._rgb(bg)
        return s

    def _text(self, slide, text, left, top, width, height,
              size=None, color=None, bold=False, font=None,
              align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        size = size if size is not None else self.t.size_body
        color = color if color is not None else self._content_ink
        font = font if font is not None else self.body_font
        box = slide.shapes.add_textbox(Inches(left), Inches(top),
                                       Inches(width), Inches(height))
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = 0
        tf.margin_right = 0
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font
        run.font.color.rgb = self._rgb(color)
        return box

    def _image(self, slide, path, left, top, width=None, height=None):
        kw = {}
        if width:
            kw["width"] = Inches(width)
        if height:
            kw["height"] = Inches(height)
        return slide.shapes.add_picture(path, Inches(left), Inches(top), **kw)

    def _fit_image(self, slide, path, left, top, box_w, box_h):
        """Scale image to fit box_w x box_h preserving aspect, centered. No overflow."""
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
        aspect = iw / ih
        if box_w / box_h > aspect:
            h = box_h
            w = h * aspect
        else:
            w = box_w
            h = w / aspect
        cx = left + (box_w - w) / 2
        cy = top + (box_h - h) / 2
        return self._image(slide, path, cx, cy, width=w, height=h)

    def _shape(self, slide, left, top, width, height, fill=None, line=None,
               rounded=False, shape=None):
        """Filled rectangle/rounded-rect/oval. fill/line are hex strings or None."""
        if shape is None:
            shape = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sp = slide.shapes.add_shape(shape, Inches(left), Inches(top),
                                    Inches(width), Inches(height))
        if fill is None:
            sp.fill.background()
        else:
            sp.fill.solid()
            sp.fill.fore_color.rgb = self._rgb(fill)
        if line is None:
            sp.line.fill.background()
        else:
            sp.line.color.rgb = self._rgb(line)
            sp.line.width = Pt(1)
        sp.shadow.inherit = False
        return sp

    def _para(self, tf, text, size, color, bold=False, font=None,
              align=PP_ALIGN.LEFT, space_after=6, first=False):
        """Add a paragraph to an existing text frame."""
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font or self.body_font
        run.font.color.rgb = self._rgb(color)
        return p

    def _heading(self, slide, takeaway):
        """Standard content-slide title block; returns the y where body can start."""
        t = self.t
        color = t.accent if t.dark_content else t.primary
        self._text(slide, takeaway, t.margin, t.margin, t.slide_w - 2 * t.margin, 1.5,
                   size=t.size_title, color=color, bold=True, font=self.header_font)
        return 2.2

    # --- slide helpers (each = one takeaway) ---------------------------------
    def title_slide(self, title, subtitle=None):
        t = self.t
        s = self._slide(bg=t.primary)
        self._text(s, title, t.margin, 2.6, t.slide_w - 2 * t.margin, 1.6,
                   size=t.size_title, color=t.on_dark, bold=True, font=self.header_font)
        if subtitle:
            self._text(s, subtitle, t.margin, 4.2, t.slide_w - 2 * t.margin, 0.8,
                       size=t.size_section, color=t.on_dark_muted, font=self.body_font)
        return s

    def section_slide(self, label):
        t = self.t
        s = self._slide(bg=t.primary)
        self._text(s, label, t.margin, 3.0, t.slide_w - 2 * t.margin, 1.5,
                   size=t.size_title, color=t.on_dark, bold=True, font=self.header_font,
                   anchor=MSO_ANCHOR.MIDDLE)
        return s

    def chart_slide(self, takeaway, image_path, caption=None):
        t = self.t
        s = self._slide(bg=self._content_bg)
        title_color = t.accent if t.dark_content else t.primary
        self._text(s, takeaway, t.margin, t.margin, t.slide_w - 2 * t.margin, 1.5,
                   size=t.size_title, color=title_color, bold=True, font=self.header_font)
        top = 2.2
        bottom = t.slide_h - (0.7 if caption else t.margin)
        self._fit_image(s, image_path, t.margin, top,
                        t.slide_w - 2 * t.margin, bottom - top)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.6,
                       t.slide_w - 2 * t.margin, 0.4,
                       size=t.size_caption, color=t.muted)
        return s

    def two_col_slide(self, takeaway, left_text, image_path, caption=None):
        t = self.t
        s = self._slide(bg=self._content_bg)
        title_color = t.accent if t.dark_content else t.primary
        self._text(s, takeaway, t.margin, t.margin, t.slide_w - 2 * t.margin, 1.5,
                   size=t.size_title, color=title_color, bold=True, font=self.header_font)
        top = 2.2
        half = (t.slide_w - 2 * t.margin - t.gap) / 2
        self._text(s, left_text, t.margin, top, half, 4.0, size=t.size_body)
        box_h = t.slide_h - top - (0.6 if caption else t.margin)
        self._fit_image(s, image_path, t.margin + half + t.gap, top, half, box_h)
        if caption:
            self._text(s, caption, t.margin + half + t.gap, t.slide_h - 0.6,
                       half, 0.4, size=t.size_caption, color=t.muted)
        return s

    def stat_slide(self, stat, label, support=None):
        t = self.t
        s = self._slide(bg=self._content_bg)
        self._text(s, stat, t.margin, 2.2, t.slide_w - 2 * t.margin, 1.8,
                   size=t.size_stat, color=t.accent, bold=True, font=self.header_font,
                   align=PP_ALIGN.CENTER)
        self._text(s, label, t.margin, 4.1, t.slide_w - 2 * t.margin, 0.8,
                   size=t.size_section, color=self._content_ink, align=PP_ALIGN.CENTER)
        if support:
            self._text(s, support, t.margin, 5.0, t.slide_w - 2 * t.margin, 0.8,
                       size=t.size_body, color=t.muted, align=PP_ALIGN.CENTER)
        return s

    # --- expanded layout vocabulary ------------------------------------------
    def compare_slide(self, takeaway, left, right, caption=None):
        """Two side-by-side cards for before/after, current/proposed, pro/con.
        left/right = {"label": str, "points": [str, ...], "highlight": bool}.
        The highlighted card is marked with an accent top bar + accent label, NOT a
        flooded fill — accent as emphasis, not alarm."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        gap = t.gap
        col_w = (t.slide_w - 2 * t.margin - gap) / 2
        col_h = t.slide_h - top - t.margin
        card_fill = "F4F5F7" if not t.dark_content else "242428"
        bar_h = 0.12
        for i, col in enumerate((left, right)):
            x = t.margin + i * (col_w + gap)
            hl = col.get("highlight", False)
            self._shape(s, x, top, col_w, col_h, fill=card_fill, rounded=True)
            if hl:  # accent top bar marks the preferred option (inset to tuck in)
                self._shape(s, x + 0.12, top, col_w - 0.24, bar_h, fill=t.accent,
                            rounded=True)
            lab_color = t.accent if hl else (t.primary if not t.dark_content else t.ink)
            self._text(s, col["label"], x + 0.3, top + 0.3, col_w - 0.6, 0.6,
                       size=t.size_section, color=lab_color, bold=True,
                       font=self.header_font)
            body = s.shapes.add_textbox(Inches(x + 0.3), Inches(top + 1.05),
                                        Inches(col_w - 0.6), Inches(col_h - 1.3))
            tf = body.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            for j, pt in enumerate(col["points"]):
                self._para(tf, pt, t.size_body, self._content_ink, font=self.body_font,
                           space_after=8, first=(j == 0))
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def process_slide(self, takeaway, steps, caption=None):
        """Horizontal numbered process flow. steps = [{"title","desc"}]."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        n = len(steps)
        gap = 0.3
        col_w = (t.slide_w - 2 * t.margin - gap * (n - 1)) / n
        badge = 0.6
        y = top + 0.6
        for i, step in enumerate(steps):
            x = t.margin + i * (col_w + gap)
            # number badge
            self._shape(s, x, y, badge, badge, fill=t.accent, shape=MSO_SHAPE.OVAL)
            self._text(s, str(i + 1), x, y + 0.04, badge, badge - 0.08,
                       size=24, color="FFFFFF", bold=True, font=self.header_font,
                       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            # connector arrow (not after last)
            if i < n - 1:
                self._text(s, "\u2192", x + badge, y, col_w - badge + gap, badge,
                           size=24, color=t.muted, align=PP_ALIGN.CENTER,
                           anchor=MSO_ANCHOR.MIDDLE)
            self._text(s, step["title"], x, y + badge + 0.2, col_w, 0.6,
                       size=t.size_section - 2, color=self._content_ink, bold=True,
                       font=self.header_font)
            self._text(s, step.get("desc", ""), x, y + badge + 0.85, col_w, 2.2,
                       size=t.size_body - 1, color=t.muted, font=self.body_font)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def icon_rows_slide(self, takeaway, rows, caption=None):
        """Stacked rows, each a colored marker + bold header + description.
        rows = [{"header","desc"}]. (Markers are filled circles, not icon fonts,
        to stay dependency-free.)"""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        n = len(rows)
        avail = t.slide_h - top - t.margin
        row_h = min(1.2, avail / n)
        marker = 0.45
        for i, row in enumerate(rows):
            y = top + i * row_h
            self._shape(s, t.margin, y + 0.05, marker, marker, fill=t.accent,
                        shape=MSO_SHAPE.OVAL)
            tx = t.margin + marker + 0.35
            tw = t.slide_w - tx - t.margin
            self._text(s, row["header"], tx, y, tw, 0.45,
                       size=t.size_section - 2, color=self._content_ink, bold=True,
                       font=self.header_font)
            self._text(s, row.get("desc", ""), tx, y + 0.42, tw, row_h - 0.45,
                       size=t.size_body - 1, color=t.muted, font=self.body_font)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def metric_grid_slide(self, takeaway, metrics, caption=None):
        """Grid of stat callouts. metrics = [{"value","label"}]. 2 or 3 per row."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        n = len(metrics)
        per_row = 3 if n % 3 == 0 or n > 4 else 2
        rows = (n + per_row - 1) // per_row
        gap = t.gap
        cell_w = (t.slide_w - 2 * t.margin - gap * (per_row - 1)) / per_row
        avail = t.slide_h - top - t.margin
        cell_h = (avail - gap * (rows - 1)) / rows
        for idx, m in enumerate(metrics):
            r, c = divmod(idx, per_row)
            x = t.margin + c * (cell_w + gap)
            y = top + r * (cell_h + gap)
            self._text(s, str(m["value"]), x, y + cell_h * 0.18, cell_w, cell_h * 0.5,
                       size=t.size_stat - 8, color=t.accent, bold=True,
                       font=self.header_font, align=PP_ALIGN.CENTER)
            self._text(s, m["label"], x, y + cell_h * 0.62, cell_w, cell_h * 0.35,
                       size=t.size_body, color=self._content_ink, align=PP_ALIGN.CENTER)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def quote_slide(self, quote, attribution=None):
        """Large pull-quote / callout on the primary (dark) background."""
        t = self.t
        s = self._slide(bg=t.primary)
        # oversized opening quote mark in accent
        self._text(s, "\u201C", t.margin, 0.9, 2.0, 1.4,
                   size=110, color=t.accent, bold=True, font=self.header_font)
        self._text(s, quote, t.margin, 2.3, t.slide_w - 2 * t.margin, 3.0,
                   size=30, color=t.on_dark, bold=True, font=self.header_font)
        if attribution:
            self._text(s, "\u2014 " + attribution, t.margin, t.slide_h - 1.4,
                       t.slide_w - 2 * t.margin, 0.6,
                       size=t.size_section - 2, color=t.on_dark_muted,
                       font=self.body_font)
        return s

    def divider_slide(self, number, label, sublabel=None):
        """Numbered section divider: big numeral + section label."""
        t = self.t
        s = self._slide(bg=t.primary)
        self._text(s, str(number), t.margin, 1.6, 3.0, 2.2,
                   size=130, color=t.accent, bold=True, font=self.header_font)
        self._text(s, label, t.margin, 4.0, t.slide_w - 2 * t.margin, 1.2,
                   size=t.size_title, color=t.on_dark, bold=True, font=self.header_font)
        if sublabel:
            self._text(s, sublabel, t.margin, 5.1, t.slide_w - 2 * t.margin, 0.8,
                       size=t.size_section, color=t.on_dark_muted, font=self.body_font)
        return s

    def split_visual_slide(self, takeaway, left, right, caption=None):
        """Two columns, each = heading + caption text + a visual (image path).
        left/right = {"label","text","image"}. For population/scenario comparisons."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        gap = t.gap
        col_w = (t.slide_w - 2 * t.margin - gap) / 2
        col_h = t.slide_h - top - t.margin
        for i, col in enumerate((left, right)):
            x = t.margin + i * (col_w + gap)
            self._text(s, col["label"], x, top, col_w, 0.5,
                       size=t.size_section, color=(t.accent if i == 1 else
                       (t.primary if not t.dark_content else t.ink)),
                       bold=True, font=self.header_font)
            ty = top + 0.55
            if col.get("text"):
                self._text(s, col["text"], x, ty, col_w, 1.0,
                           size=t.size_body - 1, color=t.muted, font=self.body_font)
                ty += 1.05
            if col.get("image"):
                self._fit_image(s, col["image"], x, ty, col_w, top + col_h - ty - 0.1)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def chart_with_side_table_slide(self, takeaway, chart_image, side_image,
                                    callout=None, caption=None):
        """Dominant chart on the left (~62%), a supporting sidebar visual on the
        right (~38%), optional small callout text above the sidebar. Built for the
        density-plot + feature-table anchor slide. The chart dominates by design."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        gap = t.gap
        total_w = t.slide_w - 2 * t.margin
        chart_w = total_w * 0.60
        side_w = total_w - chart_w - gap
        col_h = t.slide_h - top - t.margin
        # chart dominates left
        self._fit_image(s, chart_image, t.margin, top, chart_w, col_h)
        # sidebar right: optional callout then the side image (e.g. feature table)
        sx = t.margin + chart_w + gap
        sy = top
        if callout:
            self._text(s, callout, sx, sy, side_w, 0.5,
                       size=t.size_section - 4, color=t.muted, font=self.body_font)
            sy += 0.55
        self._fit_image(s, side_image, sx, sy, side_w, top + col_h - sy)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def timeline_slide(self, takeaway, phases, caption=None):
        """Horizontal timeline. phases = [{"date","title","desc"}]. A baseline rule
        with accent nodes; date above the line, title/desc below."""
        t = self.t
        s = self._slide(bg=self._content_bg)
        top = self._heading(s, takeaway)
        n = len(phases)
        line_y = top + 1.3
        x0 = t.margin + 0.2
        x1 = t.slide_w - t.margin - 0.2
        span = x1 - x0
        # baseline rule
        self._shape(s, x0, line_y, span, 0.035, fill=t.muted)
        node = 0.26
        for i, ph in enumerate(phases):
            cx = x0 + (span * i / (n - 1)) if n > 1 else x0 + span / 2
            # node
            self._shape(s, cx - node / 2, line_y - node / 2 + 0.017, node, node,
                        fill=t.accent, shape=MSO_SHAPE.OVAL)
            colw = span / max(n, 1) * 0.92
            tx = cx - colw / 2
            # date above
            self._text(s, ph["date"], tx, line_y - 0.85, colw, 0.4,
                       size=t.size_body, color=t.accent, bold=True,
                       font=self.header_font, align=PP_ALIGN.CENTER)
            # title + desc below
            self._text(s, ph["title"], tx, line_y + 0.35, colw, 0.5,
                       size=t.size_body, color=self._content_ink, bold=True,
                       font=self.header_font, align=PP_ALIGN.CENTER)
            self._text(s, ph.get("desc", ""), tx, line_y + 0.9, colw, 1.6,
                       size=t.size_body - 2, color=t.muted, font=self.body_font,
                       align=PP_ALIGN.CENTER)
        if caption:
            self._text(s, caption, t.margin, t.slide_h - 0.4, t.slide_w - 2 * t.margin,
                       0.3, size=t.size_caption, color=t.muted)
        return s

    def save(self, path):
        self.prs.save(path)
        return path
